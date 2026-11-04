/** Review an already executed result. Confirmation never executes the plan again.
 * Host data and undo handles stay in memory; only host adapters touch workbooks.
 */
export type ResultReviewPhase = 'idle' | 'executing' | 'reviewing' | 'confirmed' | 'discarded' | 'not_started' | 'failed';
export type ResultReviewState = {
  phase: ResultReviewPhase;
  key: string | null;
  executionId: string | null;
  pending: boolean;
  comparing: boolean;
  comparisonSheets?: string[];
  comparisonSheet?: string;
  notice: string | null;
  marked?: boolean;
  /**
   * 标记还在，但上一次清理失败了。
   *
   * 它是"可重试状态"的唯一来源：界面据此只显示「重试清理标记」，
   * 而不是把整件事说成"确认失败、请重做"，更不会重新执行计划。
   */
  markerPending?: boolean;
  /**
   * 宿主侧的决定**已经成立**，但"这次审阅已经处理过"没有写进执行记录。
   *
   * 与 `markerPending` 分开：那个说的是颜色标记没撤下（纯收尾），这个说的是
   * **持久事实缺失** —— 此刻刷新页面，这条审阅会重新变成待处理。界面据此只说
   * "重试记录审阅结果"，既不改口说"确认失败"，也不再碰任何单元格。
   */
  decisionPending?: ResultReviewDecision | null;
};
/** 一次审阅决定：确认接受现有结果 / 放弃并恢复 / 确认之后又撤销。 */
export type ResultReviewDecision = 'confirmed' | 'discarded' | 'undone';
export type ResultReviewReceipt = { executionId: string; verified: boolean; undoable: boolean };
/**
 * **当前性校验失败**（工作簿/授权/计划已变），与"标记清理失败"是两回事。
 *
 * 分开的意义：身份不成立的唯一出路是回到本次执行的原表再操作，此时谈
 * "重试清理标记"是误导——重试也清不掉"目标不对"这件事，还会让人以为
 * 确认只是收尾没做完。所以界面遇到这一类不显示「重试清理标记」。
 */
export class ReviewNotCurrentError extends Error {
  constructor(message = '工作簿、授权或计划已变化，请返回本次执行的原工作簿核对。') {
    super(message);
    this.name = 'ReviewNotCurrentError';
  }
}
/** Host adapter proved no action started; never infer this from a missing receipt. */
export class ReviewNotStartedError extends Error {
  constructor(message: string) { super(message); this.name = 'ReviewNotStartedError'; }
}
export interface ResultReviewOperations<Before, Receipt extends ResultReviewReceipt, Marker, Copy> {
  /** Includes plan revision, authorization and the original workbook identity. */
  isCurrent(): boolean;
  prepare(): Promise<Before>;
  execute(before: Before): Promise<Receipt>;
  mark(receipt: Receipt): Promise<Marker>;
  clearMarker(marker: Marker): Promise<void>;
  comparisonSheets?(before: Before): string[];
  showBefore(before: Before, receipt: Receipt, sheet?: string): Promise<Copy>;
  activateComparison?(copy: Copy): Promise<void>;
  comparisonNotice?(copy: Copy): string | null;
  closeBefore(copy: Copy): Promise<string | null>;
  /** A host may need a native before-copy even before dual view is opened. */
  disposePrepared?(before: Before): Promise<string | null>;
  restore(receipt: Receipt): Promise<void>;
  validateResult?(receipt: Receipt): Promise<void>;
  /**
   * 把这次决定**落到持久账本**（服务端 `review_state`）。没有它，审阅状态就只活在
   * 这个类的内存里 —— 刷新/重开窗格后"还有一次审阅没处理"这件事会整段消失。
   *
   * 契约：抛错 = **没写成功**。调用方据此保留 `decisionPending` 并允许重试，
   * 绝不能在没写成功的情况下宣告"处理完了"；重试只重发这一条决定，不碰单元格。
   */
  settle?(receipt: Receipt, decision: ResultReviewDecision): Promise<void>;
  accepted(receipt: Receipt): void;
}

export class ResultReview<Before, Receipt extends ResultReviewReceipt, Marker, Copy> {
  private state: ResultReviewState = { phase: 'idle', key: null, executionId: null, pending: false, comparing: false, notice: null };
  private listeners = new Set<() => void>();
  private attempted = new Set<string>();
  private before?: Before;
  private receipt?: Receipt;
  private marker?: Marker;
  private copy?: Copy;
  private operations?: Omit<ResultReviewOperations<Before, Receipt, Marker, Copy>, "prepare" | "execute">;
  getSnapshot = () => this.state;
  subscribe = (listener: () => void) => { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; };
  private update(change: Partial<ResultReviewState>) {
    this.state = { ...this.state, ...change };
    this.listeners.forEach(listener => listener());
  }
  private assertCurrent() {
    if (!this.operations?.isCurrent()) throw new ReviewNotCurrentError();
  }
  private reason(reason: unknown) { return reason instanceof Error ? reason.message : '操作未完成，请核对当前工作簿。'; }
  async start(key: string, operations: ResultReviewOperations<Before, Receipt, Marker, Copy>): Promise<boolean> {
    if (!key || this.state.pending || this.state.phase === 'reviewing' || this.attempted.has(key)) return false;
    // Reserve before the first await, including failures: never silently replay writes.
    this.attempted.add(key);
    this.operations = operations;
    this.before = undefined; this.receipt = undefined; this.marker = undefined; this.copy = undefined;
    this.update({ phase: 'executing', key, pending: true, executionId: null, comparing: false, notice: null, marked: false, comparisonSheets: [], comparisonSheet: undefined });
    let executionStarted = false;
    try {
      this.assertCurrent();
      this.before = await operations.prepare();
      this.update({ comparisonSheets: operations.comparisonSheets?.(this.before) ?? [] });
      this.assertCurrent();
      executionStarted = true;
      this.receipt = await operations.execute(this.before);
      this.update({ executionId: this.receipt.executionId || null });
      if (!this.receipt.executionId || !this.receipt.verified || !this.receipt.undoable) {
        throw new Error('执行结果或恢复点未完整验证，请查看执行记录；不会自动重试或显示已确认。');
      }
      // A marker failure must not hide a successful write or remove its undo entry.
      try { this.assertCurrent(); this.marker = await operations.mark(this.receipt); this.update({ marked: true }); }
      catch (reason) { this.update({ notice: `结果已写入，颜色标记未完整建立：${this.reason(reason)}` }); }
      this.update({ phase: 'reviewing' });
      return true;
    } catch (reason) {
      this.update({ phase: executionStarted && !(reason instanceof ReviewNotStartedError) ? 'failed' : 'not_started', notice: this.reason(reason) });
      return false;
    } finally { this.update({ pending: false }); }
  }
  /**
   * Adopt an already completed, verified execution. No prepare/execute callback exists on this path.
   *
   * `restored`（2026-11-03）：这次审阅是**刷新/重开后找回的**，不是刚跑完的。两处差别：
   *  - 结果与恢复材料的可用性已经由调用方用共享判据（`reviewRestoreVerdict`）核过一遍，
   *    这里不再用"回执自检"把它二次拦下 —— 否则一条真实存在的待审阅会因为"恢复材料
   *    缺一份"而在界面上彻底消失（正是要修的那个缺陷）；
   *  - 但 `executionId` 仍然必须存在：没有执行身份的审阅不能摆出来。
   * 允许进入审阅**不等于**允许确认：能不能确认由调用方按同一份判据决定并只暴露对应操作。
   */
  async adoptCompleted(key: string, before: Before, receipt: Receipt,
    operations: Omit<ResultReviewOperations<Before, Receipt, Marker, Copy>, 'prepare' | 'execute'>,
    options: { restored?: boolean } = {}): Promise<boolean> {
    if (!key || this.state.pending || this.state.phase === 'reviewing' || this.attempted.has(key)) return false;
    this.attempted.add(key);
    this.operations = operations; this.before = before; this.receipt = receipt;
    this.marker = undefined; this.copy = undefined;
    this.update({phase:'executing', key, executionId:receipt.executionId, pending:true,
      comparing:false, notice:null, marked:false, markerPending:false, decisionPending:null,
      comparisonSheets: operations.comparisonSheets?.(before) ?? [], comparisonSheet: undefined});
    try {
      this.assertCurrent();
      if (!receipt.executionId) throw new Error('这次审阅没有执行身份，不能进入审阅。');
      if (!options.restored && (!receipt.verified || !receipt.undoable)) {
        throw new Error('恢复结果或恢复点尚未验证，不能进入审阅。');
      }
      await operations.validateResult?.(receipt);
      this.assertCurrent();
      try {this.marker = await operations.mark(receipt);this.update({marked:true});}
      catch(reason) {this.update({notice:`结果已写入，颜色标记未完整建立：${this.reason(reason)}`});}
      this.update({phase:'reviewing'}); return true;
    } catch(reason) {this.update({phase:'failed',notice:this.reason(reason)});return false;}
    finally {this.update({pending:false});}
  }
  private async clearMarker() {
    if (this.marker !== undefined) {
      await this.operations!.clearMarker(this.marker);
      this.marker = undefined;
      this.update({ marked: false });
    }
  }
  private async closeBefore() {
    if (this.copy === undefined && !this.operations!.disposePrepared) return;
    // Cleanup failure never changes the accepted/restored business outcome.
    try { this.update({ notice: this.copy !== undefined
      ? await this.operations!.closeBefore(this.copy)
      : await this.operations!.disposePrepared!(this.before!) }); }
    catch (reason) { this.update({ notice: `对比副本尚未关闭：${this.reason(reason)}` }); }
  }
  /** 只写"这次决定"这一条持久事实；没有适配器 = 没有持久账本（不假装写过）。 */
  private async persistDecision(decision: ResultReviewDecision): Promise<void> {
    if (!this.operations?.settle || !this.receipt) return;
    await this.operations.settle(this.receipt, decision);
  }
  async compare(key: string, sheet?: string): Promise<boolean> {
    if (key !== this.state.key || this.state.phase !== 'reviewing' || this.state.pending || !this.receipt) return false;
    const target = sheet ?? this.state.comparisonSheet ?? this.state.comparisonSheets?.[0];
    if (sheet && !this.state.comparisonSheets?.includes(sheet)) {
      this.update({ notice: '所选工作表不属于本次结果对比。' }); return false;
    }
    if (this.state.comparing && target === this.state.comparisonSheet && !this.operations?.activateComparison) return false;
    this.update({ pending: true });
    try {
      this.assertCurrent();
      if (this.copy !== undefined && target !== this.state.comparisonSheet) {
        const issue = await this.operations!.closeBefore(this.copy);
        if (issue) throw new Error(`暂未切换对比：${issue}`);
        this.copy = undefined;
        this.update({ comparing: false, comparisonSheet: undefined });
        this.assertCurrent();
      }
      if (this.copy === undefined) {
        this.copy = await this.operations!.showBefore(this.before!, this.receipt, target);
        this.update({ comparisonSheet: target });
      }
      // Keep ownership even when arranging windows fails, so retry/close can still handle the copy.
      await this.operations!.activateComparison?.(this.copy);
      this.assertCurrent();
      this.update({ comparing: true, notice: this.operations!.comparisonNotice?.(this.copy) ?? null });
      return true;
    } catch (reason) { this.update({ notice: this.reason(reason) }); return false; }
    finally { this.update({ pending: false }); }
  }
  async exitComparison(key: string): Promise<boolean> {
    if (this.state.pending || this.state.phase !== 'reviewing') return false;
    if (key !== this.state.key || this.copy === undefined) {
      this.update({ notice: key !== this.state.key
        ? '未退出双视图：审阅任务已变化，请回到原任务后重试。'
        : '未退出双视图：找不到本次对比副本的安全关闭记录，请检查副本后手动关闭。' });
      return false;
    }
    this.update({ pending: true });
    try {
      this.assertCurrent();
      const issue = await this.operations!.closeBefore(this.copy);
      if (issue) { this.update({ notice: `未退出双视图：${issue}` }); return false; }
      this.copy = undefined;
      this.update({ comparing: false, comparisonSheet: undefined, notice: null });
      return true;
    } catch (reason) {
      this.update({ notice: `未退出双视图：${this.reason(reason)}` });
      return false;
    } finally { this.update({ pending: false }); }
  }
  async confirm(key: string): Promise<boolean> {
    if (this.state.pending) return false;
    if (this.state.phase !== 'reviewing') return false;
    if (key !== this.state.key || !this.receipt) {
      this.update({ notice: key !== this.state.key
        ? '确认未完成：此按钮对应的任务已变化，请使用当前任务的审阅入口。'
        : '确认未完成：本次执行回执不可用，请保留当前工作簿并核对执行记录，不要重复执行。' });
      return false;
    }
    this.update({ pending: true });
    let cleaningMarker = false;
    try {
      this.assertCurrent();
      cleaningMarker = true;
      await this.clearMarker();
      cleaningMarker = false;
      this.update({ markerPending: false });
      this.assertCurrent();
      await this.operations!.validateResult?.(this.receipt);
      this.assertCurrent();
      this.operations!.accepted(this.receipt);
      this.update({ phase: 'confirmed', notice: null });
      /*
       * 宿主侧已经接受了结果，**从这一刻起单元格就是"已确认"的**，不再回退。
       * 但"这次审阅处理过"还得落进执行记录：写不进去时只能诚实说"记录没写成"，
       * 并留一个只重发这条决定的入口（`retryDecision`）。绝不能把它说成
       * "确认失败、请重新执行"，也绝不能假装已经落盘。
       */
      try {
        await this.persistDecision('confirmed');
        this.update({ decisionPending: null });
      } catch (reason) {
        this.update({
          decisionPending: 'confirmed',
          notice: `结果已接受，但审阅状态没有写进执行记录：${this.reason(reason)}`
        });
        await this.closeBefore();
        return false;
      }
      await this.closeBefore();
      return true;
    } catch (reason) {
      /*
       * 按实际失败阶段分类；结果核对或接受失败不能冒充标记清理失败。
       *
       *  1. 当前性不成立（工作簿/授权/计划已变）——唯一的出路是回到本次执行的原表，
       *     再点一次确认。这时提"重试清理标记"是误导：重试只清标记，清不掉"目标不对"。
       *  2. 移除本次标记失败——这才是可重试状态：计划已经写完了，用户要的只是把标记
       *     撤下。不能报成"确认失败，请重新执行"。
       *
       * 只有清理标记阶段给出「重试清理标记」（`markerPending`），其他阶段保留原始原因。
       */
      const markerFailed = cleaningMarker && !(reason instanceof ReviewNotCurrentError);
      this.update({
        notice: markerFailed
          ? `确认未完成：${this.reason(reason)} 可重试清理标记；重试只移除本次标记，不会再次写入。`
          : `确认未完成：${this.reason(reason)}`,
        markerPending: markerFailed && this.marker !== undefined
      });
      return false;
    }
    finally { this.update({ pending: false }); }
  }
  /**
   * 只重试**移除本次标记**。
   *
   * 与 `confirm()` 的区别：这里不重新校验结果、不再调用 `accepted`，也不会
   * 触发任何写入或撤销。它只处理"标记清理失败"这一种可重试状态。
   */
  async retryMarkerCleanup(key: string): Promise<boolean> {
    if (key !== this.state.key || this.state.pending || !this.receipt) return false;
    const phase = this.state.phase;
    if (phase !== 'reviewing' && phase !== 'confirmed' && phase !== 'discarded') return false;
    this.update({ pending: true });
    try {
      await this.clearMarker();
      // 已确认的保持 confirmed；已放弃/审阅中的保持在原阶段，只把提示清掉。
      this.update({ notice: null, markerPending: false });
      return true;
    } catch (reason) {
      this.update({ notice: `审阅标记仍未移除：${this.reason(reason)}` });
      return false;
    } finally { this.update({ pending: false }); }
  }
  /**
   * 只重试**把这次决定写进执行记录**。
   *
   * 与 `confirm()` / `discard()` 的区别：宿主侧的决定已经成立，这里不再清标记、
   * 不再校验结果、不再执行、也**不再恢复**。重试的永远只是那一条持久事实。
   */
  async retryDecision(key: string): Promise<boolean> {
    const decision = this.state.decisionPending;
    if (!decision || key !== this.state.key || this.state.pending) return false;
    this.update({ pending: true });
    try {
      await this.persistDecision(decision);
      this.update({ decisionPending: null, notice: null });
      return true;
    } catch (reason) {
      this.update({ notice: `审阅状态仍未写进执行记录：${this.reason(reason)}` });
      return false;
    } finally { this.update({ pending: false }); }
  }
  /**
   * **外部入口**已经撤销了这次执行（例如结果卡上的「撤销本次执行」）。
   *
   * 为什么需要一条单独的通道：那个入口走的是宿主自己的恢复点，不是这里的
   * `discard()`。若不同步，固定操作条会继续显示「请查看主表中的执行结果」并
   * 提供「确认变更」——用户刚撤销完，界面却劝他确认一份已被还原的结果；
   * 「保存为工具」资格也可能仍然开着，等于把一次已撤销的写入固化成工具。
   *
   * 所以这里只做**状态同步**：不调用 `restore`（撤销已经发生，再调一次会二次恢复），
   * 也不再写表；清掉本次标记并把阶段推进到终态。
   */
  async settleExternally(executionId: string): Promise<boolean> {
    if (!executionId || this.state.executionId !== executionId) return false;
    if (this.state.phase !== 'reviewing' && this.state.phase !== 'confirmed') return false;
    if (this.state.pending) return false;
    this.update({ pending: true });
    try {
      try { await this.clearMarker(); this.update({ markerPending: false }); }
      catch (reason) { this.update({ notice: `审阅标记未能全部移除：${this.reason(reason)}`, markerPending: true }); }
      this.update({ phase: 'discarded', notice: this.state.notice ?? null });
      /*
       * 「撤销」也是审阅的一种终态：确认过再撤销，这条审阅照样不该在刷新后
       * 重新冒出来。写失败只留可重试项，不改判已经发生的撤销。
       */
      try {
        await this.persistDecision('undone');
        this.update({ decisionPending: null });
      } catch (reason) {
        this.update({
          decisionPending: 'undone',
          notice: `本次执行已撤销；审阅状态没有写进执行记录：${this.reason(reason)} 可重试记录，不会重复撤销。`
        });
      }
      await this.closeBefore();
      return true;
    } finally { this.update({ pending: false }); }
  }
  async discard(key: string): Promise<boolean> {
    if (key !== this.state.key || this.state.phase !== 'reviewing' || this.state.pending || !this.receipt) return false;
    this.update({ pending: true });
    try {
      this.assertCurrent();
      /*
       * **先恢复，再清标记。**
       *
       * 顺序反过来会让"标记清理失败"把恢复整个拦下：用户点了放弃，主表却还是执行后
       * 的状态，而他看到的原因是"标记没清掉"。那两件事必须分开：
       *  - 恢复是业务结论，只能由真实撤销适配器宣告；
       *  - 标记清理是收尾，失败要单独说，并且**不能**把已完成的恢复改成失败。
       */
      await this.operations!.restore(this.receipt);
      this.update({ phase: 'discarded', notice: null });
      try { await this.clearMarker(); }
      catch (reason) {
        this.update({ notice: `主表已恢复到执行前；审阅标记未能全部移除：${this.reason(reason)} 可重试清理，不会重复恢复。`,
          markerPending: true });
      }
      /*
       * 恢复是业务结论，**已经发生**；"放弃"这条持久事实写不进去是另一件事。
       * 后者失败只留可重试的 `decisionPending` —— 重试只重发这条决定，
       * 不会回到宿主再恢复一次（那会把用户此后的编辑一起抹掉）。
       */
      try {
        await this.persistDecision('discarded');
        this.update({ decisionPending: null });
      } catch (reason) {
        this.update({
          decisionPending: 'discarded',
          notice: `主表已恢复到执行前；审阅状态没有写进执行记录：${this.reason(reason)} 可重试记录，不会重复恢复。`
        });
      }
      await this.closeBefore();
      return true;
    } catch (reason) { this.update({ notice: `未能放弃本次变更：${this.reason(reason)}` }); return false; }
    finally { this.update({ pending: false }); }
  }
}
