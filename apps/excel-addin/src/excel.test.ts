import { afterEach, describe, expect, it, vi } from "vitest";
import {
  appendOfficeRangeCheckpoint,
  classifyOfficeActionState,
  dataEpochsChanged,
  executeAction,
  incompleteActionResults,
  matrixVerificationCriteria,
  missingSchemaRequirements,
  planLiveness,
  officeRecoverySupport,
  preflightPlanActions,
  snapshotDataEpochs,
  sourceFingerprintForSnapshot,
  sortedRangePasses,
  toolSchemaFingerprintForSnapshot,
  undoExecution,
  verificationGaps,
  valuesEqual
} from "./excel";
import type {
  AnalysisPlan,
  CellValue,
  DataFilter,
  ExecutionUndoSnapshot,
  ExcelAction
} from "./contracts";

afterEach(() => {
  vi.unstubAllGlobals();
});

describe("Office action checkpoint recovery", () => {
  const before = {
    actionIndex: 0,
    sheet: "Sheet1",
    range: "A1",
    formulas: [[null]],
    numberFormat: [["General"]],
    fillColor: "#FFFFFF",
    fontBold: false,
    fontColor: "#000000",
    format: null
  };
  const baseObserved = {
    formulas: [[null]],
    numberFormat: [["General"]],
    fillColor: "#FFFFFF",
    fontBold: false,
    fontColor: "#000000"
  };

  it("number-format recovery requires distinguishable evidence and unchanged content", () => {
    const action: ExcelAction = {type:"setNumberFormat",sheet:"Sheet1",range:"A1",formatCode:"0.00"};
    expect(classifyOfficeActionState(action,before,{...baseObserved,numberFormat:[["0.00"]]})).toBe("applied");
    expect(classifyOfficeActionState(action,before,baseObserved)).toBe("not_applied");
    expect(classifyOfficeActionState(action,{...before,numberFormat:[["0.00"]]},
      {...baseObserved,numberFormat:[["0.00"]]})).toBe("unknown");
    expect(classifyOfficeActionState(action,before,{...baseObserved,numberFormat:[["0.00"]],formulas:[["manual edit"]]})).toBe("unknown");
    expect(classifyOfficeActionState(action,before,{...baseObserved,numberFormat:[]})).toBe("unknown");
  });

  it("distinguishes an applied write, an untouched range and an unknown conflict", () => {
    const action: ExcelAction = {
      type: "writeValues",
      sheet: "Sheet1",
      range: "A1",
      values: [["done"]]
    };
    expect(
      classifyOfficeActionState(action, before, {
        ...baseObserved,
        formulas: [["done"]]
      })
    ).toBe("applied");
    expect(classifyOfficeActionState(action, before, baseObserved)).toBe(
      "not_applied"
    );
    expect(
      classifyOfficeActionState(action, before, {
        ...baseObserved,
        formulas: [["manual edit"]]
      })
    ).toBe("unknown");
  });

  it("judges formula actions by formula text, never by the computed result", () => {
    /*
     * `=数据!A1*2` 与 `=2*2` 在真实 Excel 里算出同一个数，但它们是两个写入目标。
     * 判据比的是 `range.formulas`（公式文本），所以"结果相同"永远不会被认成"已写入"。
     */
    const action: ExcelAction = {
      type: "writeFormulas",
      sheet: "Sheet1",
      range: "A1",
      formulas: [["=数据!A1*2"]]
    };
    const beforeFormula = { ...before, formulas: [["=数据!A1"]] as CellValue[][] };

    expect(
      classifyOfficeActionState(action, beforeFormula, {
        ...baseObserved,
        formulas: [["=数据!A1*2"]]
      })
    ).toBe("applied");
    expect(
      classifyOfficeActionState(action, beforeFormula, {
        ...baseObserved,
        formulas: [["=2*2"]]
      })
    ).toBe("unknown");
    expect(classifyOfficeActionState(action, beforeFormula, { ...baseObserved, formulas: [["=数据!A1"]] })).toBe(
      "not_applied"
    );
    // 只写了一部分（矩阵里一格对、一格不对）同样不给"已写入"。
    const pair: ExcelAction = {
      type: "writeFormulas",
      sheet: "Sheet1",
      range: "A1:A2",
      formulas: [["=数据!A1*2"], ["=数据!A1*3"]]
    };
    expect(
      classifyOfficeActionState(
        pair,
        { ...beforeFormula, range: "A1:A2", formulas: [["=数据!A1"], ["=数据!A1"]] },
        { ...baseObserved, formulas: [["=数据!A1*2"], ["=数据!A1"]] }
      )
    ).toBe("unknown");
  });

  it("limits automatic resume to independently verifiable range actions", () => {
    const supported: AnalysisPlan = {
      id: "plan-1",
      title: "write",
      summary: "write",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "setFill",
          sheet: "Sheet1",
          range: "A1",
          color: "#00FF00"
        }
      ]
    };
    expect(officeRecoverySupport(supported).supported).toBe(true);
    expect(
      officeRecoverySupport({
        ...supported,
        actions: [{ type: "deleteWorksheet", sheet: "Sheet1" }]
      }).supported
    ).toBe(false);
    expect(
      officeRecoverySupport({
        ...supported,
        actions: [
          {
            type: "writeFormulas",
            sheet: "Sheet1",
            range: "A1:A2",
            formulas: [["=1"], ["=1"]],
            formulaR1C1: "=RC[-1]"
          }
        ]
      }).supported
    ).toBe(false);
    // `copyRange` 走 `copyFrom` 原生路径，不是"展开成 writeValues"的模式，
    // 所以不在跨重启恢复白名单里 —— 这是**明确拒绝**，不是静默失败或忘了实现。
    expect(
      officeRecoverySupport({
        ...supported,
        actions: [
          {
            type: "copyRange",
            sheet: "Sheet1",
            sourceSheet: "Sheet2",
            sourceRange: "A1",
            targetRange: "B1",
            copyType: "values",
            skipBlanks: false,
            transpose: false
          }
        ]
      })
    ).toEqual({ supported: false, reason: "第 1 步 copyRange 暂不支持跨重启自动续跑" });
  });

  it("judges read/write overlap by the attested source dependency, not the fingerprint scope", () => {
    /*
     * 三者口径必须分开：指纹覆盖范围（端上取本次授权范围，含写入目标）／实际来源
     * 依赖（本机可信记账）／写入目标（actions[].sheet）。
     * 拿指纹范围判重叠 = 每个正常计划都"会修改来源表" → 登记断点恢复永不可达。
     */
    const plan: AnalysisPlan = {
      id: "plan-dependency-1",
      title: "汇总到结果表",
      summary: "从数据表汇总写到结果表",
      assumptions: [],
      warnings: [],
      actions: [
        { type: "writeValues", sheet: "结果", range: "A1", values: [["ok"]] }
      ],
      sourceFingerprintSheets: ["数据", "结果"]
    };

    // 依赖不确定：退回指纹范围 → 既有的保守拒绝条件原样保留。
    const uncertain = officeRecoverySupport(plan);
    expect(uncertain.supported).toBe(false);
    expect(uncertain.reason).toContain("无法确定来源与目标是否重叠");

    // 可信记账说"只读了数据表"：来源与目标明确不重叠 → 可以登记。
    expect(
      officeRecoverySupport({ ...plan, sourceDependencySheets: ["数据"] }).supported
    ).toBe(true);

    // 记账里确实含写入目标 → 真重叠，照旧拒绝（不因为能摘掉就摘掉）。
    const overlapping = officeRecoverySupport({
      ...plan,
      sourceDependencySheets: ["数据", "结果"]
    });
    expect(overlapping.supported).toBe(false);
    expect(overlapping.reason).toContain("会修改来源工作表");

    // 空数组不等于"依赖为空"，仍然按不确定处理。
    expect(
      officeRecoverySupport({ ...plan, sourceDependencySheets: [] }).supported
    ).toBe(false);
  });

  it("builds a cumulative, workbook-bound undo checkpoint", () => {
    const plan: AnalysisPlan = {
      id: "plan-1",
      title: "write",
      summary: "write",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "writeValues",
          sheet: "Sheet1",
          range: "A1",
          values: [["done"]]
        }
      ]
    };
    const checkpoint = appendOfficeRangeCheckpoint({
      plan,
      operationId: "execution-1",
      workbookIdentity: "url:c:/work/report.xlsx",
      before,
      actionIndex: 0,
      postFingerprint: "fnv1a32:12345678"
    });
    expect(checkpoint.coverage).toBe("full");
    expect(checkpoint.workbookIdentity).toBe("url:c:/work/report.xlsx");
    expect(checkpoint.ranges[0].postFingerprint).toBe("fnv1a32:12345678");
  });
});

describe("safe workbook undo", () => {
  function snapshot(
    overrides: Partial<ExecutionUndoSnapshot> = {}
  ): ExecutionUndoSnapshot {
    return {
      planId: "plan-1",
      executionId: "execution-1",
      capturedAt: "2026-09-06T00:00:00.000Z",
      coverage: "full",
      postStateCoverage: "complete",
      ranges: [],
      createdWorksheets: [],
      createdWorksheetStates: [],
      deletedWorksheets: [],
      skippedWorksheets: [],
      ...overrides
    };
  }

  it("refuses an undo snapshot whose write-after state is incomplete", async () => {
    vi.stubGlobal("Excel", {
      run: async (callback: (context: object) => Promise<void>) => callback({})
    });

    await expect(
      undoExecution(snapshot({ postStateCoverage: "partial" }))
    ).rejects.toThrow("缺少完整的执行后状态校验");
  });

  it("refuses to apply a snapshot to another workbook", async () => {
    vi.stubGlobal("Office", {
      context: { document: { url: "C:\\work\\other.xlsx" } }
    });
    vi.stubGlobal("Excel", {
      run: async (callback: (context: object) => Promise<void>) => callback({})
    });

    await expect(
      undoExecution(
        snapshot({ workbookIdentity: "url:c:/work/source.xlsx" })
      )
    ).rejects.toThrow("当前已不是生成这份撤销数据的工作簿");
  });
});

describe("runtime matrix verification", () => {
  it("splits outputs larger than 500 rows into value-level checks", () => {
    const matrix: CellValue[][] = Array.from({ length: 1001 }, (_, index) => [
      `影院-${index}`,
      index
    ]);

    const criteria = matrixVerificationCriteria("结果", matrix);

    expect(criteria).toHaveLength(3);
    expect(criteria.map((criterion) => "range" in criterion && criterion.range)).toEqual([
      "A1:B500",
      "A501:B1000",
      "A1001:B1001"
    ]);
    expect(
      criteria.map((criterion) =>
        criterion.type === "rangeEquals" ? criterion.expected.length : 0
      )
    ).toEqual([500, 500, 1]);
  });
});

describe("workbook source fingerprint", () => {
  const snapshot = {
    name: "example.xlsx",
    worksheets: [
      {
        name: "数据",
        usedRange: "数据!A1:B2",
        rowCount: 2,
        columnCount: 2,
        headers: ["编码", "金额"],
        dataRows: [["001", 10]],
        truncated: false
      }
    ]
  };

  it("is stable for the same selected source data", () => {
    expect(sourceFingerprintForSnapshot(snapshot, ["数据"])).toBe(
      sourceFingerprintForSnapshot(snapshot, ["数据"])
    );
  });

  it("changes when previewed source data changes", () => {
    const changed = {
      ...snapshot,
      worksheets: [
        {
          ...snapshot.worksheets[0],
          dataRows: [["001", 11]]
        }
      ]
    };
    expect(sourceFingerprintForSnapshot(changed, ["数据"])).not.toBe(
      sourceFingerprintForSnapshot(snapshot, ["数据"])
    );
  });
});

describe("saved tool schema fingerprint", () => {
  const plan: AnalysisPlan = {
    id: "tool-plan",
    title: "按分类拆分",
    summary: "按名称和编码聚合",
    sourceFingerprintSheets: ["数据"],
    assumptions: [],
    warnings: [],
    actions: [
      {
        type: "splitGroupAggregate",
        sheet: "数据",
        splitBy: "分类",
        groupBy: ["名称", "编码"],
        metrics: [
          {
            operation: "countRows",
            outputName: "数量",
            ratioOutputName: "占比"
          }
        ],
        includeBlankSplitValues: false,
        existingSheetPolicy: "rename",
        maxOutputSheets: 100
      }
    ]
  };
  const snapshot = {
    worksheets: [
      {
        name: "数据",
        usedRange: "数据!A1:D20",
        rowCount: 20,
        columnCount: 4,
        headers: ["名称", "编码", "分类", "备注"],
        dataRows: [["甲", "001", "A", "旧值"]],
        truncated: false
      }
    ]
  };

  it("allows row, value, range and column-order changes", () => {
    const changed = {
      worksheets: [
        {
          ...snapshot.worksheets[0],
          usedRange: "数据!F8:I12",
          rowCount: 5,
          headers: ["备注", "分类", "编码", "名称"],
          dataRows: [["新值", "B", "002", "乙"]]
        }
      ]
    };

    expect(toolSchemaFingerprintForSnapshot(plan, changed)).toBe(
      toolSchemaFingerprintForSnapshot(plan, snapshot)
    );
  });

  it("allows unrelated fields to be added or removed", () => {
    const changed = {
      worksheets: [
        {
          ...snapshot.worksheets[0],
          headers: ["分类", "编码", "名称", "新增说明"]
        }
      ]
    };

    expect(toolSchemaFingerprintForSnapshot(plan, changed)).toBe(
      toolSchemaFingerprintForSnapshot(plan, snapshot)
    );
  });

  it("rejects missing required fields or source sheets", () => {
    const missingField = {
      worksheets: [
        {
          ...snapshot.worksheets[0],
          headers: ["名称", "分类", "备注"]
        }
      ]
    };

    expect(toolSchemaFingerprintForSnapshot(plan, missingField)).not.toBe(
      toolSchemaFingerprintForSnapshot(plan, snapshot)
    );
    expect(toolSchemaFingerprintForSnapshot(plan, { worksheets: [] })).not.toBe(
      toolSchemaFingerprintForSnapshot(plan, snapshot)
    );
  });
});

describe("plan liveness tiering", () => {
  const computeAction: ExcelAction = {
    type: "computeValues",
    sheet: "结果",
    sourceSheet: "数据",
    hasHeaders: true,
    includeHeaders: true,
    destinationCell: "A1",
    query: {
      mode: "aggregate",
      groupBy: ["分类"],
      metrics: [{ operation: "sum", field: "金额", outputName: "合计" }]
    }
  };

  function planWith(actions: ExcelAction[]): AnalysisPlan {
    return {
      id: "liveness-plan",
      title: "汇总",
      summary: "按分类汇总金额",
      sourceFingerprintSheets: ["数据"],
      assumptions: [],
      warnings: [],
      actions
    };
  }

  it("treats execute-time evaluation as live and baked matrices as mixed", () => {
    expect(planLiveness(planWith([computeAction]))).toBe("live");
    expect(
      planLiveness(
        planWith([
          {
            type: "writeFormulas",
            sheet: "结果",
            range: "B2",
            formulas: [["=SUM(数据!B:B)"]]
          }
        ])
      )
    ).toBe("live");
    expect(
      planLiveness(
        planWith([
          computeAction,
          { type: "writeValues", sheet: "结果", range: "D1", values: [[1]] }
        ])
      )
    ).toBe("mixed");
  });

  it("passes live plans whose source sheets and fields still exist", () => {
    // 值改了、行数变了、无关列增删 —— live 计划照样能执行，这正是它存在的理由。
    expect(
      missingSchemaRequirements(planWith([computeAction]), {
        worksheets: [
          {
            name: "数据",
            usedRange: "数据!A1:C9",
            rowCount: 9,
            columnCount: 3,
            headers: ["分类", "金额", "新增备注"],
            dataRows: [["甲", 999]],
            truncated: false
          }
        ]
      })
    ).toEqual([]);
  });

  it("names the missing sheet or field so live plans still reject real breakage", () => {
    expect(
      missingSchemaRequirements(planWith([computeAction]), {
        worksheets: [
          {
            name: "数据",
            usedRange: "数据!A1:B9",
            rowCount: 9,
            columnCount: 2,
            headers: ["分类", "已改名的金额"],
            dataRows: [["甲", 1]],
            truncated: false
          }
        ]
      })
    ).toEqual(["「数据」的字段「金额」"]);

    expect(
      missingSchemaRequirements(planWith([computeAction]), { worksheets: [] })
    ).toEqual(["工作表「数据」"]);
  });
});

describe("data epoch safety gate", () => {
  it("reports unchanged when snapshot matches current epochs", () => {
    const snapshot = snapshotDataEpochs(["数据", "预售"]);
    expect(dataEpochsChanged(snapshot)).toBe(false);
  });

  it("detects a bumped sheet epoch as changed", () => {
    const snapshot = snapshotDataEpochs(["数据"]);
    const stale = { ...snapshot, 数据: (snapshot["数据"] ?? 0) - 1 };
    expect(dataEpochsChanged(stale)).toBe(true);
  });

  it("detects a bumped global epoch as changed", () => {
    const snapshot = snapshotDataEpochs(["数据"]);
    const stale = { ...snapshot, __global__: (snapshot.__global__ ?? 0) - 1 };
    expect(dataEpochsChanged(stale)).toBe(true);
  });

  it("treats an unknown sheet with a nonzero epoch as changed", () => {
    const snapshot = snapshotDataEpochs([]);
    const stale = { ...snapshot, 未知表: 5 };
    expect(dataEpochsChanged(stale)).toBe(true);
  });
});

describe("Excel verification value equivalence", () => {
  it("accepts harmless numeric text coercion", () => {
    expect(valuesEqual(43122301, "43122301")).toBe(true);
    expect(valuesEqual("43122301", 43122301)).toBe(true);
  });

  it("rejects numeric coercion that loses identifier information", () => {
    expect(valuesEqual(1105882025, "001105882025")).toBe(false);
  });

  it("accepts negligible floating point differences", () => {
    expect(valuesEqual(0.1 + 0.2, 0.3)).toBe(true);
  });
});

describe("Excel plan preflight", () => {
  const plan: AnalysisPlan = {
    id: "preflight-plan",
    title: "预检",
    summary: "执行前发现跨步骤问题",
    assumptions: [],
    warnings: [],
    actions: [
      {
        type: "writeValues",
        sheet: "结果",
        range: "A1",
        values: [[1]]
      },
      {
        type: "copyRange",
        sheet: "复制结果",
        sourceSheet: "不存在",
        sourceRange: "A1",
        targetRange: "A1",
        copyType: "values",
        skipBlanks: false,
        transpose: false
      },
      {
        type: "createWorksheet",
        sheet: "后续步骤"
      }
    ]
  };

  it("finds a later missing source before any action runs", () => {
    expect(preflightPlanActions(plan, ["数据"])).toEqual([
      {
        index: 1,
        message: "未找到复制源工作表「不存在」"
      }
    ]);
  });

  it("rejects unauthorized existing sheets before any action runs", () => {
    const authorizationPlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "writeValues",
          sheet: "秘密",
          range: "A1",
          values: [[1]]
        },
        { type: "deleteWorksheet", sheet: "秘密" },
        {
          type: "copyRange",
          sheet: "复制结果",
          sourceSheet: "秘密",
          sourceRange: "A1",
          targetRange: "A1",
          copyType: "values",
          skipBlanks: false,
          transpose: false
        },
        {
          type: "createPivotTable",
          sheet: "透视结果",
          sourceSheet: "秘密",
          sourceRange: "A1:B3",
          name: "UnauthorizedPivot",
          destinationCell: "A1",
          rowFields: [],
          columnFields: [],
          valueFields: []
        },
        { type: "createWorksheet", sheet: "秘密" }
      ]
    };

    expect(
      preflightPlanActions(
        authorizationPlan,
        ["授权", "秘密"],
        () => true,
        {},
        ["授权"]
      )
    ).toEqual([
      {
        index: 0,
        message: "动作 writeValues 尝试写入未授权的工作表「秘密」"
      },
      {
        index: 1,
        message: "动作 deleteWorksheet 尝试写入未授权的工作表「秘密」"
      },
      {
        index: 2,
        message: "动作 copyRange 尝试读取未授权的工作表「秘密」"
      },
      {
        index: 3,
        message: "动作 createPivotTable 尝试读取未授权的工作表「秘密」"
      },
      {
        index: 4,
        message: "动作 createWorksheet 尝试写入未授权的工作表「秘密」"
      }
    ]);
  });

  it("rejects formulas that read existing sheets outside the authorization", () => {
    /*
     * 公式的跨表依赖藏在**文本**里：动作只声明了写入目标「结果」，`=秘密!A1*2`
     * 却会读一张没被勾选的工作表。只看 `action.sheet` 的授权闸完全看不到它。
     *
     * 口径与读/写闸一致（只拒"已存在且未授权"）：计划自己新建的表此刻还不存在，
     * 外部工作簿引用由 `assertSafeFormula` 的外部文件白名单单独把关。
     */
    const formulaPlan: AnalysisPlan = {
      ...plan,
      actions: [
        { type: "writeFormulas", sheet: "结果", range: "B2", formulas: [["=秘密!A1*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "C2", formulas: [["=数据!A1*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "D2", formulas: [["=后续步骤!A1*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "E2", formulas: [["=INDIRECT(\"A1\")*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "F2", formulas: [["='[外部.xlsx]表1'!A1"]] }
      ]
    };

    expect(
      preflightPlanActions(
        formulaPlan,
        ["结果", "数据", "秘密"],
        () => true,
        {},
        ["结果", "数据"]
      )
    ).toEqual([
      { index: 0, message: "公式引用了未授权的工作表「秘密」" },
      { index: 3, message: "公式含动态引用（INDIRECT / OFFSET），无法核对依赖的工作表" }
    ]);
  });

  it("does not reject same-sheet relative or absolute references as cross-sheet", () => {
    /*
     * 正向锚点：同表引用（`=A1*2`、`=$A$1*2`、`=SUM(A1:A3)`）里没有 `!`，
     * `formulaSheetReferences` 不该把写入目标表「结果」当成"跨表依赖"。
     * 若哪天有人把同表引用也误判成跨表，这个用例会红（preflight 不该对
     * 合法同表公式报"引用了未授权的工作表"）。
     */
    const sameSheetPlan: AnalysisPlan = {
      ...plan,
      actions: [
        { type: "writeFormulas", sheet: "结果", range: "A1", formulas: [["=A2*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "A3", formulas: [["=$A$2*2"]] },
        { type: "writeFormulas", sheet: "结果", range: "A4", formulas: [["=SUM(A1:A3)"]] }
      ]
    };

    expect(
      preflightPlanActions(sameSheetPlan, ["结果"], () => true, {}, ["结果"])
    ).toEqual([]);
  });

  it("allows plans to create genuinely new output sheets", () => {
    const outputPlan: AnalysisPlan = {
      ...plan,
      actions: [
        { type: "createWorksheet", sheet: "新结果" },
        {
          type: "writeValues",
          sheet: "新结果",
          range: "A1",
          values: [[1]]
        }
      ]
    };

    expect(
      preflightPlanActions(
        outputPlan,
        ["授权", "秘密"],
        () => true,
        {},
        ["授权"]
      )
    ).toEqual([]);
  });

  it("reports unsupported Excel API requirements before execution", () => {
    const notePlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "addNote",
          sheet: "数据",
          cell: "A1",
          text: "说明"
        }
      ]
    };

    expect(
      preflightPlanActions(
        notePlan,
        ["数据"],
        (version) => version !== "1.18"
      )
    ).toEqual([
      {
        index: 0,
        message:
          "当前 Excel 不支持此操作（需要 ExcelApi 1.18 或更高版本）"
      }
    ]);
  });

  it("requires APIs that expose chart and PivotTable data sources", () => {
    const objectPlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "createChart",
          sheet: "数据",
          sourceRange: "A1:B3",
          chartType: "ColumnClustered",
          targetRange: "D2"
        },
        {
          type: "createPivotTable",
          sheet: "透视",
          sourceSheet: "数据",
          sourceRange: "A1:B3",
          name: "SummaryPivot",
          destinationCell: "A1",
          rowFields: [],
          columnFields: [],
          valueFields: []
        }
      ]
    };

    expect(
      preflightPlanActions(
        objectPlan,
        ["数据"],
        (version) => version !== "1.12" && version !== "1.15"
      )
    ).toEqual([
      {
        index: 0,
        message:
          "当前 Excel 不支持此操作（需要 ExcelApi 1.12 或更高版本）"
      },
      {
        index: 1,
        message:
          "当前 Excel 不支持此操作（需要 ExcelApi 1.15 或更高版本）"
      }
    ]);
  });

  it("finds matrix size mismatches and object name conflicts", () => {
    const conflictPlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "writeValues",
          sheet: "数据",
          range: "A1:B2",
          values: [[1, 2]]
        },
        {
          type: "createTable",
          sheet: "数据",
          range: "A1:B2",
          name: "SalesData",
          hasHeaders: true
        },
        {
          type: "addNamedRange",
          sheet: "数据",
          name: "salesdata",
          range: "A1:B2"
        },
        {
          type: "createPivotTable",
          sheet: "透视",
          sourceSheet: "数据",
          sourceRange: "A1:B2",
          name: "SummaryPivot",
          destinationCell: "A1:B2",
          rowFields: [],
          columnFields: [],
          valueFields: []
        }
      ]
    };

    expect(
      preflightPlanActions(
        conflictPlan,
        ["数据"],
        () => true,
        {
          tableNames: ["SalesData"],
          pivotTableNames: ["SummaryPivot"]
        }
      )
    ).toEqual([
      {
        index: 0,
        message: "目标区域 A1:B2 是 2×2，但写入矩阵是 1×2"
      },
      {
        index: 1,
        message: "表格或命名区域名称「SalesData」已存在"
      },
      {
        index: 2,
        message: "表格或命名区域名称「salesdata」已存在"
      },
      {
        index: 3,
        message: "数据透视表目标位置必须是单个单元格，当前为 A1:B2"
      },
      {
        index: 3,
        message: "数据透视表名称「SummaryPivot」已存在"
      }
    ]);
  });

  it("detects duplicate image names within the same worksheet", () => {
    const imagePlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "addImage",
          sheet: "数据",
          base64: "image",
          targetRange: "A1:B2",
          name: "Preview"
        },
        {
          type: "addImage",
          sheet: "数据",
          base64: "image",
          targetRange: "D1:E2",
          name: "preview"
        }
      ]
    };

    expect(
      preflightPlanActions(imagePlan, ["数据"], () => true, {
        shapeNamesBySheet: { 数据: ["ExistingShape"] }
      })
    ).toEqual([
      {
        index: 1,
        message: "图片或形状名称「preview」已存在"
      }
    ]);
  });

  it("rejects unknown range names but accepts existing named ranges", () => {
    const rangePlan: AnalysisPlan = {
      ...plan,
      actions: [
        {
          type: "clearRange",
          sheet: "数据",
          range: "not-a-range",
          applyTo: "contents"
        },
        {
          type: "setFill",
          sheet: "数据",
          range: "KnownArea",
          color: "#FFFFFF"
        }
      ]
    };

    expect(
      preflightPlanActions(rangePlan, ["数据"], () => true, {
        namedRangeNames: ["KnownArea"]
      })
    ).toEqual([
      {
        index: 0,
        message:
          "区域「not-a-range」不是有效的 A1 地址或现有命名区域"
      }
    ]);
  });

  it("builds succeeded, failed and not-run action results", () => {
    const results = incompleteActionResults(
      plan,
      new Map([[1, "源工作表不存在"]]),
      [
        {
          index: 0,
          type: "writeValues",
          sheet: "结果",
          status: "succeeded"
        }
      ]
    );

    expect(results).toEqual([
      {
        index: 0,
        type: "writeValues",
        sheet: "结果",
        status: "succeeded"
      },
      {
        index: 1,
        type: "copyRange",
        sheet: "复制结果",
        status: "failed",
        message: "源工作表不存在"
      },
      {
        index: 2,
        type: "createWorksheet",
        sheet: "后续步骤",
        status: "not_run"
      }
    ]);
  });
});

describe("Excel verification coverage", () => {
  it("checks multi-key sorting from the actual range values", () => {
    const values = [
      ["组", "得分"],
      ["A", 2],
      ["A", 1],
      ["B", 3],
      ["B", null]
    ];

    expect(
      sortedRangePasses(
        values,
        [
          { column: 0, ascending: true },
          { column: 1, ascending: false }
        ],
        true
      )
    ).toBe(true);
    expect(
      sortedRangePasses(
        [["组", "得分"], ["B", 3], ["A", 2]],
        [{ column: 0, ascending: true }],
        true
      )
    ).toBe(false);
  });

  it("recognizes sorting, filtering, clearing filters and tables as checked", () => {
    const plan: AnalysisPlan = {
      id: "structured-verification",
      title: "对象验收",
      summary: "验证排序、筛选和表格",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "sortRange",
          sheet: "数据",
          range: "A1:B4",
          keys: [{ column: 1, ascending: false }],
          hasHeaders: true
        },
        {
          type: "filterRange",
          sheet: "数据",
          range: "A1:B4",
          column: 0,
          values: ["A"]
        },
        {
          type: "createTable",
          sheet: "数据",
          range: "A1:B4",
          name: "ResultTable",
          hasHeaders: true
        }
      ],
      acceptanceCriteria: [
        {
          type: "rangeSorted",
          sheet: "数据",
          range: "A1:B4",
          keys: [{ column: 1, ascending: false }],
          hasHeaders: true
        },
        {
          type: "filterApplied",
          sheet: "数据",
          range: "A1:B4",
          column: 0,
          values: ["A"]
        },
        {
          type: "tableExists",
          sheet: "数据",
          range: "A1:B4",
          name: "ResultTable",
          hasHeaders: true
        }
      ]
    };

    expect(verificationGaps(plan)).toEqual([]);
    expect(
      verificationGaps({
        ...plan,
        actions: [{ type: "clearFilter", sheet: "数据" }],
        acceptanceCriteria: [{ type: "filterCleared", sheet: "数据" }]
      })
    ).toEqual([]);
  });

  it("does not treat worksheet existence as verification of formatting", () => {
    const plan: AnalysisPlan = {
      id: "verification-gap",
      title: "格式验证",
      summary: "写值并设置格式",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "writeValues",
          sheet: "结果",
          range: "A1",
          values: [[1]]
        },
        {
          type: "setNumberFormat",
          sheet: "结果",
          range: "A1",
          formatCode: "0.00"
        }
      ],
      acceptanceCriteria: [
        {
          type: "worksheetExists",
          sheet: "结果"
        },
        {
          type: "rangeEquals",
          sheet: "结果",
          range: "A1",
          expected: [[1]]
        }
      ]
    };

    expect(verificationGaps(plan)).toEqual([
      {
        index: 1,
        type: "setNumberFormat",
        sheet: "结果",
        message:
          "第 2 步 setNumberFormat 已执行，但当前验收协议不能独立验证该操作的具体效果"
      }
    ]);
  });

  it("recognizes independently checked formats, validation and freeze panes", () => {
    const plan: AnalysisPlan = {
      id: "format-verification",
      title: "格式验收",
      summary: "验证格式、数据验证与冻结窗格",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "setFill",
          sheet: "结果",
          range: "A1:B2",
          color: "#DFF3E4"
        },
        {
          type: "setNumberFormat",
          sheet: "结果",
          range: "B2",
          formatCode: "0.00"
        },
        {
          type: "setDataValidation",
          sheet: "结果",
          range: "B2:B10",
          validationType: "wholeNumber",
          values: [],
          formula1: 0,
          formula2: 100,
          operator: "between",
          allowBlank: false
        },
        {
          type: "freezePanes",
          sheet: "结果",
          rows: 1,
          columns: 2
        }
      ],
      acceptanceCriteria: [
        {
          type: "rangeFormatMatches",
          sheet: "结果",
          range: "A1:B2",
          fillColor: "#DFF3E4"
        },
        {
          type: "rangeFormatMatches",
          sheet: "结果",
          range: "B2",
          numberFormat: "0.00"
        },
        {
          type: "dataValidationMatches",
          sheet: "结果",
          range: "B2:B10",
          validationType: "wholeNumber",
          values: [],
          formula1: 0,
          formula2: 100,
          operator: "between",
          allowBlank: false
        },
        {
          type: "freezePanesMatches",
          sheet: "结果",
          rows: 1,
          columns: 2
        }
      ]
    };

    expect(verificationGaps(plan)).toEqual([]);
  });

  it("recognizes chart and PivotTable object checks", () => {
    const plan: AnalysisPlan = {
      id: "object-verification",
      title: "对象验收",
      summary: "核对图表与数据透视表",
      assumptions: [],
      warnings: [],
      actions: [
        {
          type: "createChart",
          sheet: "数据",
          sourceRange: "A1:B3",
          chartType: "ColumnClustered",
          title: "得分",
          targetRange: "D2"
        },
        {
          type: "createPivotTable",
          sheet: "透视",
          sourceSheet: "数据",
          sourceRange: "A1:B3",
          name: "SummaryPivot",
          destinationCell: "A1",
          rowFields: ["人员"],
          columnFields: [],
          valueFields: [{ field: "得分", aggregation: "sum" }]
        }
      ],
      acceptanceCriteria: [
        {
          type: "chartExists",
          sheet: "数据",
          name: "Chart 1",
          sourceRange: "A1:B3",
          chartType: "ColumnClustered",
          title: "得分",
          targetRange: "D2"
        },
        {
          type: "pivotTableExists",
          sheet: "透视",
          sourceSheet: "数据",
          sourceRange: "A1:B3",
          name: "SummaryPivot",
          destinationCell: "A1",
          rowFields: ["人员"],
          columnFields: [],
          valueFields: [{ field: "得分", aggregation: "sum" }]
        }
      ]
    };

    expect(verificationGaps(plan)).toEqual([]);
  });

  it("recognizes deterministic value and worksheet checks", () => {
    const plan: AnalysisPlan = {
      id: "verification-covered",
      title: "确定性验证",
      summary: "创建并写入",
      assumptions: [],
      warnings: [],
      actions: [
        { type: "createWorksheet", sheet: "结果" },
        {
          type: "writeValues",
          sheet: "结果",
          range: "A1:B1",
          values: [[1, 2]]
        }
      ],
      acceptanceCriteria: [
        { type: "worksheetExists", sheet: "结果" },
        {
          type: "rangeEquals",
          sheet: "结果",
          range: "A1:B1",
          expected: [[1, 2]]
        }
      ]
    };

    expect(verificationGaps(plan)).toEqual([]);
  });
});

describe("executeAction filtered row-scoped actions", () => {
  type OpCall =
    | { op: "clear"; row: number; applyTo: string }
    | { op: "delete"; row: number; shift: string };

  interface MockWorld {
    context: unknown;
    calls: OpCall[];
    writes: Array<{ range: string; values: CellValue[][] }>;
  }

  function makeMockExcel(sheets: Record<string, CellValue[][]>): MockWorld {
    const calls: OpCall[] = [];
    const writes: Array<{ range: string; values: CellValue[][] }> = [];

    const makeRange = (address: string, values: CellValue[][] | undefined) => {
      const range: any = {
        values,
        load: () => {},
        getRow: (row: number) => ({
          clear: (applyTo: string) => calls.push({ op: "clear", row, applyTo }),
          delete: (shift: string) => calls.push({ op: "delete", row, shift })
        }),
        getResizedRange: () => {
          const target: any = {};
          Object.defineProperty(target, "values", {
            set(values: CellValue[][]) {
              writes.push({ range: address, values });
            }
          });
          return target;
        }
      };
      return range;
    };

    const makeWorksheet = (name: string) => {
      const worksheet: any = {
        load: () => {},
        isNullObject: false,
        getRange: (address: string) => makeRange(address, sheets[name] ?? [])
      };
      return worksheet;
    };

    const context: any = {
      sync: async () => {},
      workbook: {
        worksheets: {
          getItemOrNullObject: (name: string) => makeWorksheet(name),
          getItem: (name: string) => makeWorksheet(name),
          add: (name: string) => makeWorksheet(name)
        }
      }
    };

    return { context, calls, writes };
  }

  const rows: CellValue[][] = [
    ["人员", "得分"],
    ["阿里", 44],
    ["企鹅", -3],
    ["阿里", 50],
    ["企鹅", -8]
  ];

  const collector = { createdWorksheets: [], overwrittenRanges: [] };

  const peopleEquals = (value: string): DataFilter => ({
    field: "人员",
    operator: "equals",
    value
  });

  it("clearRange clears only rows matching the filters", async () => {
    const world = makeMockExcel({ 数据: rows });
    const action: ExcelAction = {
      type: "clearRange",
      sheet: "数据",
      range: "A1:B5",
      applyTo: "contents",
      hasHeaders: true,
      filters: [peopleEquals("阿里")]
    };

    await executeAction(world.context as any, action, 0, collector as any);

    expect(world.calls).toEqual([
      { op: "clear", row: 1, applyTo: "Contents" },
      { op: "clear", row: 3, applyTo: "Contents" }
    ]);
  });

  it("deleteRange deletes matching rows bottom-up to avoid index shifting", async () => {
    const world = makeMockExcel({ 数据: rows });
    const action: ExcelAction = {
      type: "deleteRange",
      sheet: "数据",
      range: "A1:B5",
      shift: "up",
      hasHeaders: true,
      filters: [peopleEquals("阿里")]
    };

    await executeAction(world.context as any, action, 0, collector as any);

    expect(world.calls).toEqual([
      { op: "delete", row: 3, shift: "Up" },
      { op: "delete", row: 1, shift: "Up" }
    ]);
  });

  // Conditional copy now also captures real recovery state; covered in filteredCopyExecution.test.ts.

  it("removeDuplicates deletes only duplicate rows within the filtered set", async () => {
    const world = makeMockExcel({ 数据: rows });
    const action: ExcelAction = {
      type: "removeDuplicates",
      sheet: "数据",
      range: "A1:B5",
      columns: [0],
      hasHeaders: true,
      filters: [peopleEquals("阿里")]
    };

    await executeAction(world.context as any, action, 0, collector as any);

    expect(world.calls).toEqual([{ op: "delete", row: 3, shift: "Up" }]);
  });
});
