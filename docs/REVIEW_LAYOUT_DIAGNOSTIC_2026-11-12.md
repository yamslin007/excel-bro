# FF5 双视图最终核实失败的诊断修复

FF5（前端14037eb1、后端264d4d69）首次 prepare/arrange 返回200，select-sheet返回409。用户画面左K37、右E4；活动格M40并不能证明目标可见。用户展开详情仍只有通用错误，证据见 `outputs/a1-native-run-20261112-format-phase-diagnostic/NATIVE_RESULT.md`。本轮不宣称已修复原生视野根因，也不将它归因于旧 source-format409。

已证实的诊断缺陷：select-sheet HTTP catch 将所有异常改成 LAYOUT_SELECT_UNAVAILABLE；Windows COM 回调通过默认兼容分支可能吞掉内层异常，使最初阶段不可见。新替身用 LAYOUT_VIEWPORT_UNVERIFIED 可在旧接口复现错误码丢失，首次红灯保存在 `outputs/layout-diagnostic-20261112/before-code.log`。

本轮仅修诊断链：窗口归属、子表选择、COM绑定、激活、视野拓扑、选区、缩放、滚动、同步、VisibleRange回读与最终核实标记首个失败阶段；select-sheet保留白名单码，服务端产生 requestId，同一次响应与日志共用。TS/Python同步结构化合同。只投影异常类型与可安全取得的32位数值错误码/HRESULT；未知保持null，不返回原始异常说明、路径、单元格数据、句柄或堆栈。前端通过白名单解码，在既有布局详情呈现码、阶段和编号，不增加测试按钮或自动重试。

严格COM回调只用于这条子表/视野路径；其他桥默认兼容行为不变。窗口身份、授权、Saved证据、单次业务执行、确认/放弃和恢复规则均保持。失败仍保留真实副本和待审阅任务，不靠调整原表内容制造对比。WPS只做离线影响核查，无原生操作；文件夹模式不调用Windows桥。A1整体未放行，A2未开始。

验证与新候选、用户最短步骤见 `outputs/a1-native-run-20261112-layout-diagnostic/VALIDATION.md` 和 `MANUAL_ACCEPTANCE.md`。测试替身写入计数只覆盖替身可观测调用，不等于原生全宿主setter计数。新原生结果未取得前，最终视野根因仍未知。
