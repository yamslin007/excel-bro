/**
 * 澄清追问（Clarification）在消息流与底部作答坞之间的单焦点分工判据 —— Excel / WPS 共用纯函数。
 *
 * 解决的问题：
 * 此前待回答的澄清同时在消息流（`ClarificationMessageIntro`）和输入框上方（`ClarificationComposer`）
 * 完整渲染两遍题干与长篇背景说明，占掉窄侧栏 80%+ 视口。
 *
 * 规则：
 * - `active_anchor`：当前正由底部 `ClarificationComposer` 接管作答的非本地映射澄清，
 *   消息流内收束为单行轻量待办锚点（保留题干可访问文本，不重复长说明与指路废话）；
 * - `inline_interactive`：`localMapping` 本地列映射确认（交互控件本就在消息卡内）；
 * - `full_card`：已解决（`resolved`）、取消（`cancelled`）、失效（`invalidated`）或未接管状态，
 *   消息流完整展示题干与结论归档。
 */

export type ClarificationMessageSurfaceMode =
  | "active_anchor"
  | "inline_interactive"
  | "full_card";

export function clarificationMessageSurfaceMode(input: {
  status: string;
  activeInComposer: boolean;
  hasLocalMapping?: boolean;
}): ClarificationMessageSurfaceMode {
  if (input.status === "pending" && input.hasLocalMapping) {
    return "inline_interactive";
  }
  if (input.status === "pending" && input.activeInComposer) {
    return "active_anchor";
  }
  return "full_card";
}
