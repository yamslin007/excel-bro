/** Evidence is a discriminator only when exactly one side matches. No writes. */
export function classifyInFlightEvidence(beforeMatches: boolean, afterMatches: boolean): "applied" | "not_applied" | "unknown" {
  if (beforeMatches === afterMatches) return "unknown";
  return afterMatches ? "applied" : "not_applied";
}

export const FORMAT_EVIDENCE_AMBIGUOUS_MESSAGE = "写前与预期写后的格式相同，缺少可区分的执行证据，未补记或续跑。请保留现场并核对执行记录；需要重做时先处理原任务，再发送新需求。";
