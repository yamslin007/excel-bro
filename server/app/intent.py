from __future__ import annotations

import json
import re
import uuid
from typing import Any

from .capabilities import capability_int
from .llm import ModelConnection, ModelNotConfiguredError
from .models import (
    IntentCheckRequest,
    IntentCheckResponse,
    IntentClarificationResponse,
    IntentConversationResponse,
    IntentProceedResponse,
    IntentToolResponse,
    QueryRangeRect,
    SourceAuthorizationRequirement,
    MessageUnderstandingRequest,
    MessageUnderstandingResponse,
    MessageConversationResponse,
    MessageContextResponse,
    MessageRecoveryResponse,
    MessageClarificationResponse,
    extract_explicit_query_ranges,
    parse_query_range_rect,
)
from .agent_runtime import AGENT_DECISION_PROMPT, sdk_agent_connection
from .assistant_identity import PRODUCT_IDENTITY_PROMPT



MESSAGE_UNDERSTANDING_PROMPT = PRODUCT_IDENTITY_PROMPT + """

本轮内部任务：先理解消息。当前没有读取工作簿，也没有字段结构或数据。
只根据当前消息、最近对话和附件数量，决定是否需要进入工作簿任务流程。
问候、感谢、普通聊天、能力咨询、无需当前文件即可回答的通用知识问题，直接自然简短回复。
介绍能力时仅概述已授权表的查询、分析和受控写入；已明确授权的修改通过校验后执行一次并回读供审阅，不要求执行前另行确认，不承诺未验证的功能。
涉及当前文件的查询、计算、修改、格式、结构操作，或依赖前文工作簿任务的追问，返回
needs_workbook_context。这只表示需要核对授权后读取字段，不是生成计划、执行或扩大范围的授权。
当前消息优先于旧任务；例如完成任务后的感谢不是继续处理原表。
用户明确要求先讨论、先询问规则且暂不读取工作表时，优先返回 clarification：
把需要用户回答的关键问题和可选答案放入结构化问答，不用 conversation 罗列问题。
一次只问一个关键问题，提供 2–3 个互斥选项（最多三个，不为凑数添加选项；标题简短、说明只用一句话）或必填 fields；未知列名让用户填写，不能编造 A/B 列。
不要生成“其他”选项，客户端自带其他输入。回答不代表授权读取或写入；原请求的禁止读取约束仍有效。
没有上述限制而缺少字段信息时，返回 needs_workbook_context，后续读取授权结构再判断。
附件数量不代表看到了图片；有图片时交给后续视觉阶段，不猜测图片内容。
不得声称已经读取、计算或写入工作簿，不要生成工具调用或操作计划。
recoveryTasks 是本对话仍待处理的任务引用，可能是服务端规划任务 ID，也可能是
preplanning- 开头的本机暂停需求引用；后者尚未建立规划检查点，但原需求仍已保留，可以重新分析。
这些引用不是执行授权。“没有检查点”不代表“没有原需求”，不能据此要求用户重述任务。
当用户要求继续、恢复或查询此前暂停任务时，应结合对话选择 recoveryTasks 中的原任务，
返回 task_recovery，而不是另建工作簿任务或声称没有任务。多个候选且无法判断时，用
conversation 简短询问用户要继续哪一个。感谢、普通追问或明确的新需求不应自动恢复旧任务。
task_recovery 的 action 必须区分用户意图：要求继续、接着做时为 continue；
仅询问进度、核对状态时为 inspect。continue 也必须先核对原任务状态、授权与来源，
不能直接重放已完成操作，不生成计划、不授予写入权限。
附带图片或修改原任务要求时不要用 task_recovery 忽略新增要求，应先澄清。
只返回以下四种 JSON 之一，不使用 Markdown，内容使用简体中文：
{"kind":"conversation","message":"直接回复"}
{"kind":"needs_workbook_context","summary":"需要结合授权表结构理解的任务"}
{"kind":"task_recovery","turnId":"recoveryTasks 中的一个 ID","action":"inspect 或 continue"}
{"kind":"clarification","clarification":{"id":"问题唯一标识","summary":"待确认规则","question":"一个关键问题","reason":"为何需要回答","scopeLabel":"仅讨论需求，未读取工作表","options":[{"id":"one","label":"一种方式","description":"说明","resolution":"用户选中后确认的规则","resolutionMode":"append"},{"id":"two","label":"另一种方式","description":"说明","resolution":"另一规则","resolutionMode":"append"}]}}
"""


def message_understanding_payload(request: MessageUnderstandingRequest) -> dict[str, Any]:
    # Deliberately independent of scope, priorIntent and priorResult projections.
    payload = {
        "prompt": request.prompt,
        "imageCount": request.imageCount,
        "conversation": [item.model_dump() for item in request.conversation],
    }
    if request.recoveryTasks:
        payload["recoveryTasks"] = request.recoveryTasks
    return payload


def parse_message_understanding(content: str, request: MessageUnderstandingRequest) -> MessageUnderstandingResponse:
    text = re.sub(r"^```(?:json)?\s*", "", content.strip())
    text = re.sub(r"\s*```$", "", text)
    payload = json.loads(text)
    if not isinstance(payload, dict):
        raise ValueError("Invalid message routing response")
    if payload.get("kind") == "conversation":
        parsed = MessageConversationResponse.model_validate({**payload, "provider": "model"})
        if request.imageCount:
            return MessageContextResponse(summary="结合附件处理本次需求，需进入后续视觉阶段。")
        return parsed
    if payload.get("kind") == "needs_workbook_context":
        return MessageContextResponse.model_validate({**payload, "provider": "model"})
    if payload.get("kind") == "clarification":
        return MessageClarificationResponse.model_validate({**payload, "provider": "model"})
    if payload.get("kind") == "task_recovery":
        parsed = MessageRecoveryResponse.model_validate({**payload, "provider": "model"})
        if request.imageCount or parsed.turnId not in request.recoveryTasks:
            raise ValueError("Recovery task was not offered by this conversation")
        return parsed
    raise ValueError("Invalid message routing kind")


async def check_message_understanding(
    request: MessageUnderstandingRequest, *, config: ModelConnection | None
) -> MessageUnderstandingResponse:
    if config is None:
        raise ModelNotConfiguredError("尚未配置模型，无法理解这条消息。请先添加模型。")
    from .claude_sdk_agent import check_sdk_message_understanding
    return await check_sdk_message_understanding(request, sdk_agent_connection(config))


INTENT_SYSTEM_PROMPT = PRODUCT_IDENTITY_PROMPT + AGENT_DECISION_PROMPT + """

本轮内部任务：判断用户是在普通交谈，还是提出了工作簿任务；
不能分析数据、计算结果或生成 Excel 操作计划。

图片数量只说明用户添加了附件，不代表你看到了图片。涉及附件内容的任务必须交给
后续视觉规划阶段（proceed，完整保留原需求与只读约束），或提出真正必要的澄清；
不要只凭图片数量声称读懂图片或直接回答图片中的内容。

普通问候、感谢、寒暄、询问你能做什么等不要求操作或读取工作簿的消息，
返回 conversation，并直接给出自然、简短的回复。不要为这类消息返回澄清卡、
查询工具或操作计划。介绍能力时只概述可对已授权工作表进行查询与分析，
写入需先生成预览并经用户确认；不要假装已经读取表格，或承诺未验证的功能。
用户提出了具体的工作簿任务时，不要用 conversation 敷衍；按下述规则选择
tool_request、proceed 或真正必要的 clarification。

仅当存在会实质改变答案或写入结果的多种合理解释时，返回 clarification。
不要因为措辞简短、语气口语化或缺少不影响结果的细节而追问。

重点检查：
- 是否明确使用当前表、用户选中的多张表，还是跨表汇总；
- 用户指定的列位置（如 B 列）或当前表是否与所问指标存在明显语义冲突：结合当前表 usedRange 起始列核对该列对应的 headers 名称（如 A 列起算时 B 列对应第 2 个表头）；若用户尚未在确认记录中坚持原列，且询问“总金额/数值合计/均值”等数值统计而该列表头明显是非数值文本属性（如文本名称、分类、状态等，尤其当 worksheetNames 中另有更匹配的相关表时），必须返回 clarification 主动质疑并让用户选择切换工作表范围（action="editScope"）或确认按当前列处理，不得盲目返回 tool_request；
- 字段、分组层级、指标计算口径，尤其是占比的分子和分母；
- 输出是一张汇总表、每组一张表，还是修改原表；
- 删除、覆盖、清空等高风险动作的目标是否明确。

拆分需求中，“输出工作表名称来自哪个字段”决定拆分维度；“每张结果表内部按
哪个字段分组”决定表内聚合维度。若用户一处说“按 A 拆分”，另一处又要求工作表
按 B 命名，不要把“B 分列显示”这类含义不清的短语作为选项，也不要预设其中一句
一定优先。应使用对称、可直接执行的选项，例如“按 B 建表，每张表内按 A 汇总”
与“按 A 建表，每张表内按 B 汇总”，并在 resolution 中完整保留已明确的指标口径。
若占比的分子是“当前拆分值在某个表内分组中的记录数”，用户所说的“该分组全部
记录数、全部项目数”应理解为分母覆盖该分组中的全部拆分值。不要提供“分母仍为
当前拆分值在该分组中的记录数”这种会让每个非空占比恒为 100% 的选项，除非用户
明确要求分子与分母使用同一数据范围。
拆分选项的 resolution 必须只指定一个工作表命名字段；辅助标识应作为表内字段，
不要擅自把多个字段拼接成拆分键。拆分字段会自动出现在结果列中，不要再把它描述为
表内分组字段。

用户手动选中的工作表是默认且不可扩大的数据边界。不要建议读取未选中的工作表。
用户明确点名了一张 worksheetNames 中可识别、但尚不在 sheets 授权内的来源表时，
这是等待选表授权，不是业务歧义。只读请求仍返回 tool_request、planningGoal=read_only，
在 request.arguments.sheets 和 range 中完整保留用户指定的来源与区域。
这份工具请求只描述意图，不授予读取权限；客户端会在任何来源读取前打开正式选表流程。
不得为此返回“加入来源/改读当前表/其他”的 clarification，不得改读已选的其他表。
来源确实不明确或无法唯一对应目录时，才按真实歧义澄清。
数据范围摘要中的 worksheetNames 列出全部数据工作表名（不含系统表），仅供规划
结构操作（删除、重命名等用户明确要求的工作表）；读取数据仍以 sheets 中的已选
工作表为限。
query_table 同时支持 sourceMode=workbook 和 sourceMode=folder；文件夹模式由受控
pandas 工具读取用户已选择的文件和工作表。
query_table 的 combine.deduplicate / combine.join 仅用于文件夹模式的多表去重或关联；
单表「去重」（修改原表）不是只读查询，不要用 query_table 的 combine 表达。
当前用户需求始终是本轮唯一主任务。最近对话、上一轮结构化意图和上一轮紧凑结果只用于
补全“那最低的呢、换成平均值、只看某地区”等明显依赖前文的省略式追问。只要当前输入
自身已经包含明确的动作和目标，就必须覆盖上一轮任务，不得把旧的拆分、汇总、写入等动作
合并进来，也不得用上一轮 confirmedPrompt 替换当前输入。
用户完成一次确认后，不要重复询问同一个问题；但自定义回答仍存在新的关键歧义时，
可以继续追问。不得超过请求给出的澄清轮次上限；达到上限后，只读查询应采用最合理口径继续并明确假设；
写入需求应返回 proceed 交给后续预览，不得直接执行写入。
若提供了“上次工具失败”，请根据错误和可用字段修正工具参数，不要原样重试。
如果需求明确且属于查询、筛选、比较、统计或汇总，返回 tool_request，让 Excel
本地工具完成确定性计算。只有不需要读取数据即可规划的格式、结构或写入操作才返回
proceed。「去重」「删除重复行」「删除 XX 的行」「清空 XX 的行」都会修改原表，属于
写入操作，应返回 proceed（交给规划 Agent 生成 removeDuplicates / deleteRange /
clearRange 动作），不要返回 tool_request。如果不明确，只问一个最能消除关键歧义的
问题，提供 2 到 3 个互斥选项（最多三个，按相关性排序，不为凑数添加选项；标题简短、说明只用一句话）。每个选项必须标明 resolutionMode：
若该选项会推翻或改变原需求中的拆分维度、输出结构、指标口径或目标，使用 replace，
且 resolution 必须是可独立交给规划 Agent 的完整最终需求；只补充原需求中缺失的
参数时使用 append。
路由示例：“某个对象有多少条记录”是只读统计，必须返回 tool_request，使用名称字段
筛选并以 countRows 聚合；“统计记录数并写入汇总表”明确要求修改工作簿，返回 proceed。
无表头区域不是需要澄清的歧义：用户说“A1:A5 里五个数”“第一行也是数据”“没有表头”时，
query_table 用「列1、列2……」引用这类区域的列，**首行同样计入**。
不要把“第一行是不是表头”“某个单元格是否参与”做成澄清选项。
用户点名了区域（如“来源!A1:B5”“只读 A1:B5”“B2:B3”）时，把同一个区域原样填进
arguments.range，**不要**追问“要不要整表算”，也不要用整表查询代替它。
对明确地址范围的求和、统计或读取，后续规划必须保留该范围，不需要补充单元格个数或表头假设：
confirmedPrompt 中禁止添加用户未提及的“这 N 个单元格”“作为无表头数据”或列名推测；
只要当前输入自身已包含明确动作与明确地址范围，confirmedPrompt 应直接保持用户原话。
但若用户原话自身存在真实自相矛盾（例如原话同时指定明确区域又写出与之不符的单元格数量），必须返回 clarification 请用户确认范围。
用户点名了工作表（如“来源表”“「结果1」”）时，本次查询**必须绑定那张表**：
用 range 带上表名（来源!A1:B5），或用 sheets 列出（["来源"]）。已勾选的工作表只是
允许访问的上限，不是本次查询范围 —— 不要把它们都当成任务目标，也不要因为“都是来源”
就把别的表也塞进来。确实要跨表时才把表名在 sheets 里列全。
只读需求（查看、统计、合计、对比）不得因为“要算出结果”就返回写入口径：
读出结果不需要先写进任何单元格，也不要把写入说成计算的前提。
所有内容使用简体中文。

只返回 JSON，不要使用 Markdown。格式：
{"kind":"conversation","message":"直接给用户的简短回复"}
或
{"kind":"proceed","summary":"我理解的需求","confirmedPrompt":"明确化后的完整需求","planningGoal":"write_preview"}
proceed 与 tool_request 都必须明确 planningGoal：用户明确要求本轮修改工作簿时为 write_preview。
只分析、展示结果、仅预览或明确要求先不要写入时为 read_only，即使给出了表名和目标单元格。
这是本轮后续规划的固定目标，不能为了提前结束任务而改成只读。
或
{"kind":"clarification","clarification":{"id":"短标识","summary":"当前理解",
"question":"需要确认的问题","reason":"为什么需要确认","scopeLabel":"数据范围说明",
"options":[{"id":"选项标识","label":"短标签","description":"解释",
"resolution":"选择后的完整或补充说明","resolutionMode":"append|replace",
"action":"resolve|editScope"}]}}
或
{"kind":"tool_request","summary":"准备执行的本地查询",
"planningGoal":"read_only",
"confirmedPrompt":"明确化后的完整需求",
"request":{"id":"短标识","tool":"query_table","arguments":{
"mode":"rows|aggregate|profile","scope":"selected|active",
"range":"可选，只读矩形区域：必须同时带列字母与起止行号（如 A1:B5 或 来源!B1:B10），严禁填 B:B、A:C、1:5 等整列或整行！整表按列查询或统计时请省略 range，改用 fields/metrics.field 指定列名（或按该表 usedRange 写明起止行号如 B1:B10）",
"sheets":["本次要查的工作表名，如 [\"来源\"]；用户点名了表就必须只写那张"],
"hasHeaders":"可选，true=首行是表头；false=无表头（列名用 列1/列2……）；省略=按内容判断",
"fields":["需要返回的字段"],"filters":[{"field":"字段",
"operator":"equals|notEquals|contains|greaterThan|greaterThanOrEqual|lessThan|lessThanOrEqual|isBlank|isNotBlank",
"value":"可选值"}],"groupBy":["分组字段"],"metrics":[{"operation":"countRows|countDistinct|sum|average|min|max",
"field":"countRows 可省略，其余必填","outputName":"输出字段名","ratioOutputName":"可选，占总量比例的输出名"}],
"profileField":"profile 模式的字段","sortBy":"字段或指标名",
"sortDirection":"asc|desc","limit":20,
"combine":{"mode":"union|deduplicate|join","deduplicateBy":["去重字段"],
"leftSourceSheetId":"关联左表工作表ID","rightSourceSheetId":"关联右表工作表ID",
"leftKey":"左键","rightKey":"右键","joinHow":"inner|left|right|outer"}}}}
""".strip()
MAX_CLARIFICATION_ROUNDS = capability_int(
    "conversation", "maxClarificationRounds"
)

_READ_ONLY_QUERY_PATTERN = re.compile(
    r"(?:有多少(?:条|行|个)?(?:记录|数据)?|多少(?:条|行|个)(?:记录|数据)|"
    r"记录数|数量|查询|查找|查一下|看看|看一下|列出|哪些|哪个|最高|最低|"
    r"平均|均值|合计|总计|总和|总额|总金额|总数|占比|统计|汇总|比较|筛选|是多少|是几)"
)
_MUTATING_INTENT_PATTERN = re.compile(
    r"(?:写入|写到|写回|填入|填写|放到|放入|贴到|导出|修改|更新|替换|覆盖|删除|删掉|清除|清空|"
    r"去重|拆分|分表|新建|创建|插入|追加|移动|复制)"
    r"|(?:生成|建立|制作|排序|设置|调整|合并).{0,16}"
    r"(?:表|工作表|单元格|区域|列|行|公式|格式|样式|颜色|图表|透视表|文件)"
)


def is_explicit_read_only_query(prompt: str) -> bool:
    """Return True when the current request clearly asks only for information.

    This is a generic safety gate, not a business-field parser. It prevents a
    model formatting error from turning an obvious query into an Excel plan;
    the model still decides which authorized fields and filters query_table
    should use.
    """

    normalized = re.sub(r"\s+", "", prompt)
    return bool(
        normalized
        and _READ_ONLY_QUERY_PATTERN.search(normalized)
        and not _MUTATING_INTENT_PATTERN.search(normalized)
    )


def _read_only_routing_fallback(
    request: IntentCheckRequest,
) -> IntentClarificationResponse:
    """Fail closed when a read-only query cannot be routed safely."""

    return IntentClarificationResponse.model_validate(
        {
            "kind": "clarification",
            "provider": "local",
            "clarification": {
                "id": f"readonly-{uuid.uuid4().hex[:10]}",
                "summary": "这是只读查询，本次不会写入 Excel。",
                "question": "意图识别未能生成有效查询，是否按当前数据范围重新查询？",
                "reason": "为避免把查询误转成写入操作，需要重新生成只读查询参数。",
                "scopeLabel": _scope_label(request),
                "options": [
                    {
                        "id": "retry-read-only",
                        "label": "按当前范围查询",
                        "description": "仅重新读取和统计，不修改工作簿。",
                        "resolution": (
                            "仅执行只读查询并直接回答，不生成或执行任何 Excel 写入计划。"
                            f"原始查询：{request.prompt}"
                        ),
                        "resolutionMode": "replace",
                        "action": "resolve",
                    },
                    {
                        "id": "edit-scope",
                        "label": "修改数据范围",
                        "description": "重新选择需要查询的工作表。",
                        "resolution": "修改本次只读查询的数据范围",
                        "resolutionMode": "append",
                        "action": "editScope",
                    },
                ],
            },
        }
    )


def _scope_label(request: IntentCheckRequest) -> str:
    names = [sheet.name for sheet in request.scope.sheets]
    if request.scope.selectionMode == "auto":
        return f"当前工作表：{names[0]}"
    if len(names) <= 3:
        return f"已选择 {len(names)} 张工作表：{'、'.join(names)}"
    return f"已选择 {len(names)} 张工作表：{'、'.join(names[:3])} 等"


_CN_DIGITS = {"零": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_CLAIMED_RANGE_CELL_COUNT = re.compile(
    r"(?:这|该|此|共|一共|总共|的|里|内|中)\s*([0-9]+|[一二两三四五六七八九十]+)\s*个(?:单元格|(?:现有)?数(?:值|字)?)(?!据)"
)
_RANKING_COUNT_PREFIXES = ("前", "后", "最大", "最小", "最高", "最低", "排", "第", "保留")
_EXPLICIT_RANGE_ACTION_PATTERN = re.compile(
    r"(?:计算|求|算一下|统计|汇总|合计|总计|平均|均值|最大|最小|最高|最低|计数|读取|取值|列出|查看|查询|查找)"
)
_UNREQUESTED_HEADER_ASSUMPTION_CLAUSES = (
    re.compile(r"[，,、\s]*把这?\s*(?:[0-9]+|[一二两三四五六七八九十]+)\s*个单元格作为(?:无|有|不含|含)?表头数据"),
    re.compile(r"[，,、\s]*作为(?:无|有|不含|含)?表头数据"),
)
_CELL_COUNT_TOKEN = re.compile(r"([0-9]+|[一二两三四五六七八九十]+)(\s*个单元格)")


def _parse_small_number(token: str) -> int | None:
    if token.isdigit():
        return int(token)
    if token == "十":
        return 10
    if "十" in token:
        left, right = token.split("十", 1)
        tens = 1 if not left else _CN_DIGITS.get(left)
        ones = 0 if not right else _CN_DIGITS.get(right)
        if tens is None or ones is None:
            return None
        return tens * 10 + ones
    if len(token) == 1:
        return _CN_DIGITS.get(token)
    return None


def _extract_claimed_range_cell_count(text: str) -> int | None:
    for match in _CLAIMED_RANGE_CELL_COUNT.finditer(text or ""):
        prefix_window = text[max(0, match.start() - 4) : match.start()]
        if any(marker in prefix_window for marker in _RANKING_COUNT_PREFIXES):
            continue
        parsed = _parse_small_number(match.group(1))
        if parsed is not None:
            return parsed
    return None


def _same_rect_geometry(left: QueryRangeRect, right: QueryRangeRect) -> bool:
    return (
        left.start_row == right.start_row
        and left.end_row == right.end_row
        and left.start_column == right.start_column
        and left.end_column == right.end_column
    )


def _is_self_contained_explicit_range_prompt(prompt: str) -> bool:
    stripped = (prompt or "").strip()
    if not stripped or re.match(r"^(?:那|那么|换成|改成)", stripped):
        return False
    return bool(
        is_explicit_read_only_query(stripped)
        or _MUTATING_INTENT_PATTERN.search(stripped)
        or _EXPLICIT_RANGE_ACTION_PATTERN.search(stripped)
    )


def _explicit_range_count_clarification(
    request: IntentCheckRequest, rect: QueryRangeRect, claimed_count: int
) -> IntentClarificationResponse:
    range_display = f"{rect.sheet}!{rect.address}" if rect.sheet else rect.address
    return IntentClarificationResponse.model_validate(
        {
            "kind": "clarification",
            "provider": "local",
            "clarification": {
                "id": f"range-count-{uuid.uuid4().hex[:10]}",
                "summary": f"区域 {range_display} 实际覆盖 {rect.cell_count} 个单元格，与原话中的“{claimed_count} 个”不一致",
                "question": f"{range_display} 实际包含 {rect.cell_count} 个单元格（{rect.row_count} 行 × {rect.column_count} 列），而需求写了 {claimed_count} 个。请确认要使用的范围：",
                "reason": "原需求同时给出了明确区域地址与不一致的单元格数量，需确认以哪个口径为准。",
                "scopeLabel": _scope_label(request),
                "options": [
                    {
                        "id": "use-stated-range",
                        "label": f"按 {range_display}（{rect.cell_count} 个单元格）处理",
                        "description": f"严格按 {range_display} 覆盖的 {rect.cell_count} 个单元格执行，不扩大或缩小范围。",
                        "resolution": f"以区域 {range_display}（共 {rect.cell_count} 个单元格）为准执行原需求",
                        "resolutionMode": "append",
                        "action": "resolve",
                    }
                ],
                "fields": [
                    {
                        "id": "custom_range",
                        "label": "或直接填写实际要使用的单元格区域",
                        "placeholder": range_display,
                    }
                ],
            },
        }
    )


def _reconcile_explicit_range_intent(
    parsed: IntentProceedResponse | IntentToolResponse,
    request: IntentCheckRequest,
) -> IntentCheckResponse:
    user_ranges = extract_explicit_query_ranges(request.prompt)
    if not user_ranges:
        return parsed

    has_prior_confirmations = bool(
        request.intentConfirmed or (request.taskContext and request.taskContext.confirmations)
    )
    if not has_prior_confirmations and len(user_ranges) == 1:
        u_rect = user_ranges[0]
        claimed_count = _extract_claimed_range_cell_count(request.prompt)
        if (
            claimed_count is not None
            and claimed_count != u_rect.cell_count
            and request.clarificationRound < MAX_CLARIFICATION_ROUNDS
        ):
            return _explicit_range_count_clarification(request, u_rect, claimed_count)

    if isinstance(parsed, IntentToolResponse) and len(user_ranges) == 1:
        u_rect = user_ranges[0]
        args = parsed.request.arguments
        if args.range is None:
            args.range = u_rect.raw
        else:
            m_rect = parse_query_range_rect(args.range)
            if not _same_rect_geometry(u_rect, m_rect):
                raise ValueError("查询区域与用户指定的明确范围不一致")
            if u_rect.sheet is not None and m_rect.sheet is not None and u_rect.sheet != m_rect.sheet:
                raise ValueError("查询区域所属工作表与用户指定的明确范围不一致")

    if not has_prior_confirmations and _is_self_contained_explicit_range_prompt(request.prompt):
        return parsed.model_copy(update={"confirmedPrompt": request.prompt.strip()})

    confirmed = parsed.confirmedPrompt.strip()
    confirmed_ranges = extract_explicit_query_ranges(confirmed)
    for u_rect in user_ranges:
        if not any(_same_rect_geometry(u_rect, c_rect) for c_rect in confirmed_ranges):
            raise ValueError("confirmedPrompt 未保留用户指定的明确范围")
    if "表头" not in request.prompt:
        for pat in _UNREQUESTED_HEADER_ASSUMPTION_CLAUSES:
            confirmed = pat.sub("", confirmed)
    if len(user_ranges) == 1 and _extract_claimed_range_cell_count(request.prompt) is None:
        true_cells = user_ranges[0].cell_count
        confirmed = _CELL_COUNT_TOKEN.sub(f"{true_cells}\\2", confirmed)
    return parsed.model_copy(update={"confirmedPrompt": confirmed.strip()})


_WHOLE_COL_RANGE_RE = re.compile(
    r"^(?:(?P<sheet>(?:'(?:''|[^'])+'|[^!]+))!)?\$?(?P<c1>[A-Za-z]{1,3}):\$?(?P<c2>[A-Za-z]{1,3})$"
)


def _normalize_tool_request_payload(payload: dict[str, Any], request: IntentCheckRequest) -> dict[str, Any]:
    """Normalize benign model nulls and whole-column shorthands before strict schema validation."""
    normalized = dict(payload)
    req_obj = normalized.get("request")
    if not isinstance(req_obj, dict):
        return normalized
    req_copy = dict(req_obj)
    if not isinstance(req_copy.get("id"), str) or not req_copy["id"].strip():
        req_copy["id"] = f"q-{uuid.uuid4().hex[:8]}"
    args = req_copy.get("arguments")
    if isinstance(args, dict):
        args_copy = dict(args)
        for non_null_key in (
            "sheets", "fields", "filters", "groupBy", "metrics",
            "sortDirection", "limit", "scope", "readSemantics",
        ):
            if non_null_key in args_copy and args_copy[non_null_key] is None:
                args_copy.pop(non_null_key, None)
        raw_range = args_copy.get("range")
        if isinstance(raw_range, str):
            stripped_range = raw_range.strip()
            if not stripped_range:
                args_copy["range"] = None
            else:
                col_match = _WHOLE_COL_RANGE_RE.match(stripped_range)
                if col_match and not _WHOLE_COL_RANGE_RE.search(request.prompt or ""):
                    raw_sheet = (col_match.group("sheet") or "").strip()
                    if raw_sheet.startswith("'") and raw_sheet.endswith("'"):
                        sheet_name = raw_sheet[1:-1].replace("''", "'")
                    else:
                        sheet_name = raw_sheet
                    c1 = col_match.group("c1").upper()
                    c2 = col_match.group("c2").upper()
                    target_sheet_meta = None
                    if sheet_name:
                        target_sheet_meta = next(
                            (s for s in request.scope.sheets if s.name == sheet_name), None
                        )
                    elif isinstance(args_copy.get("sheets"), list) and len(args_copy["sheets"]) == 1:
                        target_sheet_meta = next(
                            (s for s in request.scope.sheets if s.name == args_copy["sheets"][0]), None
                        )
                    elif len(request.scope.sheets) == 1:
                        target_sheet_meta = request.scope.sheets[0]
                    if target_sheet_meta and target_sheet_meta.usedRange:
                        try:
                            used_rect = parse_query_range_rect(target_sheet_meta.usedRange)
                            bounded = f"{c1}{used_rect.start_row}:{c2}{used_rect.end_row}"
                            args_copy["range"] = f"{raw_sheet}!{bounded}" if raw_sheet else bounded
                        except ValueError:
                            pass
                    elif sheet_name and sheet_name in request.scope.worksheetNames and c1 == c2:
                        # Unselected sheet named with whole-column shorthand: keep sheet binding for sourceAuthorization.
                        if not args_copy.get("sheets"):
                            args_copy["sheets"] = [sheet_name]
                        args_copy["range"] = None
        metrics = args_copy.get("metrics")
        if isinstance(metrics, list):
            fixed_metrics = []
            for item in metrics:
                if isinstance(item, dict):
                    m_copy = dict(item)
                    if not isinstance(m_copy.get("outputName"), str) or not m_copy["outputName"].strip():
                        op = str(m_copy.get("operation") or "汇总")
                        fld = str(m_copy.get("field") or "记录")
                        m_copy["outputName"] = f"{fld}_{op}"[:200]
                    fixed_metrics.append(m_copy)
                else:
                    fixed_metrics.append(item)
            args_copy["metrics"] = fixed_metrics
        req_copy["arguments"] = args_copy
    normalized["request"] = req_copy
    return normalized


def _parse_model_response(
    content: str, request: IntentCheckRequest
) -> IntentCheckResponse:
    text = re.sub(r"^```(?:json)?\s*", "", content.strip())
    text = re.sub(r"\s*```$", "", text)
    start = text.find("{")
    end = text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("模型没有返回有效的意图判断")
    try:
        payload = json.loads(text[start : end + 1])
    except json.JSONDecodeError:
        payload, _ = json.JSONDecoder().raw_decode(text[start:])
    if payload.get("kind") == "conversation":
        if request.imageCount and not is_explicit_read_only_query(request.prompt):
            return IntentProceedResponse(
                provider="model", summary="结合附件处理本次需求。",
                confirmedPrompt=request.prompt,
                planningGoal="read_only",
            )
        return IntentConversationResponse.model_validate(
            {**payload, "provider": "model"}
        )
    if payload.get("kind") == "proceed":
        parsed_proceed = IntentProceedResponse.model_validate(
            {**payload, "provider": "model"}
        )
        return _reconcile_explicit_range_intent(parsed_proceed, request)
    if payload.get("kind") == "clarification":
        clarification = dict(payload.get("clarification") or {})
        clarification.setdefault("id", f"intent-{uuid.uuid4().hex[:10]}")
        clarification["scopeLabel"] = _scope_label(request)
        return IntentClarificationResponse.model_validate(
            {
                "kind": "clarification",
                "provider": "model",
                "clarification": clarification,
            }
        )
    if payload.get("kind") == "tool_request":
        normalized_payload = _normalize_tool_request_payload(payload, request)
        parsed = IntentToolResponse.model_validate({**normalized_payload, "provider": "model", "sourceAuthorization": None})
        reconciled = _reconcile_explicit_range_intent(parsed, request)
        if not isinstance(reconciled, IntentToolResponse):
            return reconciled
        parsed = reconciled
        if parsed.planningGoal != "read_only" or request.scope.sourceMode != "workbook":
            return parsed
        args = parsed.request.arguments
        names = list(args.sheets or [])
        if args.range and "!" in args.range:
            name = args.range.rsplit("!", 1)[0].strip()
            if name.startswith("'") and name.endswith("'"):
                name = name[1:-1].replace("''", "'")
            if names and names != [name]:
                raise ValueError("查询来源与区域所属表不一致")
            names = [name]
        names = list(dict.fromkeys(names))
        if any(name not in request.scope.worksheetNames for name in names):
            raise ValueError("查询来源不能唯一对应当前工作簿目录")
        selected = {sheet.name for sheet in request.scope.sheets}
        missing = [name for name in names if name not in selected]
        if missing:
            parsed.sourceAuthorization = SourceAuthorizationRequirement(requiredSheets=names, missingSheets=missing)
        return parsed
    raise ValueError("模型返回了未知的意图判断类型")


async def check_intent(
    request: IntentCheckRequest,
    *,
    config: ModelConnection | None,
) -> IntentCheckResponse:
    if config is None:
        raise ModelNotConfiguredError(
            "尚未配置模型，无法理解这条需求。请点击「添加模型」，"
            "填写服务地址、模型 ID 和 API Key 后重试。"
        )
    from .claude_sdk_agent import check_sdk_intent
    return await check_sdk_intent(request, sdk_agent_connection(config))
