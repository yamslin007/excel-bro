import { SOURCE_CHANGED_TASK_STOPPED } from "@excel-bro/core/planningSourceInvalidation";
import { notifyPlanningSourceInvalidated } from "../../excel-addin/src/api";
import { useCompactComparison } from '../../excel-addin/src/hooks/useCompactComparison';
import {WpsNativeRecoveryNotice} from './WpsNativeRecoveryNotice';
import { compactWpsReviewPane } from './compactReviewPane';
import { ReviewTargetConflictError } from '@excel-bro/core/resultReview';
import { ReviewConflictNotice } from '../../excel-addin/src/components/ReviewConflictNotice';
import { useReviewHistoryStatus } from '../../excel-addin/src/hooks/useReviewHistoryStatus';
import { retainExecutionReview } from '../../excel-addin/src/api';
import { TaskResumeComposer } from "../../excel-addin/src/components/TaskResumeComposer";
import {WpsInputReadProbe} from "./WpsInputReadProbe";
import {WpsSelectionProbePanel} from "./WpsSelectionProbePanel";
import {WpsReadonlySelection} from './wpsReadonlySelection';
import {isSdkPlanningModel} from '../../excel-addin/src/modelSelection';
import {canContinueCellCopy,CopyAuthorizationMissing} from "@excel-bro/core/cellCopyContinuation";
import {inspectWpsCellCopy} from "./wpsCellCopyLatest";
import {adoptWpsUndoRecord} from "./wpsPlanExecutor";
import {claimCellCopyRestore} from "../../excel-addin/src/api";
import {getWpsExecutionContinuation} from "../../excel-addin/src/api";
import {prepareWpsLatestCopy} from "./wpsCellCopyLatest";
import {prepareWpsExecutionRecord} from "./wpsPlanExecutor";
import {authorizeNativeSession, prepareNativeSessionPlan, prepareNativeCalculatedPlan, nativeSessionContext, nativeBeforeResult,
  commitNativePlan, discardNativePlan, markNativePlan, clearNativePlanMarks, showNativeComparison, suspendNativeComparison,
  activateNativeComparison, nativeComparisonContext, nativeRecordPrepared, finishNativeRecoveryReview, recoverNativeReview,
  acknowledgeNativeReviewReceipt, pendingNativeRecovery} from './wpsNativeSession';
import {buildWpsRecoveryPackage} from "./wpsRecoveryPackage";
import {wpsRecoveryDescriptor} from "./wpsExecutionLedger";
import {continueWpsCellCopy} from "../../excel-addin/src/api";
import {assertWpsTargetWorksheets} from "./wpsTargetWorksheetIdentity";
import { attestCalculatedResult } from "@excel-bro/core/calculatedResultEvidence";
import { ConversationMessage } from "../../excel-addin/src/components/ConversationMessage";
import {
  formatReadablePlanTitle,
  mergeTurnActivityLogs,
  shouldSuppressDuplicatePlanText
} from "@excel-bro/core/executionReceiptView";
import { originRequestText, restoredMessageOrigin, taskMessageOrigin, type TaskMessageOrigin } from "@excel-bro/core/taskMessageOrigin";
import { ComposerPendingBar } from "../../excel-addin/src/components/ComposerPendingBar";
import {ExecutionLookupHistory, ExecutionLookupNotice} from "../../excel-addin/src/components/ExecutionLookupNotice";
import {executionLookupDetail, useExecutionLookupNotices} from "@excel-bro/core/useExecutionLookupNotices";
import { ExecutionFeedbackSummary } from "../../excel-addin/src/components/ExecutionFeedbackSummary";
import {
  groupOperationFeedback,
  type OperationFeedbackRecord
} from "@excel-bro/core/operationFeedback";
import type { ComposerPendingItem } from "@excel-bro/core/composerPending";
import { currentActionShortLabel } from "@excel-bro/core/currentActionCard";
import { saveReviewBefore, loadReviewBefore, deleteReviewBefore } from '../../excel-addin/src/utils/reviewBeforeStore';
import { RecoveryTerminalRecord } from "../../excel-addin/src/components/RecoveryTerminalRecord";
import { ClarificationMessageIntro } from "../../excel-addin/src/components/ClarificationMessageIntro";
import { ConversationUtilityButtons } from "../../excel-addin/src/components/ConversationUtilityButtons";
import { ComposerAppMenu } from "../../excel-addin/src/components/ComposerAppMenu";
import { removeHistoryConversation } from "@excel-bro/core/conversationHistory";
import { HistoryDeleteDialog } from "../../excel-addin/src/components/HistoryDeleteDialog";
import { stampLiteralPlanOrigin, isTrustedLiteralPlan } from "@excel-bro/core/literalPlanOrigin";
import {
  PENDING_DISCOVERY_CHOOSE_DETAIL,
  PENDING_DISCOVERY_TRUNCATED_DETAIL,
  pendingExecutionCandidateLabel,
  type PendingExecutionCandidate
} from "@excel-bro/core/pendingExecutionDiscovery";
import { currentWpsWorkbookIdentity, discoverWpsPendingExecutions } from "./wpsRecoveryDiscovery";
import { assertWpsPlanSourceCurrent } from "./wpsPlanExecutor";
import { RecoveryProbeControl } from "@excel-bro/core/RecoveryProbeControl";
import { bindRecoveryProbe, interruptRecoveryProbe, settleRecoveryProbe } from "@excel-bro/core/recoveryProbe";
import { ResultRefFaultControl } from "@excel-bro/core/ResultRefFaultControl";
import { resultRefFaultVisible } from "@excel-bro/core/resultRefFault";
import { wpsResultRefFaultTarget } from "./wpsResultRefFaultTarget";
import { canResumeWpsExecution, resumeWpsExecution, wpsResumeUnavailableReason } from "./wpsExecutionResume";
import { prepareWpsResume, prepareWpsCompletedReview } from "./wpsPlanExecutor";
import { ensureWpsRecoveryMaterial, persistWpsRecoveryPackage, retireWpsRecoveryPackage } from "./wpsRecoveryPackage";
import { TaskExecutionNotice, taskExecutionNoticeText } from "../../excel-addin/src/components/TaskExecutionNotice";
import { ComposerPrimaryButton } from "../../excel-addin/src/components/ComposerPrimaryButton";
import { acceptsPlanningReplay, planningReceivedSequence, waitForPlanning } from "@excel-bro/core/planningReplay";
import {
  PAUSE_UNAVAILABLE_REASON,
  PauseTimeoutError,
  controllerOwnerOf,
  executionPauseState,
  newExecutionId,
  pauseButtonState,
  planExecutionTeardown,
  recordPauseDiagnostic,
  tagControllerOwner,
  tailOf,
  withPauseTimeout
} from "@excel-bro/core/pauseControl";
import {
  armResultRefFault,
  cancelResultRefFault,
  dismissWpsExecutionDiscovery,
  getResultRefFaultStatus,
  pausePlanningTask,
  recordExecutionDisposition as sendExecutionDisposition,
  sendExecutionReview
} from "../../excel-addin/src/api";
import checkpointCapabilities from "../../../config/capabilities.json";
import { planningRecoveryCandidates, isOfferedPlanningRecovery } from "@excel-bro/core/planningRecoveryRouting";
import { usePrePlanningPause } from "../../excel-addin/src/hooks/usePrePlanningPause";
import { PrePlanningPauseCard } from "../../excel-addin/src/components/PrePlanningPauseCard";
import { PauseDetails } from "../../excel-addin/src/components/PauseDetails";
import { wpsApplicationWriteVersionStatus } from "./wpsWriteVersionGate";
import {
  isWorksheetDeletion,
  reconcileWorksheetDeletionScope,
  worksheetDeletionIssue
} from "@excel-bro/core/worksheetDeletion";
import { reconcileWorksheetRestoreScope } from "@excel-bro/core/worksheetRestore";
import { isEBSystemSheet } from "@excel-bro/core/folderScope";
import { useWorksheetCheckpoint } from "../../excel-addin/src/hooks/useWorksheetCheckpoint";
import {
  WorksheetCheckpointCard,
  WorksheetCheckpointRecoverySection
} from "../../excel-addin/src/components/WorksheetCheckpointCard";
import { isFormatActionType } from "./wpsPlanExecutor";
import { agentModelAvailable, agentModelUnavailableReason } from "../../excel-addin/src/modelSelection";
import { Fragment, type ReactNode, useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";
import { ResultReview, ReviewNotStartedError } from '@excel-bro/core/resultReview';
import { ResultReviewBar, composerAppMenuVisible, resultReviewComposerActive, resultReviewNeedsDecision, resultReviewVisible, reviewStatusBarSuppressedByRecovery } from '../../excel-addin/src/components/ResultReviewBar';
import { ControlledScriptEditor } from '../../excel-addin/src/components/ControlledScriptEditor';
import { markWpsResult, clearWpsResultMarks, clearStoredWpsResultMarks, wpsReviewMarkRecords, type WpsResultMarks, type StoredWpsReviewMark } from './wpsResultReviewMarkers';
import { isLegacyReviewMarkNotice } from '@excel-bro/core/reviewMarkRecords';
import { useReviewMarkRecovery, useLiveReviewMarkFailure } from '@excel-bro/core/useReviewMarkRecovery';
import { ReviewMarkRecoveryNotice, ReviewMarkHistoryAction } from '../../excel-addin/src/components/ReviewMarkRecoveryNotice';
import {
  bindWpsReviewTarget,
  identityOf,
  isWpsReviewCopyWorkbook,
  releaseWpsReviewTarget,
  wpsReadWorkbook
} from './wpsResultReviewTarget';
import { flushSync } from "react-dom";
import { createAgentTaskContext, confirmAgentTaskDecision, type AgentTaskContext } from "@excel-bro/core/agentTaskContext";
// 工作目录范围的发送判据：共享层唯一一份声明（Excel 端读同一份）。
import { workDirectorySendRefusal } from "@excel-bro/core/folderScope";
import {
  newTaskId,
  planSettlesExecution,
  PLAN_NOTE_SECTIONS,
  redactCredentials,
  sanitizeTaskResumeRecord,
  SESSION_RECOVERY_LABEL,
  SESSION_RECOVERY_NOTICE_PREFIX,
  TASK_RESUME_SCHEMA_VERSION,
  TASK_WRITE_STATE_LABEL,
  taskResumeDecision,
  withTaskResumeState,
  type TaskBlocker,
  type TaskPhase,
  type TaskResumability,
  type TaskResumeConfirmation,
  type TaskResumeRecord,
  type TaskWriteState
} from "@excel-bro/core";
import {
  containsCredentialText,
  isLegacyCredentialConversation,
  redactHistoryCredentials,
  remainingLegacyCredentialConversationIds,
  replaceRestoredSecrets
} from "../../excel-addin/src/conversation";
import { brandLogoUrl } from "../../excel-addin/src/brandLogo";
import {
  ApiRequestError,
  apiErrorCategory,
  listModels,
  reportWpsHostWrites,
  understandMessage,
  validatePlan,
  type ModelCatalogStatus,
  type ModelOption
} from "../../excel-addin/src/api";
import type { HostWriteAudit } from "@excel-bro/core/hostWriteAudit";
import { assertEditablePlan, type AnalysisPlan, type ClarificationField, type IntentOption, type ResultContext } from "../../excel-addin/src/contracts";
import { useTheme } from "../../excel-addin/src/hooks/useTheme";
import { useModelManagement } from "../../excel-addin/src/hooks/useModelManagement";
import {
  chooseAvailableModel,
  isRealModelId
} from "../../excel-addin/src/modelSelection";
import ThemePanel from "../../excel-addin/src/components/ThemePanel";
import PetCompanion from "../../excel-addin/src/PetCompanion";
import { RuleManager } from "../../excel-addin/src/RuleManager";
import {
  analyzeToolEligibility,
  createTool,
  deleteTool,
  instantiateTool,
  instantiateQueryTool,
  loadQueryTools,
  loadTools,
  saveTool,
  updateToolPlanTemplate,
  type SavedQueryTool,
  type SavedTool,
  type ToolRiskApproval
} from "../../excel-addin/src/storage";
import { executeQueryTableData } from "../../excel-addin/src/dataTools";
import TaskProgressTimeline from "../../excel-addin/src/components/TaskProgressTimeline";
import { ProcessResultSummary } from "../../excel-addin/src/components/ProcessResultSummary";
import { ComposerActionDock } from "../../excel-addin/src/components/ComposerActionDock";
import { processOutcomePhaseFrom,processMessageExecutionId } from "@excel-bro/core/processOutcome";
import { reviewBlockerMessage, reviewNeedsAttention, reviewRestoreVerdict } from "@excel-bro/core/reviewLifecycle";
import { backupEmptyState } from "@excel-bro/core/backupEmptyState";
import {
  recoveryComposerPrimaryLabel,
  recoveryComposerState,
  type RecoveryComposerFacts
} from "@excel-bro/core/recoveryComposer";
import { messageRowPresentation } from "@excel-bro/core/messageRows";
import { formatMessageCopyText } from "@excel-bro/core/messageCopyText";
import {
  selectCurrentAction,
  type CurrentActionKind
} from "@excel-bro/core/currentActionCard";
import {
  composerPrimaryAction,
  type PrimaryActionInvoke
} from "@excel-bro/core/composerPrimaryAction";
import {
  decideQueuedSupplementDispatch,
  enqueueSupplement,
  pullSupplementIntoDraft,
  type QueuedSupplement
} from "@excel-bro/core";
import { QueuedSupplementBar } from "../../excel-addin/src/components/QueuedSupplementBar";
import { clarificationSubmission } from "@excel-bro/core/clarificationComposer";
import { ClarificationComposer } from "../../excel-addin/src/components/ClarificationComposer";
import { RecoveryComposer, RecoveryPendingEntry } from "../../excel-addin/src/components/RecoveryComposer";
import { SaveToolDialog } from "../../excel-addin/src/components/SaveToolDialog";
import MessageCopyButton from "../../excel-addin/src/components/MessageCopyButton";
import { HistoricalExecutionText, ExecutionResultCard, ExecutionResultDetails } from "../../excel-addin/src/components/ExecutionResultCard";
import { shouldAutoExpandExecutionReceiptDetails } from "@excel-bro/core/executionReceiptView";
import ScrollToLatestButton from "../../excel-addin/src/components/ScrollToLatestButton";
import ConversationNavigation from "../../excel-addin/src/components/ConversationNavigation";
import { ChangeReviewUndoNote } from "../../excel-addin/src/components/ChangeReviewPresentation";
import ChangeReviewSummaryCard from "../../excel-addin/src/components/ChangeReviewSummaryCard";
import { LocalMappingResolution } from "../../excel-addin/src/components/LocalMappingResolution";
import { wpsConfirmationTargetKey } from "./wpsClarificationTargetConfirmation";
import {
  changeReviewSummary,
  type ChangeReviewSummary,
  type RangeChangeReview
} from "@excel-bro/core/changeReview";
import {
  REAUTHORIZATION_NOTICE,
  clarificationAfterReauthorization,
  newPlanningRequestId,
  renderConfirmedPrompt
} from "@excel-bro/core";
import { resumeActivityLog, type ActivityLog, type ActivityOutcome } from "../../excel-addin/src/hooks/useActivityProgress";
import type { ReplySegment } from "@excel-bro/core/replySegments";
import {
  freezeSegmentLog,
  openReplySegment,
  planSegmentContinuation
} from "@excel-bro/core/replySegments";
import { useMessageAutoFollow } from "../../excel-addin/src/hooks/useMessageAutoFollow";
import { useComposerResize } from "../../excel-addin/src/hooks/useComposerResize";
import { NewConversationButton } from "../../excel-addin/src/components/NewConversationButton";
import { useAuthorizedTarget } from "../../excel-addin/src/hooks/useAuthorizedTarget";
import { useExecutionApproval } from "../../excel-addin/src/hooks/useExecutionApproval";
import { AuthorizedTargetConfirmation } from "../../excel-addin/src/components/AuthorizedTargetConfirmation";
import { TargetScopeNotice } from "../../excel-addin/src/components/TargetScopeNotice";
import { targetScopePendingItem } from "@excel-bro/core/targetScopeNotice";
import { inspectWpsAuthorizedTarget, isWpsReviewCopyTarget, wpsAnalysisTargetEvidence } from "./wpsAuthorizedTarget";
import { recordWpsTargetDiagnostic } from "./wpsTargetDiagnostics";
import { checkAuthorizedTarget, TargetConfirmationRequiredError, type AuthorizedTarget } from "@excel-bro/core/authorizedTarget";
import { buildPlanningContinuationEvidence, PLANNING_EVIDENCE_FAILURE_MESSAGES } from "@excel-bro/core/planningContinuationEvidence";
import { copyTextToClipboard } from "../../excel-addin/src/utils";
import WpsModelSettingsPanel from "./WpsModelSettingsPanel";
import { ModelPickerLabel } from "../../excel-addin/src/components/ModelPickerLabel";
import {
  PET_VISIBILITY_STORAGE_KEY,
  normalizePetVisibility
} from "../../excel-addin/src/conversation";
import { getWpsApplication, maxFocusWindowSize, type WpsApplication, type WpsShowDialog } from "./wpsHost";
import { useWpsReviewPaneRatio } from './useWpsReviewPaneRatio';
import { widenWpsPane } from './wpsPaneWidth';
import {
  createFocusSessionId,
  type FocusSnapshot,
  type FocusWorkbookRef
} from "@excel-bro/core/focusProtocol";
import {
  startWpsFocusParentSession,
  type WpsFocusParentSession
} from "./wpsFocusChannel";
import { actionLabel, workflowToolPresentation } from "../../excel-addin/src/format";
import { renderToolDsl } from "../../excel-addin/src/toolDsl";
// 审阅副本生命周期：与 Excel 端同一套状态/文案，只把宿主适配留在本端。
import { reviewCopyCleanupState, type ReviewCopyBusinessOutcome, type ReviewCopyCleanupState } from "@excel-bro/core/reviewCopyLifecycle";
import {
  authorizeWpsSheets,
  listWpsWorksheets,
  readAuthorizedWpsSheetSchemas,
  readAuthorizedWpsSheets
} from "./wpsWorkbookReader";
import { probeWpsWriteCapabilities } from "./wpsWriteCapabilities";
import { columnMappingClarificationMessage } from "../../excel-addin/src/columnMappingClarification";
import {
  wpsHeaderFingerprint,
  wpsScopeChanged,
  wpsSheetIdentity
} from "./wpsClarificationScope";
import {
  wpsClarificationScopeNotice,
  wpsClarificationVerdict,
  type WpsClarificationVerdict
} from "./wpsClarificationVerdict";
import {
  captureWpsObjectIdentity,
  verifyWpsObjectIdentity,
  type WpsIdentityCheck,
  type WpsObjectIdentity
} from "./wpsObjectIdentity";
import {
  executeWpsPlan,
  inspectWpsUndoRecord,
  inspectWpsConfirmedResult,
  latestWpsUndo,
  prepareWpsPlan,
  undoWpsExecution,
  WpsUndoResidualError,
  wpsResumeContextOutcome,
  wpsUndoRecordFor,
  type WpsPreparedPlan,
  type WpsUndoRecord
} from "./wpsPlanExecutor";
import { buildPlanChangePreview, planActionLabel } from "./wpsPlanChangePreview";
import {
  classifyWpsWriteEvidence,
  normalizeWpsExecutionOutcome,
  taskResumePatchForEvidence,
  WPS_EXECUTION_OUTCOME_DETAIL_SUFFIX,
  WPS_EXECUTION_OUTCOME_LABEL,
  WPS_NOT_EXECUTED_PATCH,
  WPS_RECOVERY_CARD_LABEL,
  wpsExecutionCardTone,
  wpsRecoveryCardState,
  type WpsExecutionOutcome,
  type WpsWriteEvidence
} from "./wpsExecutionRecovery";
import {
  discardWpsNativeComparison,
  suspendWpsComparison,
  switchWpsBeforeComparison,
  activateWpsBeforeComparison,
  saveWpsComparisonCopies,
  loadWpsComparisonCopies,
  stageWpsBeforeComparison,
  captureWpsBeforeResult,
  type WpsBeforeResult,
  type WpsNativeComparison
} from "./wpsNativeComparison";
import { describeWpsFormatAction } from "./wpsFormatCapability";
import {
  advanceWpsActivity,
  executionActivityUpdate,
  finishWpsActivity,
  readonlyActivityUpdate,
  startWpsActivity,
  updateWpsActivityMessage,
  type WpsActivityUpdate
} from "./wpsActivityLog";
import {
  resumeWpsLocalMapping,
  runWpsReadonlyTurn,
  wpsProgressFromTaskEvent,
  type WpsReadonlyTurnProgress,
  type WpsTurnClarification,
  type WpsTurnResult
} from "./wpsReadonlyAgent";
import {
  claimWpsExecutionResume,
  clearPendingWpsExecution,
  completeWpsAction,
  finishWpsExecution,
  getWpsExecutionStatus,
  loadPendingWpsExecution,
  reconcileWpsActionReceipt,
  registerWpsWriteIntent,
  savePendingWpsExecution,
  startWpsAction,
  suspendWpsExecution,
  wpsWorkbookIdentity,
  type PendingWpsExecution
} from "./wpsExecutionLedger";
import {
  wpsIdentityVerdict,
  wpsReconcileVerdict,
  wpsReconcileActions,
  WPS_RECOVERY_ACTION_LABEL,
  WPS_RECOVERY_DETAIL,
  type WpsIdentityVerdict,
  type WpsReconcileAction,
  type WpsReconcileVerdict
} from "./wpsExecutionReconcile";
// 标题、badge 与固定说明住在共享层：Excel 端读同一份，措辞不会各写一套。
import {
  EXECUTION_RECOVERY_TITLE,
  executionRecoveryBadge,
  executionRecoveryNote,
  recoveryBlockSummary,
  recoveryCanRecheck,
  executionRecoveryProgress,
  executionRecoveryTerminalReason,
  executionRecoveryTerminalSummary
} from "@excel-bro/core/executionRecoveryView";
import {
  recordExecutionDisposition,
  type ExecutionDisposition
} from "@excel-bro/core/executionDisposition";
import type { WpsExecutionState } from "../../excel-addin/src/contracts";
import { inspectWpsRecoveryState, inspectWpsRecoveryStateDetail } from "./wpsRecoveryInspection";
import {
  recordWpsRecoveryDiagnostic,
  safeDiagnosticErrorName,
  wpsRecoveryDiagnosticReport,
  type WpsRecoveryDiagnosticStage
} from "./wpsRecoveryDiagnostics";
import { useImageAttachments } from "../../excel-addin/src/hooks/useImageAttachments";
import type { PendingImage } from "../../excel-addin/src/imageAttachments";
import {
  inspectWpsPlanningTask,
  planningPauseFromStatus,
  reinspectWpsPlanningPause,
  resumeWpsPlanning,
  wpsPlanningResumeView,
  type WpsPlanningResumeView
} from "./wpsReadonlyAgent";
import type { WpsPlanningTaskEvents, WpsPlanningTaskStatus } from "./wpsPlanningStream";
import { getWpsPlanningTaskEvents } from "./wpsPlanningStream";
import type { PlanningPauseResult } from "../../excel-addin/src/contracts";
import {
  attestResultSourceDependency,
  attestSourceDependency,
  planningPausedEntriesFromHistory,
  sourceAnchorFromBinding,
  stampPlanSourceAnchor,
  trustedToolReads
} from "@excel-bro/core";
import { sourceAuthorizationStatus, querySourceNames } from '@excel-bro/core/sourceAuthorization';
import { useSourceAuthorizationTask, type SourceScopePickerRequest, type SourceQueryIntent } from '../../excel-addin/src/hooks/useSourceAuthorizationTask';
import { SourceAuthorizationComposer } from '../../excel-addin/src/components/SourceAuthorizationComposer';
import { LocalResultCard as LocalResultCardView } from "../../excel-addin/src/components/LocalResultCard";
import { useSdkToolBridge } from "../../excel-addin/src/hooks/useSdkToolBridge";
import type { BridgeResultLookup } from "../../excel-addin/src/sdkBridgeHost";
import type { LocalResultCard } from "../../excel-addin/src/contracts";
import {
  createWpsBridgeLiveContext,
  createWpsSdkBridgeHostPorts,
  loadWpsBridgeResult,
  type WpsSdkBridgeLiveContext
} from "./wpsSdkBridgeHost";
import { wpsWorkbookBridgeIdentity } from "./wpsWorkbookReader";

type ChatMessage = {
  taskOriginLabel?: TaskMessageOrigin | null;
  sourceAuthorizationTaskId?: string;
  id: string;
  role: "user" | "assistant" | "system";
  text: string;
  /**
   * 非空 = 一条短操作反馈，按 `executionId` 挂回对应执行记录，不再单独占一行。
   * 归属与去重判据只在 `packages/core/operationFeedback.ts`，本端不另写一份。
   */
  feedback?: OperationFeedbackRecord | null;
  attachmentNames?: string[];
  hasImageAttachments?: boolean;
  resultContext?: ResultContext | null;
  /**
   * SDK 本地查询结果卡：**只有引用与结构，没有任何值**。
   * 真实值由本机回环端点按 `resultRef` 取回后渲染，不进模型/历史/持久账本。
   */
  localResult?: LocalResultCard;
  /**
   * 产生该结果那一轮的桥绑定。会话关闭后服务端按**授权归属**校验，
   * 所以要回带这一轮的绑定，不能用"当前"绑定顶替。
   */
  localResultBinding?: BridgeResultLookup;
  activityLog?: ActivityLog;
  retryPrompt?: string;
  /**
   * 这条助手回复属于哪一段展示（与执行身份分开）。
   *
   * 一个任务可以有多段回复（暂停 → 继续 → 再暂停 → 再继续），同一时刻只有一段
   * 是 `live`。段身份不替代 `operationId` / `requestId`：步骤身份、事件序号、
   * 结果引用与写入回执仍然只认执行身份。
   */
  replySegment?: ReplySegment;
  planPreview?: {
    title: string;
    status: "pending" | "executed" | "cancelled";
    stoppedBeforeFirstWrite?: true;
    // Display history only. This never restores a plan or grants native access.
    nativeReceipt?: { executionId: string; decision?: "confirmed" | "discarded" };
    /**
     * 这份预览是"编辑计划后重新预览"的结果。跟着消息走，所以新计划、取消、
     * 执行后都会自动回到未修订态，不需要额外的组件状态。
     */
    revised?: boolean;
  };
  /**
   * 这次**写入执行**的结果卡。它同时是恢复点的宿主：撤销按钮就渲染在这张卡里，
   * 靠 `executionId` 与执行绑定 —— 不按消息位置、不按计划标题、不按"最近一次回复"。
   *
   * 只要执行真的留下了恢复点就会画卡，不止"回读完全通过"那一种：
   * `outcome` 如实区分完全回读通过 / 计算值未获证实 / 部分写入。
   */
  verification?: {
    executionId: string;
    actionCount: number;
    cellCount: number;
    /**
     * 卡片生命周期：`recorded` = 这次写入执行留下了卡；`undone` = 已撤销（终端态）。
     *
     * 它**不**表达"写得好不好" —— 那由 `outcome` 说，别拿它冒充"验证通过"。
     * 旧历史里这个字段曾写 `"verified"`，读取时应视为 `recorded`
     * （当时只有完全回读通过才会画卡）。
     */
    status: "recorded" | "undone";
    /** True when restoration came from review discard ("放弃变更") rather than post-confirm undo. */
    abandoned?: boolean;
    /** 本次执行对应的人话具体动作标题（脱敏后随结果卡保留，避免多轮对话串用新计划标题）。 */
    actionTitle?: string;

    /**
     * 这次执行到底发生了什么。旧历史没有这个字段，读取时按"完全回读通过"
     * 归一化（那时只有这种才会画卡）。
     */
    outcome?: WpsExecutionOutcome;
    targets: { type: string; sheetName: string; range: string }[];
  };
  /**
   * 写入失败时附上的双栏明细索引。只存 id —— 矩阵留在 `changeReviewsRef` 里，
   * 不随这条消息持久化（方案 §7）。
   */
  changeReviewExecutionId?: string;
  /**
   * 失败/冲突的**可展开诊断详情**（撤销未完成、恢复冲突等）。
   *
   * `text` 只说真实状态的结论，具体是哪个区域、哪一道校验、执行身份是谁放在这里，
   * 默认折叠、用户点开才看。这样首屏不被诊断文字淹没，但也不存在"静默隐藏"——
   * 结论与详情都在同一条消息里。
   *
   * 只放**定位与状态**，不放单元格内容；写入前过凭据脱敏。
   */
  errorDetail?: string;
  /**
   * 这张卡所属任务的**可持久化恢复记录**（见 `@excel-bro/core` 的 `taskResume`）。
   *
   * 它只携带"定位 + 阶段 + 原需求 + 用户已确认的信息"，没有任何单元格内容、
   * 宿主对象引用或完整路径 —— 白名单消毒是结构性的，不靠调用方自觉。
   * 有了它，任务窗格重载后这张卡才**仍然是一件可继续的任务**，
   * 而不是一句"已失效，请重新发送需求"。
   */
  taskResume?: TaskResumeRecord;
  /**
   * 规划暂停卡（CAP-02）。
   *
   * 只带**定位与归因**：`turnId`（服务端账本主键）、暂停类型、原因，以及由
   * 服务端结构化状态推导出的按钮动作。不存暂停载荷全文（`PlanningPauseResult`
   * 里含 `availableModelConnections` 等连接元数据，没必要进历史）。
   *
   * 关键纪律：卡片上"能不能继续"**不来自这里**，而是每次点击时
   * **重新查询服务端真实状态**再判断 —— 落盘的这份只是当时那一刻快照。
   */
  planningPause?: {
    turnId: string;
    pauseType: "budget" | "budget_exhausted" | "model_error" | "interrupted";
    reason: string;
    canContinue: boolean;
    action: "continue_checkpoint" | "regenerate" | "none";
    actionLabel: string;
    detail: string;
    awaitingStatus?: boolean;
    clientLastSequence?: number;
    resolved?: boolean;
    terminalReason?: string;
    terminalCode?: "SOURCE_CHANGED";
  };
  clarification?: {
    summary: string;
    question: string;
    reason: string;
    scopeLabel: string;
    authorizedSheetNames?: string[];
    questionId?: string;
    options: { label: string; description: string }[];
    fields?: ClarificationField[];
    /**
     * `"unconfirmed"` 与 `"invalidated"` **刻意分开**：
     * 前者是"证明不了还是原授权对象"（不许谎称数据已变，原需求与回答要保留），
     * 后者是"有证据表明授权对象或表头已变"。
     *
     * `"continued"` 是**重新授权后的终态**：用户重新确认了数据范围、任务
     * 已作为新一轮继续 —— 它**不等于**回答了那道题，所以与 `"resolved"`
     * 分开（后者代表用户真的给了答案）。
     */
    status:
      | "pending"
      | "resolved"
      | "invalidated"
      | "unconfirmed"
      | "continued"
      | "cancelled";
    answer?: string;
    /**
     * 建卡时的**授权身份指纹**（工作表索引 + 名称 + 顺序 + 工作簿名）。
     *
     * 只存索引是不够的：重排、删除或替换之后同一个索引会指向**另一张表**，
     * 用户对着旧表回答的问题就会被拿去算新表。宿主没有跨会话稳定的工作表 ID，
     * 所以这里保守地把名称与顺序也算进身份 —— 任何一项变化都让卡片失效。
     */
    sheetIdentityFingerprint?: string;
    /**
     * 建卡时结构扫描读到的**表头**指纹。
     *
     * 表头改名同样会改变"这一列是什么"的语义，所以它也参与失效判定。
     * 只含表头行：数据行不进指纹，否则用户改数据就会把卡片打掉。
     */
    headerFingerprint?: string;
  };
  createdAt: string;
};

type WpsConversation = {
  id: string;
  title: string;
  messages: ChatMessage[];
  createdAt: string;
  updatedAt: string;
};

type WpsChatHistory = {
  activeConversationId: string;
  conversations: WpsConversation[];
  /**
   * 旧记录里曾带真凭据、已被读取路径脱敏的会话 id。独立且可持久化，
   * 用于在脱敏之后继续拦截这些会话的续聊（判据不能是"还能不能匹配密钥"）。
   */
  legacyCredentialConversationIds?: string[];
};

type PendingClarification = {
  messageOnly?: boolean;
  messageId: string;
  originalPrompt: string;
  round: number;
  options: IntentOption[];
  /**
   * 这道题的**稳定身份**（不是消息 id —— 重新生成预览会换消息）。
   *
   * 用户改主意时，新的确认靠它**替换**旧的；没有它只能追加，而追加会把
   * 改过的旧答案留在提示词里，形成两条互相冲突的"补充确认"。
   * 模型路径的澄清没有稳定语义身份，留空（保守追加）。
   */
  questionId?: string;
  /** 建卡时的授权身份指纹（见 `ChatMessage.clarification`），作答前复核。 */
  sheetIdentityFingerprint?: string;
  /** 建卡时结构扫描读到的表头指纹，作答前复核。 */
  headerFingerprint?: string;
  /** 只活在当前面板内存；源值和用户补充映射不得进入 ChatMessage/localStorage。 */
  localMapping?: NonNullable<WpsTurnClarification["localMapping"]>;
  /** 仅用于新一轮本地缺口时重置表单，不把来源值放进 React key。 */
  localMappingRevision?: number;
  selectedSheetIndexes?: readonly number[];
};

type WpsAgentPanelProps = {
  selectedSheetIndexes: readonly number[];
  resolveSelectedSheetIndexes?: () => readonly number[];
  scopeMode?: "auto" | "manual";
  /**
   * 这次对话的数据来源。
   *
   * `"folder"`（工作目录）时，数据由**本机服务端**读取，跟当前打开的 WPS 工作簿
   * 毫无关系。下游因此**不得**把 `selectedSheetIndexes` 当成这次的范围 ——
   * 那等于用一个用户没授权的工作簿顶替他要的目录。
   */
  scopeSource?: "workbook" | "folder";
  /** 工作目录范围摘要；`null` = 这次不是工作目录范围（或还没确认）。 */
  folderScope?: { folderName: string; sheetCount: number } | null;
  onAuthorizeTarget?: (indexes: number[]) => void;
  onFollowActiveSheet?: (indexes: number[]) => void;
  onScopeConfirmationReady?: (handler: ((target: AuthorizedTarget, options?: { isCurrent?: () => boolean; allowEmpty?: boolean }) => Promise<boolean>) | null) => void;
  scopeSelectionPending?: boolean;
  onOpenScope?: () => void;
  onSelectSourceScope?: (request: SourceScopePickerRequest | null) => void;
  /**
   * 本次打开窗格时，勾选是**从本地固定范围恢复**的（不是这一会话里现选的）。
   *
   * 只影响「需要确认」那一支的文案：重载后确需确认时要说清"窗格已重新加载、
   * 勾选没有变动"，不能让用户以为是自己改了勾选。
   */
  scopeRestored?: boolean;
  scopePickerOpen?: boolean;
  scopeDock: ReactNode;
  /**
   * 数据范围**面板本体**的独立呈现层。
   *
   * 为什么和 `scopeDock`（输入框上方那一行触发器）分开：面板原来是
   * `.composer` 的后代 + `position:absolute; bottom: calc(100% + 7px)`，于是它被
   * 输入框那一层牵着走 —— 审阅条一出现、窗口一矮，面板就被挤扁/截掉，还和输入区叠。
   * 放到外壳的直接子层里，它才不再受输入框的定位、`backdrop-filter` 与裁剪影响。
   */
  scopeOverlay?: ReactNode;
};

const WPS_CHAT_STORAGE_KEY = "excel-bro.wps.chat.v1";

/**
 * 接回"仍在运行的原任务"时的轮询节奏。
 *
 * 上限而不是死等：服务端跑一次规划有硬时限，超过这个窗口还没结束就不是"等一等
 * 就能好"的事，如实告诉用户仍在运行、让他稍后核对，比无限转圈更诚实。
 */
const RUNNING_TAIL_INTERVAL_MS = 1200;
const RUNNING_TAIL_MAX_MS = 90_000;

/**
 * 暂停请求的确认上限。
 *
 * 本端 abort 是同步的，但"服务端收到没有"只能靠 HTTP 回执。没有上限时，一次
 * 卡住的请求会让"正在请求暂停"永远挂着 —— 用户以为按住了，其实什么都没发生。
 * 超时不是失败结论：如实说"未确认"。
 */
const PAUSE_REQUEST_TIMEOUT_MS = 8_000;

const LEGACY_MODEL_CATALOG_NOTICE =
  "暂时无法读取模型配置，请点击上方模型菜单里的「重试」。已输入的内容仍保留在输入框中。";
/** AI 窗格占**整个可用工作区**的目标百分比。与 Excel 共用同一份 `reviewAiWidthFraction`。 */

/**
 * 规划暂停的成因文案（CAP-02）。
 *
 * 只按服务端给的 `pauseType` 取值 —— 这是结构化判据，不是从助手文本里读出来的。
 * 各成因的**处置方式不同**，所以文案必须分开：
 *  - `budget`：本轮计算量达到上限，可继续或换模型；
 *  - `budget_exhausted`：累计活跃执行时间已达总时限，**不再承诺"必然可以继续"**；
 *  - `model_error`：模型连接故障，通常需要换一个可用连接；
 *  - `interrupted`：被打断（如刷新/断线），现场仍在。
 */
const WPS_PLANNING_PAUSE_LABEL: Record<
  "budget" | "budget_exhausted" | "model_error" | "interrupted",
  string
> = {
  budget: "本轮处理时间已达上限，进度已保存",
  budget_exhausted: "本轮有效运行总时长已用完，现场已保存",
  model_error: "模型连接中断，进度已保存",
  interrupted: "规划被中断，进度已保存"
};

/**
 * 候选行里的执行身份短号。
 *
 * 只截断显示，**不**参与任何归属判断：真正绑定永远是完整 `operationId`。截断是为了让
 * 用户能区分"两条不同的未完成执行"，不是让人按短号去核对。
 */
function shortWpsOperationId(operationId: string): string {
  const marker = operationId.lastIndexOf("-");
  const tail = marker >= 0 ? operationId.slice(marker + 1) : operationId;
  return tail.length >= 8 ? `…${tail.slice(-8)}` : operationId;
}

/** 候选行的账本时间（本地时区、固定格式，便于两条并排比较先后）。 */
function pendingCandidateTimeLabel(epochMs: number): string {
  const moment = new Date(epochMs);
  if (Number.isNaN(moment.getTime())) return "时间不可读";
  const pad = (value: number) => String(value).padStart(2, "0");
  return `${moment.getFullYear()}-${pad(moment.getMonth() + 1)}-${pad(moment.getDate())} ` +
    `${pad(moment.getHours())}:${pad(moment.getMinutes())}`;
}

function messageId(): string {
  return `wps-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

/**
 * 当前**授权身份指纹**：对已勾选的工作表，逐个取出宿主上的真实名称。
 *
 * 为什么不能只用索引：索引只是"第几张表"。重排、插入、删除或替换之后，
 * 同一个索引会指向另一张表 —— 用户对着"订单"回答的澄清会被拿去算"客户"，
 * 授权边界被绕过而界面上看不出来。宿主没有跨会话稳定的工作表 ID，
 * 所以保守地把名称与顺序一起算进身份：**任何一项变化都让待答澄清失效**。
 *
 * 代价是"表改名"会让上一张卡失效 —— 这是必须付的代价，
 * 不得为了"改名不断对话"牺牲授权边界。
 */
function currentWpsSheetIdentity(): string | null {
  try {
    const metadata = listWpsWorksheets(getWpsApplication());
    return wpsSheetIdentity({
      workbookName: metadata.name,
      sheets: metadata.sheets.map((sheet) => ({ index: sheet.index, name: sheet.name }))
    });
  } catch {
    // 读不到宿主身份时返回 null：调用方据此**不判为变化**（避免误伤），
    // 但这不代表授权被放宽 —— 真正的读取仍由 `authorizeWpsSheets` 卡住。
    return null;
  }
}

/**
 * 当前**表头指纹**：读宿主上每张已授权表的**第 1 行真实单元格值**。
 *
 * 与 `currentWpsSheetIdentity` 的区别是判据对象不同 —— 那个看"是不是同一张表"，
 * 这个看"这份结构的列名有没有被改写"。两者必须读**不同的数据源**，否则后者
 * 只是前者的副本：禁用前者时后者会顶上来把用例撑绿，让人误以为身份判据没必要。
 *
 * 只读第 1 行、且只经由 `readAuthorizedWpsSheetSchemas`（它已把取值面收窄到表头），
 * 所以这里**不会**把数据行读进内存。读不到宿主时返回 `null`，不参与比对（不误伤）。
 */
async function currentWpsHeaderFingerprint(sheetIndexes: readonly number[]): Promise<string | null> {
  try {
    const application = getWpsApplication();
    const authorization = authorizeWpsSheets(application, sheetIndexes);
    const schema = await readAuthorizedWpsSheetSchemas(application, authorization);
    return wpsHeaderFingerprint(
      schema.map((sheet) =>
        (sheet.values[0] ?? []).map((cell) => (cell == null ? "" : String(cell)))
      )
    );
  } catch {
    return null;
  }
}

function turnErrorMessage(error: unknown): string {
  if (apiErrorCategory(error) === "local_service") {
    return "无法连接 Excel Bro 后端。请确认本地服务已启动，然后重试；本次未修改工作表。";
  }
  // 非连接类错误的 message 会被写进对话历史并随之持久化。服务端错误文本源于
  // Python 侧 `str(error)`，而请求里带着 apiKey —— 原样透出就等于把凭据存进
  // 宿主 localStorage。先过共享脱敏，再截断，避免长文把历史撑爆。
  const raw = error instanceof Error ? error.message : "任务处理失败；本次未修改工作表。";
  const redacted = redactCredentials(raw).trim();
  if (!redacted) return "任务处理失败；本次未修改工作表。";
  return redacted.length > 500 ? `${redacted.slice(0, 500)}…` : redacted;
}

/**
 * 把「业务结果 × 关闭结果」映射成共享文案（与 Excel 端逐字同源）。
 *
 * 分开陈述的理由：写回成功与副本关没关是**两件事**。
 * "副本未能自动关闭"绝不能读成"执行失败"，"原表已写回"也绝不能冒充"副本已清理"。
 */
export function wpsCopyCleanupState(business: ReviewCopyBusinessOutcome, copy: Parameters<typeof reviewCopyCleanupState>[0]["copy"]): ReviewCopyCleanupState {
  return reviewCopyCleanupState({ business, copy, tempFilePath: null });
}
/** 副本是否已确认收尾（可以安全释放审阅会话）。其余结果都保留现场让用户决定。 */
export function wpsCopyRetired(state: ReviewCopyCleanupState): boolean {
  return state.copy.outcome === "closed" || state.copy.outcome === "already_closed";
}

type WpsWriteTarget = { plan: WpsPreparedPlan; workbookIdentity: string };

export function wpsDirectWriteBackStillCurrent(
  issued: WpsWriteTarget | null,
  current: WpsWriteTarget | null
): boolean {
  return issued !== null && current !== null
    && issued.plan === current.plan
    && issued.workbookIdentity === current.workbookIdentity;
}

function conversationTitle(messages: readonly ChatMessage[]): string {
  const firstQuestion = messages.find((message) => message.role === "user")?.text.trim();
  if (!firstQuestion) return "新对话";
  const compact = firstQuestion.replace(/\s+/g, " ");
  return compact.length > 34 ? `${compact.slice(0, 34)}…` : compact;
}

function createWpsConversation(messages: ChatMessage[] = []): WpsConversation {
  const now = new Date().toISOString();
  return {
    id: messageId(),
    title: conversationTitle(messages),
    messages,
    createdAt: now,
    updatedAt: now
  };
}

function restoreActivityLog(log: ActivityLog | undefined): ActivityLog | undefined {
  if (!log || !Array.isArray(log.steps)) return undefined;
  if (log.outcome) return log;
  return {
    ...log,
    outcome: "interrupted",
    connectionState: "interrupted",
    connectionMessage: "任务窗格曾被关闭或刷新；此过程未取得终态，请核对工作表和恢复点。",
    steps: log.steps.map((step) => step.status === "started" || step.status === "progress"
      ? { ...step, status: "warning" as const }
      : step)
  };
}

/**
 * 已提交范围指纹。与面板里的 `authorizationKey` 同一算法 —— 只对**已提交**
 * 的范围取值，勾选草稿的变化不进这里。
 */
function authorizationKeyOf(indexes: readonly number[]): string {
  return [...indexes].sort((left, right) => left - right).join(",");
}

/**
 * 从恢复记录重建这次继续要发的请求文本。
 *
 * 原始需求在前，用户已确认的信息逐条附在后面 —— 顺序固定、内容原样，
 * 因此"重新规划"不会把用户确认过的参数丢掉，也不会把它们当成新的语义。
 */
function resumePrompt(record: TaskResumeRecord): string {
  // 同一道题只出现**最后一次**的答案（合并由共享 agentTaskContext 完成）。
  // 早期实现直接把历史确认全部追加，于是改过答案的用户会送进去两条
  // 互相冲突的"补充确认"，模型只能替他挑一个。
  return renderConfirmedPrompt(record.originalPrompt, record.confirmations);
}

/**
 * 构造一条恢复记录。走一遍共享白名单消毒：只有合法字段留得下来，
 * 顺带保证本端不会写出连自己都读不回来的记录（消毒失败即不写）。
 */
function buildTaskResumeRecord(input: {
  taskId: string;
  phase: TaskPhase;
  blocker: TaskBlocker;
  resumability: TaskResumability;
  writeState: TaskWriteState;
  originalPrompt: string;
  confirmations: TaskResumeConfirmation[];
  authorizationRevision: number;
  /**
   * 真实执行/规划身份。**重试与重连必须复用**，不得新建 ——
   * 这是"同一件事"的唯一凭据，也是服务端幂等与并发领取的键。
   */
  turnId?: string;
  operationId?: string;
  requestId?: string;
}): TaskResumeRecord | undefined {
  const now = new Date().toISOString();
  return (
    sanitizeTaskResumeRecord({
      schemaVersion: TASK_RESUME_SCHEMA_VERSION,
      createdAt: now,
      updatedAt: now,
      ...input
    }) ?? undefined
  );
}

/**
 * 预览已生成、**等待用户确认**时的恢复记录。
 *
 * 写前状态仍是 `not_written`（一个单元格都还没碰），可续跑性退回 `replan`：
 * 预览本身带着完整的目标矩阵，**不落盘**，所以重开后只能"重新读取、重新生成预览"，
 * 不能说成"从上次进度精确续跑"。
 */
function previewTaskResume(
  taskId: string,
  originalPrompt: string,
  authorizationRevision: number,
  turnId?: string | null,
  /**
   * 从历史任务继续时把**原记录里已确认的信息**带过来。丢掉它，用户就要重答
   * 同一个问题 —— 而那正是"不必重复描述需求和回答问题"要避免的。
   */
  confirmations: TaskResumeConfirmation[] = []
): TaskResumeRecord | undefined {
  return buildTaskResumeRecord({
    taskId,
    phase: "preview_ready",
    blocker: "none",
    resumability: "replan",
    writeState: "not_written",
    originalPrompt,
    confirmations,
    authorizationRevision,
    // 服务端这次规划的身份：断线后先用它查真实状态，有检查点才续跑。
    turnId: turnId ?? undefined
  });
}

/**
 * 写入失败提示的后半句：只说**有证据**支持的那部分。
 *
 * `not_started` 不加任何后缀（原表确实没动，不需要恐吓用户）；
 * `needs_review` 说"可能已部分写入"；`unknown` 直说"无法确认"并明确
 * **不要直接重跑** —— 不拿"未写入"糊过去。
 */
function evidenceSuffix(evidence: WpsWriteEvidence): string {
  switch (evidence.kind) {
    case "needs_review":
      return " 本次可能已部分写入，恢复资料已保留；请检查执行过程与撤销入口。";
    case "unknown":
      return " 这次写入的结果无法确认（没有可用的执行记录，或读取执行记录失败）；请先核对原表，不要直接重跑。";
    default:
      return "";
  }
}

/**
 * 面板重开后把持久化的恢复记录收敛成"需要用户重新确认范围"的形态。
 *
 * 收敛的是**可续跑性**，不是事实：重开本身没有给出任何"数据变了"的证据
 * （与 `wpsClarificationVerdict` 的 `unknown` 同一条纪律）。所以这里不说
 * "范围已变化"，只承认"没法再证明它没变"，把决定权交回用户。
 */
function reloadTaskResume(record: TaskResumeRecord): TaskResumeRecord {
  if (record.resumability === "unavailable") return record;
  /*
   * 写入状态**未知或待核对**时，重开只允许走核对 —— 不能因为"重开了一次"
   * 就退化成"重新生成预览并直接写"。后者会在原表可能已被改过的情况下再写一遍。
   */
  if (record.writeState === "unknown" || record.writeState === "needs_review") {
    return withTaskResumeState(record, {
      blocker: "execution_unknown",
      resumability: "reconcile"
    });
  }
  if (record.blocker === "user_input") {
    // 用户**还没回答**：先让他把数据范围重新确认一遍，再继续那道问题。
    return withTaskResumeState(record, {
      blocker: "authorization",
      resumability: "reauthorize"
    });
  }
  /*
   * 其它中断（断网 / 服务重启 / 任务窗格重载）保持"重新生成预览"的可续跑性。
   * 继续这个动作**本身**就是一次重新授权（重新读真实宿主元数据、推进授权版本），
   * 所以不必再额外要用户点一次"确认范围" —— 那只会让他多按一下同样的意图。
   */
  return withTaskResumeState(record, { blocker: "network" });
}

/** resolved / cancelled 是终态，优先于恢复卡渲染（否则已完成的任务会被再次兜售）。 */
function resolvedOrCancelledOutcome(message: ChatMessage): string | null {
  const status = message.clarification?.status;
  if (status === "resolved") {
    return `已按「${message.clarification?.answer ?? "补充说明"}」继续`;
  }
  /*
   * `"continued"`：重新确认了数据范围、任务作为新一轮继续 ——
   * **不是**回答了那道题。话必须这么说，否则等于用一次授权动作
   * 冒充一条答案，写入资格看起来也跟着"齐了"。
   */
  if (status === "continued") {
    return "已重新确认数据范围并按原需求作为新一轮继续（这不是对那道题的回答）";
  }
  if (status === "cancelled") return "已取消本次澄清，未修改工作表";
  return null;
}

/**
 * 这张卡是否还是一件事**可继续**的任务。
 *
 * 判据落在"有没有合法的恢复记录 + 该记录判定的动作是否可继续"上，
 * 而不是"消息是不是最新一条"。用户显式取消后记录被置为 `unavailable`，
 * 这里自然返回 `null` —— 取消是终态，不会被自动恢复。
 */
function resumableRecord(message: ChatMessage): TaskResumeRecord | null {
  if (!message.taskResume) return null;
  const record = sanitizeTaskResumeRecord(message.taskResume);
  if (!record) return null;
  return taskResumeDecision(record).canContinue ? record : null;
}

function invalidatePendingClarifications(messages: ChatMessage[]): ChatMessage[] {
  return messages.map((message) => message.clarification?.status === "pending"
    ? { ...message, clarification: { ...message.clarification, status: "invalidated" as const } }
    : message);
}

/**
 * 落盘前的收窄 + 脱敏，**唯一一份实现**。
 *
 * 现在有两条落盘路径：常规的 `useEffect`，以及"写入前必须已经在存储里"的
 * **同步**登记。两条必须用同一份收窄与脱敏规则 —— 各写一份迟早会漂移成
 * "同步那条忘了脱敏"，而那是隐私问题，不是风格问题。
 */
function serializeHistoryForStorage(history: WpsChatHistory): string {
  const compact: WpsChatHistory = {
    activeConversationId: history.activeConversationId,
    legacyCredentialConversationIds: remainingLegacyCredentialConversationIds(
      history as never
    ) as string[],
    conversations: [...history.conversations]
      .sort((left, right) => right.updatedAt.localeCompare(left.updatedAt))
      .slice(0, checkpointCapabilities.conversation.wps.maxStoredConversations)
      .map((conversation) => ({
        ...conversation,
        messages: conversation.messages.slice(-checkpointCapabilities.conversation.wps.persistedMessagesPerConversation)
      }))
  };
  return JSON.stringify(redactHistoryCredentials(compact as never));
}

function loadWpsChatHistory(): WpsChatHistory {
  try {
    const stored = JSON.parse(localStorage.getItem(WPS_CHAT_STORAGE_KEY) ?? "null") as
      | Partial<WpsChatHistory>
      | null;
    const conversations = Array.isArray(stored?.conversations)
      ? stored.conversations.filter((conversation): conversation is WpsConversation =>
          Boolean(
            conversation &&
              typeof conversation.id === "string" &&
              Array.isArray(conversation.messages)
          )
        ).map((conversation) => ({
          ...conversation,
          messages: conversation.messages
            .filter((message) =>
              !(message.role === "system" && message.text === LEGACY_MODEL_CATALOG_NOTICE)
            )
            .map((message) => ({
              ...message,
              taskOriginLabel: restoredMessageOrigin(message),
              activityLog: restoreActivityLog(message.activityLog),
              /*
               * 恢复记录必须**结构化地**过一遍白名单，而不是原样信任本地存储：
               * 旧版本、被手改过、或混进越界字段的记录一律收敛（或整个丢弃）。
               * 宁可让用户重新发一次需求，也不把来源值之类的字段带回内存。
               */
              taskResume: (() => {
                const record = message.taskResume
                  ? sanitizeTaskResumeRecord(message.taskResume)
                  : null;
                return record ? reloadTaskResume(record) : undefined;
              })(),
              /*
               * 面板重开 = 内存对象身份必然丢失，属于"**证明不了**仍是原授权对象"，
               * 因此收敛为 `"unconfirmed"`（而不是 `"invalidated"`）。
               * 两者的区别不是措辞：`invalidated` 断言"范围已变"，重开后我们
               * 并没有那个证据，不能替用户下这个结论。
               */
              clarification: message.clarification?.status === "pending"
                ? { ...message.clarification, status: "unconfirmed" as const }
                : message.clarification
            }))
        }))
      : [];
    if (conversations.length > 0) {
      // 读取路径与 Excel 侧保持一致：先在原始存储上检测并脱敏，再进入可渲染
      // 状态（理由详见 conversation.ts 的 `loadChatHistory`）。凡是原始文本里
      // 检出凭据的会话，都登记到一个**独立且可持久化**的标记里 —— 脱敏之后
      // 就再也匹配不到密钥了，靠"还能不能匹配"做发送闸会在重开后自动松开。
      const legacyIds = new Set<string>(
        Array.isArray(stored?.legacyCredentialConversationIds)
          ? stored.legacyCredentialConversationIds.filter(
              (id): id is string => typeof id === "string"
            )
          : []
      );
      for (const conversation of conversations) {
        const carriedCredential =
          containsCredentialText(conversation.title) ||
          conversation.messages.some((message) =>
            containsCredentialText(message.text)
          );
        if (carriedCredential) legacyIds.add(conversation.id);
      }
      const sanitized = redactHistoryCredentials({
        activeConversationId: String(stored?.activeConversationId ?? ""),
        conversations,
        legacyCredentialConversationIds: [...legacyIds]
      } as never) as unknown as WpsChatHistory;

      // 这里**不做**措辞还原（`replaceRestoredSecrets`）：返回对象会被落盘
      // effect 再 `redactHistoryCredentials` 一次，若现在把 `【已隐藏】` 换成
      // 人话，落盘时匹配不到占位符，下一轮读取又会把真凭据渲染出来。措辞还原
      // 由 `renderWpsRestoredSecrets` 在挂载时做一次。
      const activeConversationId = sanitized.conversations.some(
        (conversation) => conversation.id === stored?.activeConversationId
      )
        ? String(stored?.activeConversationId)
        : sanitized.conversations[0].id;
      return { ...sanitized, activeConversationId };
    }
  } catch {
    // 损坏或不可用的宿主存储不应阻断任务窗格启动。
  }
  const conversation = createWpsConversation();
  return {
    activeConversationId: conversation.id,
    conversations: [conversation],
    legacyCredentialConversationIds: []
  };
}

/**
 * 把「落盘占位符」还原成界面措辞 —— 只做一次，且只在挂载时。
 *
 * 与 Excel 端同一考量：落盘 effect 每次都会把 state 重新脱敏写回存储，所以在
 * 它之前保留原样占位符是安全的；把还原放到读取路径里则会让占位符在落盘时消失，
 * 脱敏再也匹配不到，真凭据会在下一轮循环里重新渲染。
 */
function renderWpsRestoredSecrets(history: WpsChatHistory): WpsChatHistory {
  return {
    ...history,
    conversations: history.conversations.map((conversation) => ({
      ...conversation,
      title: replaceRestoredSecrets(conversation.title ?? ""),
      messages: conversation.messages.map((message) => ({
        ...message,
        text: replaceRestoredSecrets(message.text ?? "")
      }))
    }))
  };
}

function formatConversationTime(value: string): string {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  return date.toLocaleString("zh-CN", {
    month: "numeric",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit"
  });
}

/** 是否为格式动作（走格式快照路径，预览显示格式变化而非"写入值"）。 */


/** 动作类型的短标签（预览标题用）。格式动作给明确描述，不冒充"写入值"。 */
function actionTypeLabel(type: string): string {
  if (type === "clearRange") return "清空内容";
  if (type === "writeFormulas") return "写入公式";
  if (type === "writeValues") return "写入值";
  if (type === "setFont") return "设置字体";
  if (type === "setAlignment") return "设置对齐";
  if (type === "resizeRange") return "调整尺寸";
  return "写入值";
}

/**
 * 作者名后面那个来源徽标写什么；`null` = 这一行不带徽标。
 *
 * **只此一份**：分组判据（`messageRows.ts` 的 `badge` 入参）与真正渲染的 `<em>`
 * 都读它 —— 两处各写一遍的话，判据会以为"徽标换了"而界面没换（或反过来）。
 * 文案与本端原有口径一致（结果卡先于澄清判，带过程/计划/验证时不带徽标）。
 */
function messageAuthorBadge(message: ChatMessage): string | null {
  if (message.resultContext) return "本地工具";
  if (message.clarification) return "需求确认";
  if (message.activityLog || message.planPreview || message.verification) return null;
  return "Agent";
}

export default function WpsAgentPanel({
  selectedSheetIndexes,
  resolveSelectedSheetIndexes,
  scopeMode = "manual",
  scopeSource = "workbook",
  folderScope = null,
  onAuthorizeTarget,
  onFollowActiveSheet,
  onScopeConfirmationReady,
  scopeSelectionPending = false,
  onOpenScope,
  onSelectSourceScope,
  scopeRestored = false,
  scopePickerOpen = false,
  scopeDock,
  scopeOverlay
}: WpsAgentPanelProps) {
  // 模型目录只包含用户真实配置的连接。初始列表为空、状态单独表达，
  // 不再注入虚拟的 “基础模式” 占位项——目录尚未加载或读取失败时，
  // 那会让人误以为“已经选好模型，可以开始对话”。
  const [models, setModels] = useState<ModelOption[]>([]);
  const [defaultModelId, setDefaultModelId] = useState<string | null>(null);
  const [catalogStatus, setCatalogStatus] = useState<ModelCatalogStatus>("idle");
  const [prompt, setPrompt] = useState("");
  const {
    pendingImages, setPendingImages, preparingImages, imageError, setImageError,
    draggingImage, addImageFiles, clearImages, removeImage, handleDrop,
    handleImagePaste, handleDragEnter, handleDragLeave, handleDragOver
  } = useImageAttachments();
  const imageInputRef = useRef<HTMLInputElement>(null);
  // Only names/required flags enter history; image bytes live in task-scoped memory.
  const taskImagesRef = useRef(new Map<string, PendingImage[]>());
  /**
   * 输入框的固定高度（`null` = 跟着内容自动长高）。与 Excel 端同义：由共享的
   * `useComposerResize` 读写，拖动上方把手或按 ↑/↓ 时变化，双击把手回到自动。
   */
  const [composerHeight, setComposerHeight] = useState<number | null>(null);
  const [chatHistory, setChatHistory] = useState<WpsChatHistory>(() =>
    renderWpsRestoredSecrets(loadWpsChatHistory())
  );
  const resumeConversationRef = useRef(chatHistory.activeConversationId);
  resumeConversationRef.current = chatHistory.activeConversationId;
  const messages = useMemo(
    () =>
      chatHistory.conversations.find(
        (conversation) => conversation.id === chatHistory.activeConversationId
      )?.messages ?? [],
    [chatHistory]
  );
  /**
   * 当前对话是否被标为"旧记录里曾带真凭据"。
   *
   * 判据是**持久化标记**（`legacyCredentialConversationIds`），不是"文本里还能
   * 不能匹配到密钥"。读取路径已经把这些会话脱敏，脱敏后当然匹配不到；拿"匹配
   * 不到"当"已安全"会让重开之后发送闸自动打开。
   */
  const staleCredentials = useMemo(
    () =>
      isLegacyCredentialConversation(
        chatHistory as never,
        chatHistory.activeConversationId
      ),
    [chatHistory]
  );
  const [progress, setProgress] = useState<WpsReadonlyTurnProgress | null>(null);
  const [activeActivityMessageId, setActiveActivityMessageId] = useState<string | null>(null);
  const [writeProgress, setWriteProgress] = useState<string | null>(null);
  /**
   * 宿主正在做**不可中断**的事（写前快照 / 写入 / 回读 / 撤销）。
   *
   * 取值来自执行器自己的阶段（`executeWpsPlan` 的 `update.stage`）与撤销链路，
   * **不是**从"界面上有没有那行进度文字"反推：那行文字是呈现，文案一改、或某条分支
   * 忘了设置，按钮就会悄悄变得"可以暂停"。暂停判据只认这个值。
   */
  const [hostStage, setHostStage] = useState<
    "snapshot" | "writing" | "verifying" | "undoing" | null
  >(null);
  const [pendingPlan, setPendingPlan] = useState<WpsPreparedPlan | null>(null);
  type ResultReceipt = { executionId: string; verified: boolean; undoable: boolean; record: WpsUndoRecord | null; persistence?: 'session' | 'ledger' };
  const nativeAuthorizationRef = useRef<{taskId:string;context:Awaited<ReturnType<typeof authorizeNativeSession>>}|null>(null);
  const [resultReview] = useState(() => new ResultReview<WpsBeforeResult, ResultReceipt, WpsResultMarks, WpsNativeComparison>());
  const reviewMarkerOwner = useRef<{ identity: string; executionId: string } | null>(null);
  const resultReviewState = useSyncExternalStore(resultReview.subscribe, resultReview.getSnapshot, resultReview.getSnapshot);
  const compactComparison = useCompactComparison(resultReview, resultReviewState, compactWpsReviewPane);
  const [resultTitle, setResultTitle] = useState('');
  const [reviewUpdateOnly,setReviewUpdateOnly]=useState(false);
  /**
   * 「结果摘要」要按阶段说"下一步点哪"。
   *
   * `resultReviewState` 描述的是**当前**那次审阅 = 最近一条带执行的回复；
   * 历史消息拿它去说自己"正在待审阅"就是假的。所以只喂给最后一条，
   * 其余消息按撤销/恢复结论自行判定（`processOutcomePhaseFrom`）。
   */
  const lastExecutionMessageId = [...messages].reverse().find((message) =>
    Boolean(message.changeReviewExecutionId || message.verification))?.id ?? null;
  /*
   * 终态**写回对话**：固定操作条在确认/放弃成功后收起，业务状态不能跟着消失。
   * 这里只补一条状态行（去重），保存工具与撤销入口仍由结果卡承载。
   */
  const settledLoggedRef = useRef<string | null>(null);
  useEffect(() => {
    const { phase, key, executionId } = resultReviewState;
    if (!key || (phase !== "confirmed" && phase !== "discarded")) return;
    if (executionId) recordNativePlanPreview(key, executionId, phase);
    /*
     * 这次 discard 是**撤销入口**造成的（`settleExternally` 只同步状态），
     * 不是用户点了「放弃变更」—— 那条路的结果文案已经由 `undoExecution` 给了
     * （"已撤销「…」，并回读确认恢复成功"），这里再补一句"已放弃并恢复"就是
     * 同一件事的重复反馈。跳过它，并清掉标记等下一轮。
     */
    if (phase === "discarded" && executionId && executionId === undoSettledExecutionIdRef.current) {
      undoSettledExecutionIdRef.current = null;
      return;
    }
    const stamp = `${key}:${phase}`;
    if (settledLoggedRef.current === stamp) return;
    settledLoggedRef.current = stamp;
    append({
      role: "assistant",
      text: phase === "confirmed"
        ? "已确认变更：已接受当前结果并移除本次审阅标记；保存为工具与「撤销本次执行」可用。"
        : "已放弃并恢复：主表已按本次恢复点还原。",
      /* 归到这次执行的记录下面，不在消息流末尾单独占一大块。 */
      feedback: executionId ? {
        executionId,
        kind: phase === "confirmed" ? "confirmed" : "discarded",
        text: phase === "confirmed" ? "已确认变更" : "已放弃并恢复：工作簿已按恢复点还原。"
      } : undefined
    });
  }, [resultReviewState.phase, resultReviewState.key, resultReviewState.executionId]);

  /*
   * 展示副本没清理掉 → 归到本次执行记录下面。按「执行身份 + 真实副本身份集合」
   * 去重；文案只说展示副本，不碰"工作簿已恢复"这个业务结论。
   */
  const copyCleanupLoggedRef = useRef<string | null>(null);
  useEffect(() => {
    const cleanup = resultReviewState.copyCleanup;
    const executionId = resultReviewState.executionId;
    if (!cleanup || cleanup.count === 0 || !executionId) {
      copyCleanupLoggedRef.current = null;
      return;
    }
    const stamp = `${executionId}:${cleanup.issues.map((issue) => issue.identity).sort().join("|")}`;
    if (copyCleanupLoggedRef.current === stamp) return;
    copyCleanupLoggedRef.current = stamp;
    append({
      role: "system",
      text: cleanup.headline,
      feedback: {
        executionId, kind: "copy_cleanup_failed", text: cleanup.headline, issues: cleanup.issues
      }
    });
  }, [resultReviewState.copyCleanup, resultReviewState.executionId]);
  /**
   * 已执行计划的**展示副本**：只用于事后复核"按什么口径改的"。
   *
   * 执行后 `pendingPlan` 会被清空（它是"待执行"的现场），但这张卡要留在对话里，
   * 否则用户事后只能看到"已执行"，看不到采用了哪些口径、格式动作改了什么。
   */
  const [executedPlan, setExecutedPlan] = useState<{ messageId: string; plan: WpsPreparedPlan; revised: boolean } | null>(null);
  const resultUndoRef = useRef<(id: string, origin?: "undo" | "discard") => Promise<boolean>>(async () => false);
  // 首次生成副本时调整窗格；消息更新不会主动重新排列。
  const reviewPaneNeedsResize = useWpsReviewPaneRatio(resultReviewState.comparing ? null : resultReview.getComparisonCopy() ?? null);
  const [pendingPlanMessageId, setPendingPlanMessageId] = useState<string | null>(null);
  /**
   * 这份待执行计划**属于哪一次执行**。
   *
   * `pendingPlan` 是"待执行"的现场；执行一开始它就绑定了账本里的执行身份
   * （`operationId`）。写失败时它被刻意留着（用户还要靠它看计划），于是恢复动作
   * 把这次执行推到终态之后，必须收尾**它自己那张**计划卡 —— 否则 `pendingPlan`
   * 会一直非空，新任务永远被"请先确认或取消当前写入计划"挡住，用户只能靠
   * 「＋ → 放弃计划并新建」绕行。
   *
   * 归属同时记**计划对象引用**与 `operationId`，收尾时两者都要对上：
   * 重新规划会换一个新的计划对象，按"当前 pendingPlan"收尾就会清掉别人的计划。
   * 用 ref 而不是 state：收尾发生在异步回调里，读渲染闭包只会拿到点击那一刻的旧值。
   */
  const pendingPlanExecutionRef = useRef<{
    plan: WpsPreparedPlan;
    messageId: string | null;
    operationId: string;
    revised: boolean;
  } | null>(null);
  const [undoRecord, setUndoRecord] = useState<WpsUndoRecord | null>(null);
  /**
   * 正在撤销的那一次执行（`executionId`）。
   *
   * 撤销**不新增执行过程卡片**：处理中只把原入口的文字换成「正在撤销…」并禁用
   * 重复点击，逐步进度留在内部（`writeProgress` 单行指示）不进对话。
   * 所以这里只需要知道"哪一次正在撤"，好让对应的按钮改字、变灰。
   */
  const [undoingExecutionId, setUndoingExecutionId] = useState<string | null>(null);
  /**
   * 因「撤销本次执行」而收尾的那次审阅（`executionId`）。
   *
   * `settleExternally` 只同步审阅状态，**不应**再生成一条放弃文案 ——
   * 那条消息是用户点「放弃变更」时才有的结果。这里记下是哪一次，
   * 收尾消息效应据此跳过，避免"已撤销…"与"已放弃并恢复…"重复反馈。
   */
  const undoSettledExecutionIdRef = useRef<string | null>(null);
  /**
   * CAP-03 重载恢复：面板重开后从本地发现索引查服务端账本，核出这次未完成写入
   * 的现场。`null` = 没有需要核对的写入；否则是服务端状态 + 身份/现场核对结论。
   */
  const [wpsWrittenInspection,setWpsWrittenInspection] = useState<{operationId:string;detail:string;canUndo?:boolean}|null>(null);
  const wpsWrittenInspectionLock = useRef(false);
  const [storedWpsRecovery, setWpsRecovery] = useState<{
    operationId: string;
    workbookIdentity: string;
    /** 这次执行所属任务。重新预览要靠它找回原始需求，不能按"最近一次任务"猜。 */
    taskId: string;
    state: WpsExecutionState | null;
    identity: WpsIdentityVerdict;
    verdict: WpsReconcileVerdict;
    checking: boolean;
    /** 正在提交补记/核对/重新预览。防止连点造成重复回执。 */
    acting: boolean;
    /**
     * 这张卡是谁摆出来的：`selected` = 用户点选的候选，`auto` = 自动发现/刷新得到的。
     *
     * 用户点选过之后，自动发现不许把它改判（详见 `discoverWpsRecovery`）—— 否则用户
     * 选的是一场执行，"需重新规划/需人工核对"的却是另一场。
     */
    source: "selected" | "auto";
  } | null>(null);
  /**
   * 同一工作簿有**多条**未完成执行时的候选列表。
   *
   * 与 `wpsRecovery` 互斥：有候选就没有已选定的那一条。这里刻意不自动挑最新的一条 ——
   * 替用户选一次就等于替用户决定"哪次写入可以不管"。
   */
  const [storedWpsRecoveryChoices, setWpsRecoveryChoices] = useState<{
    workbookIdentity: string;
    candidates: PendingExecutionCandidate[];
    truncated: boolean;
  } | null>(null);
  /** 已找到执行且审阅有阻断或限制时的说明。查询异常由 wpsLookup 单独展示。 */
  const [wpsDiscoveryFailure, setWpsDiscoveryFailure] = useState<string | null>(null);
  /**
   * 当前活动工作簿身份（`wps-path:` 字符串，未保存/不可读时为 `null`）。
   *
   * 它是发现 effect 的依赖：工作簿一换（或元数据晚到），这个值变了，发现就重跑一次。
   * 读取入口与登记/状态核对**同一个函数**，不另拼一份"差不多的身份"。
   */
  const [workbookIdentityKey, setWorkbookIdentityKey] = useState<string | null>(() =>
    currentWpsWorkbookIdentity(getWpsApplication())
  );
  const liveWpsRecoveryIdentity = currentWpsWorkbookIdentity(getWpsApplication());
  const reviewOwner = reviewMarkerOwner.current;
  const ownReview = reviewOwner?.executionId === resultReviewState.executionId;
  const otherReviewBook = ownReview && reviewOwner?.identity !== liveWpsRecoveryIdentity;
  const reviewMarkOnAnotherBook = otherReviewBook && scopeSource === 'workbook';
  const wpsRecovery = storedWpsRecovery?.workbookIdentity === liveWpsRecoveryIdentity ? storedWpsRecovery : null;
  const wpsRecoveryChoices = storedWpsRecoveryChoices?.workbookIdentity === liveWpsRecoveryIdentity
    ? storedWpsRecoveryChoices : null;
  const wpsLookup = useExecutionLookupNotices("wps", scopeSource === "workbook" ? workbookIdentityKey : null);
  /** 代数闸：身份/范围变化后，旧查询的迟到响应不得覆盖新现场。 */
  const discoveryGenerationRef = useRef(0);
  /**
   * 最近一次渲染出来的恢复卡（只用于异步流程里"现在摆着的是哪一条"的判断）。
   *
   * 发现流程跨多个 `await`，那时闭包里的 `wpsRecovery` 已经过期；拿它判断"是否已经是同一条"
   * 会得出错误结论（重复查询，或把刚摆好的卡当成没有）。
   */
  const wpsRecoveryRef = useRef<{
    operationId: string;
    workbookIdentity: string;
    /** 与 `wpsRecovery.taskId` 同一个值；重新核验要按它判断"还是不是同一条"。 */
    taskId: string;
    source: "selected" | "auto";
    state: WpsExecutionState | null;
  } | null>(null);
  wpsRecoveryRef.current = storedWpsRecovery;
  /** 只读发现/选定去重闸：与"执行动作锁"分开 —— 读不该被写锁挡，写也不该被读放开。 */
  const discoveryBusyRef = useRef(false);
  // 双栏的完整前后矩阵只活在这里（按 executionId 索引的会话内内存）。
  const recoveryActionLock = useRef(false);
  const [recoveryScopeConfirmed, setRecoveryScopeConfirmed] = useState(false);
  useEffect(() => { setRecoveryScopeConfirmed(false); }, [wpsRecovery?.operationId, selectedSheetIndexes]);
  // 刻意不挂到 ChatMessage 上：消息会持久化到 WPS_CHAT_STORAGE_KEY，
  // 矩阵不许进历史、也不许出站（方案 §7）。消息里只留一个 executionId 当索引。
  const changeReviewsRef = useRef(new Map<string, RangeChangeReview[]>());
  // 撤销成功后完整矩阵要释放，但"这次确实改过、后来撤销了"是历史事实，不能一并抹掉。
  // 留下的是 changeReviewSummary 形态：只有定位与计数，没有任何单元格内容。
  const changeReviewSummariesRef = useRef(new Map<string, ChangeReviewSummary[]>());
  const [clarification, setClarification] = useState<PendingClarification | null>(null);
  /*
   * 澄清回答的新形态：**点选项只选中，发送才提交**。
   *
   * 选中状态按「哪道题 + 第几个选项」记，而不是只记序号：换题、换对话、重开面板
   * 之后 `messageId` 变了，这份选中就自动作废 —— 不需要一个容易漏掉的 effect 去清。
   * 自由输入就是输入框本身（不再开第二个光标）。
   */
  const [clarificationChoice, setClarificationChoice] =
    useState<{ messageId: string; index: number } | null>(null);
  /** 当前题目的字段草稿。 */
  const [clarificationFieldDrafts, setClarificationFieldDrafts] = useState<Record<string, string>>({});
  /**
   * 当前活跃的规划暂停（CAP-02）。
   *
   * `payload` 是服务端给的暂停现场快照，只活在内存里（含模型连接元数据，不进历史）。
   * `view` 是当时那一刻推出的续跑方案；**点击续跑时会重新查询服务端状态**，
   * 因为 `revision` 可能已被后台推进 —— 用旧 revision 继续会直接被 CAS 拒绝。
   */
  const [planningPause, setPlanningPause] = useState<{
    turnId: string;
    payload: PlanningPauseResult;
    view: WpsPlanningResumeView;
    originalPrompt: string;
    sourceMessageId: string;
  } | null>(null);
  /**
   * 面板重开后正在核对的暂停（CAP-02 第 5 条）。
   *
   * 历史里那些暂停卡是**当时那一刻**的快照。重开后必须先拿 `turnId` 去服务端
   * 查真实状态，再决定还画不画"继续任务"按钮 —— 中间它可能已经跑完了，
   * 或者被别的窗口接手了。核完之前一律**不画可点按钮**，避免用户点到一份
   * 基于过期 `revision` 的动作（服务端 CAS 必然拒绝，界面上却像"按钮坏了"）。
   *
   * 只放 `turnId`，不放任何载荷 —— 载荷以服务端返回为准。
   */
  const [planningPauseReload, setPlanningPauseReload] = useState<{
    /** 正在核对 / 已核对的那一条。`null` = 历史里没有暂停需要核对。 */
    turnId: string | null;
    checking: boolean;
    /** 核对结论：服务端说不能继续时的真实原因（展示用，不参与判定）。 */
    blockedReason: string | null;
    canRecheck?: boolean;
  } | null>(null);
  /**
   * 续跑请求的幂等键（CAP-02 第 2 条）。
   *
   * **同一次继续操作固定一个 requestId**：用户点"继续"时生成一次，此后无论
   * 超时重试多少次、网络抖动重发多少次，都沿用同一个值。服务端按
   * `(turn_id, request_id)` 判重，同一个值只会追加一次预算、只跑一轮规划。
   *
   * 只有新的一次继续轮次（上一次已经结束、用户重新点击）才换新身份。
   */
  const resumeRequestRef = useRef<{ turnId: string; requestId: string } | null>(null);
  /**
   * 续跑并发闸。
   *
   * 用 ref 而非 `busy`：`busy` 是异步渲染出来的，连点两下时两帧都读到 `false`，
   * 于是两次请求都发出去 —— 正好是幂等键要防的那种重复。ref 的读写是同步的，
   * 第二次点击必然看到第一次已经置位。
   */
  const invalidPlanningTurnsRef = useRef(new Set<string>());
  const resumingPauseRef = useRef(false);
  const [continuingTurnId, setContinuingTurnId] = useState<string | null>(null);
  /**
   * 续跑要带回的处理上下文：原需求、原授权表序号、原澄清轮次。
   *
   * 续跑结果进入 `applyTurnResult` 时需要"这是哪一件事"的上下文，否则计划
   * 预览会挂到一个空的 taskId 上、澄清卡的轮次也会归零。这些字段在发起
   * 规划时就记下，暂停后仍留在内存里（不落盘：它们含原需求文本）。
   */
  const pauseCarryRef = useRef<{
    turnId: string;
    originalPrompt: string;
    selectedSheetIndexes: number[];
    clarificationRound: number;
  } | null>(null);
  /**
   * 本轮规划在服务端的任务身份，由 `runWpsTurn` 在意图阶段上报。
   *
   * 断线恢复（第 4 条）靠它去查真实状态。没拿到身份就**不能**声称"服务端没有
   * 这条任务" —— 那会把"我不知道"谎报成"它不存在"，进而放行一次重复规划。
   */
  const turnIdRefForStream = useRef<string | null>(null);
  const streamCursorRef = useRef<{ turnId: string; sequence: number } | null>(null);
  const pauseRequestedRef = useRef<AbortController | null>(null);
  const cancelRequestedRef = useRef<AbortController | null>(null);
  /**
   * 暂停请求到了哪一步（三件事分开，不许互相冒充）：
   *
   *  - `requesting`：刚发出请求，还没有任何答案；
   *  - `local-stopped`：**本端**已经停止接收（这是按下暂停那一刻就成立的事实）；
   *  - `acknowledged`：服务端接受了暂停请求（`pauseRequested: true`）—— 仍然
   *    **不等于**它已经停下，停下与否只由任务状态决定；
   *  - `unconfirmed`：请求失败/超时，服务端状态未知（如实说不知道）。
   *
   * 旧实现把"断开 SSE"直接当成"已暂停"，失败分支只吞一句"未能确认"。
   */
  const pauseRequestGenerationRef = useRef(0);
  const [pauseRequestState, setPauseRequestState] = useState<{
    phase: "requesting" | "local-stopped" | "acknowledged" | "unconfirmed";
    detail: string;
  } | null>(null);
  const prePlanningPause = usePrePlanningPause<{
    prompt: string; images: PendingImage[]; taskContext?: AgentTaskContext;
    activityMessageId: string; messageUnderstanding?: Awaited<ReturnType<typeof understandMessage>>;
  }>(JSON.stringify([chatHistory.activeConversationId, scopeSource, scopeMode, selectedSheetIndexes]));
  const stoppedRetryImagesRef = useRef(new Map<string, PendingImage[]>());
  const planningInspectionRef = useRef<AbortController | null>(null);
  const pendingInspectionMessageRef = useRef<string | null>(null);
  // 原任务的宿主身份只驻内存，不落盘、不传给模型。
  const planningTargetRef = useRef<WpsObjectIdentity | null>(null);
  /**
   * 当前用户任务的**稳定身份**。
   *
   * 每次新的用户请求（`showUser !== false`）换一个 —— 一个 taskId 对应一件事；
   * 同一任务内的重新规划、重新授权、重新生成预览都沿用它，因此"换了 turnId
   * 仍是同一件任务"在界面上是可判定的，恢复卡也据此绑定到原消息。
   */
  const taskIdRef = useRef<string>(newTaskId());
  // Keep recovery ownership separate from whichever message is currently being understood.
  const planningContextsRef = useRef(new Map<string, {
    conversationId: string;
    carry: NonNullable<typeof pauseCarryRef.current>;
    target: WpsObjectIdentity | null;
    taskId: string;
    cursor: typeof streamCursorRef.current;
    resumeIdentity: typeof resumeRequestRef.current;
  }>());
  const retainPlanningContext = () => {
    const carry = pauseCarryRef.current;
    if (!carry) return;
    planningContextsRef.current.set(carry.turnId, {
      conversationId: chatHistory.activeConversationId, carry,
      target: planningTargetRef.current, taskId: taskIdRef.current,
      cursor: streamCursorRef.current, resumeIdentity: resumeRequestRef.current
    });
  };
  /**
   * 从历史任务继续时要**带过去**的东西：原 `taskId` 与用户已确认过的回答。
   *
   * 为什么必须显式携带：`taskIdRef` 的初值是面板挂载时随机生成的 —— 重开之后
   * 它就是**另一个身份**。若继续时不用记录里的 `taskId`，新的记录会挂到一个
   * 与历史无关的 id 上，"同一件事"当场断掉；确认信息也会被丢掉，用户被迫重答。
   *
   * 只在"继续历史任务"这一轮生效；该轮结束后清空，避免影响后续新任务。
   */
  const resumeCarryRef = useRef<{
    taskId: string;
    confirmations: TaskResumeConfirmation[];
    originalPrompt?: string;
  } | null>(null);
  // 本地补全结果只在内存中等待显式重新授权，绝不进入历史或模型请求。
  const localMappingResumeRef = useRef<{
    pending: PendingClarification;
    rule: NonNullable<WpsTurnClarification["localMapping"]>["rule"];
    identity: ReturnType<typeof captureWpsObjectIdentity> | null;
  } | null>(null);
  const retryTurnRef = useRef<(question: string, options?: {
    intentConfirmed?: boolean; clarificationRound?: number; showUser?: boolean; targetConfirmedRetry?: boolean; images?: PendingImage[]; messageUnderstanding?: Awaited<ReturnType<typeof understandMessage>>; taskContext?: AgentTaskContext;
  }) => void>(() => {});
  const resumeTaskRef = useRef<(message: ChatMessage) => void>(() => {});
  const targetGuard = useAuthorizedTarget({
    noticeTaskKey: () => JSON.stringify([chatHistory.activeConversationId, resumeCarryRef.current?.taskId ?? taskIdRef.current]),
    selectionPending: () => scopeSelectionPending,
    enabled: true,
    monitorPaused: progress !== null || writeProgress !== null,
    followActiveSheet: () => scopeMode === "auto",
    rememberAuthorizedSheets: true,
    suppressBackgroundScopeNotice: true,
    onFollowActiveSheet: (target) => {
      onFollowActiveSheet?.(target.selected.map(Number));
    },
    isReviewCopy: (target) => isWpsReviewCopyTarget(target) || isWpsReviewCopyWorkbook(target.fileRef as never),
    inspect: () => inspectWpsAuthorizedTarget(scopeMode === "auto" ? null : selectedSheetIndexes),
    analysisEvidence: wpsAnalysisTargetEvidence,
    /*
     * 范围判定的最小诊断（只有布尔值/原因码）。不是判据：拿掉它，行为一字不变。
     * 真机窗格开不了 devtools，提示标题又只有几种，所以要留一份可回收的现场。
     */
    onTargetDiagnostic: recordWpsTargetDiagnostic,
    adopt: (target) => {
      onAuthorizeTarget?.(target.selected.map(Number));
      /*
       * **只有授权真的变了才递增版本。**
       *
       * 原来在比较之前就 `+1`：用户只是"核对一下范围"（尤其副本获得焦点后
       * 再核对）也会把 `authorizationRevision` 推进一格，于是正在进行的审阅
       * 被判成"计划/授权已变化"，确认与放弃反复失败。版本号是"已提交范围的
       * 身份"，不是"用户点过确认"的计数。
       */
      const nextKey = authorizationKeyOf(target.selected.map(Number));
      if (nextKey === authorizationRevisionBaseRef.current) return;
      authorizationRevisionBaseRef.current = nextKey;
      setAuthorizationRevision((value) => value + 1);
      // Old data-derived artifacts cannot be adopted by a newly authorized target.
      localMappingResumeRef.current = null;
      clarificationObjectIdentityRef.current = null;
      setPendingPlan(null);
      setPendingPlanMessageId(null);
      setClarification(null);
      setChatHistory((current) => ({ ...current, conversations: current.conversations.map((conversation) =>
        ({ ...conversation, messages: invalidatePendingClarifications(conversation.messages).map((message) =>
          message.planPreview?.status === "pending"
            ? { ...message, planPreview: { ...message.planPreview, status: "cancelled" as const } } : message) })) }));
    }
  });
  // Restored source tasks run capability checks during render, so model selection
  // must be initialized before the authorization hook reads it.
  /** 读取失败保留原有模型选择，不把后台不可用误报成用户没有配置模型。 */
  const refreshModelCatalog = useCallback(async () => {
    setCatalogStatus((current) => (current === "ready" ? current : "loading"));
    try {
      const catalog = await listModels();
      setModels(catalog.models);
      setDefaultModelId(catalog.defaultModelId);
      setCatalogStatus("ready");
      return {
        modelOptions: catalog.models,
        defaultModelId: catalog.defaultModelId
      };
    } catch {
      setCatalogStatus("failed");
      return null;
    }
  }, []);

  const modelManagement = useModelManagement({
    refreshServiceHealth: refreshModelCatalog
  });

  /**
   * 界面展示的模型必须与请求实际发送的 modelId 完全一致：
   * 这里和 Excel 端共用同一份选择规则，解析不出有效连接时就是「未配置」，
   * 绝不回退到目录首项，也不再有任何虚拟的基础模式占位项。
   */
  const effectiveModelId = useMemo(
    () => chooseAvailableModel(models, modelManagement.selectedModelId, defaultModelId),
    [models, modelManagement.selectedModelId, defaultModelId]
  );

  const sourceRequestCatalog = useRef<{ prompt: string; conversationId: string; target: AuthorizedTarget; objects: ReturnType<typeof captureWpsObjectIdentity> } | null>(null);
  const sourceObjectBindings = useRef(new Map<string, ReturnType<typeof captureWpsObjectIdentity>>());
  const nativeReadonlyRef = useRef<WpsReadonlySelection | null>(null);
  if (!nativeReadonlyRef.current) nativeReadonlyRef.current = new WpsReadonlySelection(() => getWpsApplication());
  const nativeReadonly = nativeReadonlyRef.current;
  useEffect(() => () => nativeReadonly.dispose(), [nativeReadonly, chatHistory.activeConversationId]);
  const sourceAuthorization = useSourceAuthorizationTask({
    host: 'wps', conversationId: chatHistory.activeConversationId,
    conversationIds: chatHistory.conversations.map(conversation => conversation.id),
    onStateChange: (id, state) => setChatHistory(history => ({ ...history, conversations: history.conversations.map(conversation => ({ ...conversation, messages: conversation.messages.map(message => message.sourceAuthorizationTaskId === id ? { ...message, text: sourceAuthorizationStatus(state) } : message) })) })),
    inspect: () => inspectWpsAuthorizedTarget(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes),
    freshSelection: {
      supports: intent => isSdkPlanningModel(effectiveModelId) && nativeReadonly.supports(intent),
      open: task => nativeReadonly.open(task),
      capture: (task, target) => nativeReadonly.capture(task, target),
      verify: task => nativeReadonly.valid(task),
      dispose: () => nativeReadonly.dispose()
    },
    capture: (id, target, required) => {
      const saved = sourceRequestCatalog.current?.objects;
      if (!saved) throw new Error('缺少原查询的来源会话证据。');
      sourceObjectBindings.current.set(id, { ...saved, sheets: saved.sheets.filter(sheet => required.includes(sheet.name)) });
    },
    verify: async id => { const saved = sourceObjectBindings.current.get(id); return Boolean(saved && verifyWpsObjectIdentity(getWpsApplication(), saved) === 'same'); },
    resume: async task => {
      if (task.intent.turnId) sourceQueryFences.current.set(task.intent.turnId, task.intent.request.arguments);
      await runTurn(task.originalPrompt, { showUser: false, intentOverride: task.intent,
        messageUnderstanding: { kind: 'needs_workbook_context', summary: '继续原只读查询', provider: 'model' } });
      if (lastTurnFailedRef.current) throw new Error('原查询未完成；请查看本轮错误，未重新发送需求。');
    }
  });
  useEffect(() => { onSelectSourceScope?.(null); }, [chatHistory.activeConversationId]);
  const scopeConfirmationRef = useRef<typeof targetGuard.confirmScope>(targetGuard.confirmScope);
  scopeConfirmationRef.current = (target, options) => targetGuard.confirmScope(target, { continuePendingAnalysis: !options, ...options });
  useEffect(() => {
    onScopeConfirmationReady?.((target, options) => scopeConfirmationRef.current(target, options));
    return () => onScopeConfirmationReady?.(null);
  }, [onScopeConfirmationReady]);
  /**
   * 这一轮该用的任务身份与要携带的确认信息：从历史继续时取自原记录，
   * 否则用当前任务的。**集中在这里**而不是散在各调用点 —— 漏掉任何一处，
   * 新的记录就会悄悄挂到另一个身份上。
   */
  const carried = () => ({
    taskId: resumeCarryRef.current?.taskId ?? taskIdRef.current,
    confirmations: resumeCarryRef.current?.confirmations ?? []
  });
  /**
   * 显式确认的数据授权版本。只在**已提交范围**真正变化时递增 ——
   * 勾选草稿的增删不改它，否则用户每取消一次勾选就会把待恢复任务打掉。
   */
  const [authorizationRevision, setAuthorizationRevision] = useState(1);
  const authorizationRevisionBaseRef = useRef(authorizationKeyOf(selectedSheetIndexes));
  const nativeScopeRevisionRef=useRef(authorizationRevision);
  nativeScopeRevisionRef.current=authorizationRevision;
  useEffect(()=>{
    nativeAuthorizationRef.current?.context.client.close();
    nativeAuthorizationRef.current=null;
  },[authorizationRevision]);
  /** 正在继续的任务所属消息：用于禁用重复点击。 */
  const [resumingTaskMessageId, setResumingTaskMessageId] = useState<string | null>(null);
  /**
   * 上一轮 `runTurn` 是否以失败告终。
   *
   * `runTurn` 自己吞掉异常并写系统消息，调用方拿不到结果；续答路径需要据此
   * 决定"这张卡是已完成，还是变成了可恢复的中断卡"。
   */
  const lastTurnFailedRef = useRef(false);
  const activePromptRef = useRef("");
  const activeImagesRef = useRef<PendingImage[]>([]);
  const pendingSupplementRef = useRef<{
    text: string; base: string; conversationId: string; mode: string;
    target: AuthorizedTarget | null; images: PendingImage[];
  } | null>(null);

  const [themeOpen, setThemeOpen] = useState(false);
  const [petVisible, setPetVisible] = useState(() => {
    try {
      return normalizePetVisibility(localStorage.getItem(PET_VISIBILITY_STORAGE_KEY));
    } catch {
      return true;
    }
  });
  const [modelMenuOpen, setModelMenuOpen] = useState(false);
  const [modelSettingsOpen, setModelSettingsOpen] = useState(false);
  const [toolsOpen, setToolsOpen] = useState(false);
  const [backupOpen, setBackupOpen] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [pendingDeleteConversationId, setPendingDeleteConversationId] = useState<string | null>(null);
  const [moreMenuOpen, setMoreMenuOpen] = useState(false);
  // 开发期能力探针只活在当前面板内存，不进入聊天历史或本地存储。

  const [ruleManagerOpen, setRuleManagerOpen] = useState(false);
  const [tools, setTools] = useState(loadTools);
  const [queryTools] = useState(loadQueryTools);
  // 已保存工具的「编辑计划模板」抽屉：非空表示正在编辑某个固化工具的计划 JSON。
  const [toolPlanEdit, setToolPlanEdit] = useState<{ toolId: string; draft: string; error: string | null } | null>(null);
  // 验证通过后、可供「保存为工具」的最新计划（绑定实际已验证的执行身份）。
  const verifiedPlanForSaveRef = useRef<{ plan: AnalysisPlan; sourceSheetNames: string[]; executionId: string } | null>(null);
  // 保存为工具的候选上下文（执行身份 + 授权表名），与共用的 saveCandidate 配套。
  const saveToolContextRef = useRef<{ executionId: string; sourceSheetNames: string[] } | null>(null);
  const [toolName, setToolName] = useState("");
  const [toolDescription, setToolDescription] = useState("");
  /**
   * 保存为工具的资格与批准状态，复用 Excel 同一套状态机（`useExecutionApproval`）：
   * `beginSaveCandidate` 重置确认项、`saveEligibility` 由 `analyzeToolEligibility` 派生。
   */
  const {
    saveCandidate: saveToolCandidate,
    approveFixedContent,
    setApproveFixedContent,
    approveDestructive,
    setApproveDestructive,
    saveEligibility,
    beginSaveCandidate,
    closeSaveCandidate
  } = useExecutionApproval();
  const [copiedMessageId, setCopiedMessageId] = useState<string | null>(null);
  const [copyError, setCopyError] = useState(false);
  const [newConversationNotice, setNewConversationNotice] = useState<{
    id: number;
    previousSaved: boolean;
  } | null>(null);
  const [newConversationConfirmOpen, setNewConversationConfirmOpen] = useState(false);
  const controllerRef = useRef<AbortController | null>(null);
  /**
   * 当前读表桥的主人（执行身份）。`null` = 桥已收或从未建立。
   *
   * 与 `controllerRef` 分开记：核对接管 controller 之后，桥仍然属于立它的那次
   * 执行。绑在同一个布尔上，就会出现"controller 被接走 ⇒ 桥没人收"。
   */
  const bridgeOwnerRef = useRef<string | null>(null);
  /** 本轮"建桥失败已经说过一次"的闸；每轮规划开始时复位。 */
  /** 每次执行前重读的宿主现场；由 runTurn 在发起本轮规划前填好。 */
  const wpsBridgeLiveContextRef = useRef<() => WpsSdkBridgeLiveContext>(() => ({
    workbookName: "",
    workbookIdentity: "",
    sourceFingerprint: null,
    authorizedSheetNames: [],
    selectedSheetIndexes: [],
    activeWorksheet: ""
  }));
  /**
   * SDK 工具桥（WPS 端）。
   *
   * 与 Excel 端共用同一个 hook 与同一份状态机，只把"怎么读宿主"换成 JSAPI。
   * 桥只做**读**：轮询 → 复核当前授权 → 真实读取 + 确定性计算 → 回执。
   */
  const sourceQueryFences = useRef(new Map<string, import("../../excel-addin/src/contracts").QueryTableArguments>());
  const sdkBridge = useSdkToolBridge({
    hostId: "wps-et",
    createPorts: (options, binding) =>
      createWpsSdkBridgeHostPorts(
        {
          ...options,
          liveContext: () => wpsBridgeLiveContextRef.current(),
          confirmedReadonlyTask: id => nativeReadonly.has(id),
          confirmedReadonlyInput: (id, operation, sheet, range, budget) => nativeReadonly.read(id, operation, sheet, range, budget),
          queryFence: id => {
            const fence = sourceQueryFences.current.get(id);
            const saved = sourceObjectBindings.current.get(id);
            if (fence && !nativeReadonly.has(id) && (!saved || verifyWpsObjectIdentity(getWpsApplication(), saved) !== 'same'))
              throw new Error('来源工作表身份已变化，未读取来源。');
            return fence;
          }
        },
        binding
      )
  });
  /**
   * 建立/复用本次轮次的活桥。
   *
   * 首次规划与"继续分析"走**同一个入口** —— 两份实现迟早分叉，而分叉的表现是
   * "首次能用、续跑读不到表"这种只在特定路径出现的哑失败。
   *
   * `sheetIndexes` 由调用方给：首次是 `turnSheetIndexes`，续跑是建卡时记下的
   * 授权表序号。桥读取的范围必须与"刚刚核实过并交给服务端的证据"是同一批表。
   *
   * `owner` 是**这一次执行**的身份：桥立起来时记下主人，收尾时只由主人关。
   * 不记主人的后果是实测过的 —— 旧执行（或其核对）把新执行的桥关掉，新一轮
   * 一条读表指针都发不出去。
   */
  const ensureWpsBridge = async (
    turnId: string,
    sheetIndexes: readonly number[],
    signal?: AbortSignal,
    deferSource = false,
    owner: string | null = null
  ): Promise<boolean> => {
    const constrainedQuery = sourceQueryFences.current.has(turnId);
    let includeSource = !deferSource && !constrainedQuery;
    wpsBridgeLiveContextRef.current = () =>
      createWpsBridgeLiveContext(getWpsApplication(), sheetIndexes, includeSource);
    const live = wpsBridgeLiveContextRef.current();
    const ready = await sdkBridge.ensureLive({
      taskId: turnId,
      workbookName: live.workbookName,
      workbookIdentity: live.workbookIdentity,
      sourceFingerprint: live.sourceFingerprint,
      signal,
      liveContext: () => wpsBridgeLiveContextRef.current(),
      onProgress: ({ scannedRows, totalRows, sheet }) => {
        /*
         * **迟到进度不许复活运行态。**
         *
         * 暂停之后再到达的读取进度会重新 `setProgress`，界面于是又出现一条
         * "正在读取「甲」"，暂停按钮也重新变成 ■ —— 而本端已经没有可中止对象。
         * 判据用**立桥那次执行自己的 signal**：它一 abort，这条桥的任何进度都不
         * 再属于界面。
         */
        if (signal?.aborted) {
          recordPauseDiagnostic({ kind: "late-progress-ignored", source: "system", executionId: owner ?? undefined });
          return;
        }
        setProgress({
          stage: "reading",
          message: `正在读取「${sheet}」：${scannedRows} / ${totalRows} 行`
        });
      }
    });
    includeSource = !constrainedQuery;
    if (ready && owner) bridgeOwnerRef.current = owner;
    return ready;
  };
  /**
   * 暂停这一次执行。
   *
   * 三件事必须分开说，因为它们成立的时刻不同：
   *  ① **请求取消**：`abort()` 一调用，本端的连接立刻断 —— 这是本端唯一能自己
   *     确定的事实；
   *  ② **服务端暂停**：只有 `/pause` 返回 `pauseRequested: true` 才算**请求被接受**，
   *     是否真的停下仍以任务状态为准；
   *  ③ **界面停止**：活动卡、计时、按钮状态各自由收尾逻辑处理，与 ①② 都无关。
   *
   * 旧实现在没有可中止对象时**静默返回**（点了没反应），并且把失败分支并入一句
   * 事后提示 —— 用户无从分辨"没停"和"停了但界面没跟上"。
   */
  const pauseCurrentTurn = (source: "composer" | "card" = "composer") => {
    const controller = controllerRef.current;
    const owner = controllerOwnerOf(controller);
    const taskId = streamCursorRef.current?.turnId ?? turnIdRefForStream.current;
    recordPauseDiagnostic({
      kind: "pause-click",
      source,
      executionId: owner ?? undefined,
      turnIdTail: tailOf(taskId),
      controller: !controller ? "none" : controller.signal.aborted ? "aborted" : "owned",
      bridge: bridgeOwnerRef.current ? (bridgeOwnerRef.current === owner ? "owned" : "other") : "none"
    });
    if (!controller || controller.signal.aborted) {
      /*
       * 没有任何可中止对象：**不许静默**。
       *
       * 把原因说清楚，同时把界面状态更新到位 —— 否则用户看到的是一个"点了没反应"
       * 的按钮，而它其实根本不该显示成可暂停。
       */
      setProgress(null);
      setPauseRequestState({ phase: "unconfirmed", detail: PAUSE_UNAVAILABLE_REASON });
      recordPauseDiagnostic({
        kind: "pause-unavailable", source, executionId: owner ?? undefined, reasonCode: "no-controller"
      });
      recordPauseDiagnostic({ kind: "pause-requested", source, executionId: owner ?? undefined, outcome: "skipped" });
      return;
    }
    /*
     * 用户真的按了暂停：这一次继续动作到此结束。
     *
     * 只有在这里清空"本次继续已开的段"，才能同时满足两件互相拉扯的事：
     * ① 同一次继续内部的多条分支（接回 running → 取回结果）只落**一段**；
     * ② 用户再次暂停后重新继续，应当**另开一段**，而不是继续往旧段里灌。
     * 若改在收尾（`endActivity`）清空，① 就会断掉 —— 中间那次收尾会把段放走，
     * 后续分支再开一段，一次点击串出两段。
     */
    resumeSegmentRef.current = null;
    pauseRequestedRef.current = controller;
    const pauseGeneration = ++pauseRequestGenerationRef.current;
    if (taskId) {
      setPauseRequestState({ phase: "requesting", detail: "正在请求暂停…" });
    } else {
      setPauseRequestState(null);
    }
    controller.abort();
    if (!taskId) {
      recordPauseDiagnostic({ kind: "pause-request", source, executionId: owner ?? undefined, outcome: "skipped" });
      return;
    }
    void (async () => {
      try {
        const ack = await withPauseTimeout(
          pausePlanningTask(taskId),
          PAUSE_REQUEST_TIMEOUT_MS,
          "暂停请求"
        );
        if (pauseGeneration !== pauseRequestGenerationRef.current) return;
        if (ack.pauseRequested) {
          recordPauseDiagnostic({ kind: "pause-ack", source, executionId: owner ?? undefined, turnIdTail: tailOf(taskId), outcome: "confirmed" });
          setPauseRequestState({
            phase: "acknowledged",
            detail: "本端已停止接收；服务端已接受暂停请求（是否已停下以任务状态为准）。"
          });
          return;
        }
        // `pauseRequested: false` = 服务端此刻没有在跑这条任务（多半已经结束）。
        recordPauseDiagnostic({ kind: "pause-ack", source, executionId: owner ?? undefined, turnIdTail: tailOf(taskId), outcome: "skipped" });
        setPauseRequestState({
          phase: "local-stopped",
          detail: "本端已停止接收；服务端这条任务此刻不在运行（可能已结束），稍后核对即可看到结果。"
        });
      } catch (error) {
        if (pauseGeneration !== pauseRequestGenerationRef.current) return;
        const timedOut = error instanceof PauseTimeoutError;
        recordPauseDiagnostic({
          kind: timedOut ? "pause-timeout" : "pause-failed",
          source,
          executionId: owner ?? undefined,
          turnIdTail: tailOf(taskId),
          outcome: "unconfirmed"
        });
        setPauseRequestState({
          phase: "unconfirmed",
          detail: timedOut
            ? `本端已停止接收，但暂停请求在 ${Math.round(PAUSE_REQUEST_TIMEOUT_MS / 1000)} 秒内没有确认；后台可能仍在运行。`
            : "本端已停止接收，但未能确认后台暂停；请稍后核对原任务状态。"
        });
      }
    })();
  };

  const cancelCurrentTurn = (source: "composer" | "card" = "card") => {
    const controller = controllerRef.current;
    const owner = controllerOwnerOf(controller);
    const taskId = streamCursorRef.current?.turnId ?? turnIdRefForStream.current;
    if (!controller || controller.signal.aborted) {
      return;
    }
    manualStopFlagRef.current = true;
    pendingSupplementRef.current = null;
    resumeSegmentRef.current = null;
    cancelRequestedRef.current = controller;
    const cancelGeneration = ++pauseRequestGenerationRef.current;
    setPauseRequestState(null);
    controller.abort();
    if (!taskId) {
      recordPauseDiagnostic({ kind: "pause-request", source, executionId: owner ?? undefined, outcome: "skipped" });
      return;
    }
    void (async () => {
      try {
        await withPauseTimeout(pausePlanningTask(taskId), PAUSE_REQUEST_TIMEOUT_MS, "取消请求");
        if (cancelGeneration !== pauseRequestGenerationRef.current) return;
        setPauseRequestState(null);
      } catch (error) {
        if (cancelGeneration !== pauseRequestGenerationRef.current) return;
        const timedOut = error instanceof PauseTimeoutError;
        setPauseRequestState({
          phase: "unconfirmed",
          detail: timedOut
            ? `本端已取消，但停止请求在 ${Math.round(PAUSE_REQUEST_TIMEOUT_MS / 1000)} 秒内没有确认；后台可能仍在运行。`
            : "本端已取消，但未能确认后台停止；请稍后留意状态。"
        });
      }
    })();
  };
  const recordPlanningResult = (update: WpsReadonlyTurnProgress) => {
          // Keep the result attached to its producing task, even if planning
          // later fails. Receiving a result never confirms or executes a plan.
          if (update.pythonResult && update.turnId === sdkBridge.binding()?.taskId) {
            const card = update.pythonResult;
            const binding = localResultBindingOf(card);
            const id = `python-result-${update.turnId}-${card.resultRef}`;
            updateMessages((messages) => messages.some((message) => message.id === id)
              ? messages : [...messages, { id, role: "assistant", text: "隔离 Python 分析结果已生成。", createdAt: new Date().toISOString(),
                localResult: card, localResultBinding: binding }]);
          }
  };
  const recordPlanningProgress = (update: WpsReadonlyTurnProgress) => {
    if (!update.turnId) return;
    turnIdRefForStream.current = update.turnId;
    const previous = streamCursorRef.current;
    const sequence = Number.isSafeInteger(update.sequence) && update.sequence! >= 0 ? update.sequence! : 0;
    streamCursorRef.current = { turnId: update.turnId,
      sequence: Math.max(previous?.turnId === update.turnId ? previous.sequence : 0, sequence) };
  };
  const receivedSequence = (turnId: string) => planningReceivedSequence(turnId, [
    { taskId: streamCursorRef.current?.turnId, sequence: streamCursorRef.current?.sequence },
    ...messages.flatMap((message) => [
      { taskId: message.activityLog?.operationId, sequence: message.activityLog?.sequence },
      { taskId: message.planningPause?.turnId, sequence: message.planningPause?.clientLastSequence }
    ])
  ]);
  /**
   * 建卡时用的**授权表序号**。
   *
   * 复核表头指纹时要对着同一批表重新读第 1 行；若不复用建卡时的序号，
   * 用户中途改了勾选，就会拿另一批表的表头去比，判据失去意义。
   */
  const clarificationScopeIndexesRef = useRef<readonly number[]>([]);
  /**
   * 建卡时捕获的**宿主对象身份**（工作簿/工作表对象引用 + 可选稳定 ID + 结构）。
   *
   * 只有它活得过"面板重开"以外的场景：它**不可序列化**，所以既不进
   * localStorage，也不随消息持久化 —— 面板重开后自然为空，待答澄清随之失效。
   * 指纹负责跨会话能证明的部分，它负责"同会话内还是不是那个对象"。
   *
   * 完整路径也在里面，所以这个 ref **只用于内存比对**：不得写进请求、
   * 日志、错误文案或落盘历史。
   */
  const clarificationObjectIdentityRef = useRef<WpsObjectIdentity | null>(null);
  const composerInputRef = useRef<HTMLTextAreaElement | null>(null);
  /**
   * 输入框的「上拉」行为与 Excel 端共用同一份实现（拖动把手调高度、内容变多时
   * 自动长高，长到上限之后**可滚动**）。之前这里靠 CSS 的原生 `resize: vertical`，
   * 在 WPS 的 WebView 里拖不动，超出部分还被继承来的 `overflow-y: hidden` 切掉。
   */
  const { handleProps: composerResizeHandleProps } = useComposerResize({
    inputRef: composerInputRef,
    height: composerHeight,
    setHeight: setComposerHeight,
    value: prompt,
    // 与 styles.css 里 `.wps-chat-shell .composer-box textarea` 的 min-height 对齐。
    minHeight: 56
  });
  const authorizationKey = useMemo(
    () => authorizationKeyOf(selectedSheetIndexes),
    [selectedSheetIndexes]
  );
  /**
   * 「当前文件 + 待授权工作表」的展示文本。
   *
   * 恢复卡必须让用户看清自己**在哪份文件、授权了哪几张表**上继续 ——
   * 光说"重新确认范围"而不把当前范围摆出来，等于让他闭着眼睛签字。
   * 读不到宿主时如实说读不到，不拿旧名字冒充当前状态。
   */
  const currentScopeLabel = useMemo(() => {
    try {
      const metadata = listWpsWorksheets(getWpsApplication());
      const names = metadata.sheets
        .filter((sheet) => selectedSheetIndexes.includes(sheet.index))
        .map((sheet) => sheet.name);
      if (names.length === 0) return "尚未选择工作表";
      return `${metadata.name}：${names.join("、")}`;
    } catch {
      return "无法读取当前工作簿信息";
    }
  }, [authorizationKey, selectedSheetIndexes]);
  const authorizationKeyRef = useRef(authorizationKey);
  const readonlySourceSelection = Boolean(sourceAuthorization.task) || sourceQueryFences.current.size > 0;
  const writeCapability = useMemo(() => {
    // A scope-only query must not probe unrelated cell values for write capability.
    if (readonlySourceSelection) return null;
    try {
      return probeWpsWriteCapabilities(getWpsApplication(), selectedSheetIndexes);
    } catch {
      return null;
    }
  }, [authorizationKey, selectedSheetIndexes, readonlySourceSelection]);
  const canWrite = writeCapability?.writeEnabled === true;
  const developmentWrite = writeCapability?.versionStatus === "development";
  const writeStatusReason = writeCapability?.checks.find((check) => !check.passed)?.detail
    ?? "确认任务时会检查当前工作簿是否满足写入条件";
  const latestActivity = [...messages].reverse().find((message) => message.activityLog)?.activityLog;
  const scrollSignal = [
    chatHistory.activeConversationId,
    messages.length,
    latestActivity?.totalMs ?? 0,
    latestActivity?.steps.length ?? 0,
    latestActivity?.steps.at(-1)?.current ?? "",
    latestActivity?.outcome ?? "",
    progress?.message ?? "",
    writeProgress ?? ""
  ].join(":");
  const {
    containerRef: messageStreamRef,
    awayFromBottom,
    handleScroll: handleMessageStreamScroll,
    scrollToLatest,
    scrollToMessage
  } = useMessageAutoFollow(scrollSignal, chatHistory.activeConversationId);
  const theme = useTheme();
  const worksheetCheckpoint = useWorksheetCheckpoint("wps-et");
  /*
   * 检查点归属用的工作簿身份：与写入账本同一个规范化函数（`wps-path:` 前缀），
   * 这样"刷新后回挂到原消息"和"写入恢复"认的是同一本工作簿。
   * 路径仍保留原始写法，供「备份与恢复」按工作簿查询恢复点。
   */
  const checkpointWorkbookPath = useMemo(() => {
    try { return listWpsWorksheets(getWpsApplication()).fullName || null; } catch { return null; }
  }, [authorizationKey, selectedSheetIndexes]);
  const checkpointWorkbookIdentity = useMemo(
    () => (checkpointWorkbookPath ? wpsWorkbookIdentity(checkpointWorkbookPath) ?? checkpointWorkbookPath : null),
    [checkpointWorkbookPath]
  );
  /*
   * A1-E1 验收入口的绑定目标：交给 `wpsResultRefFaultTarget` 一处构造，
   * 它读的正是桥建绑定时发出去的那一组同源取值（名字 = `Workbook.Name`，
   * 身份 = `wpsWorkbookBridgeIdentity`）。服务端按这三者全等匹配任务，
   * 任何一项自己拼装都会让"点了按钮却没生效"。
   *
   * 依赖**只**是"当前这本工作簿"（`checkpointWorkbookPath` 是它的稳定身份）：
   * 绑定目标与选中表、与授权版本无关 —— 换表不换簿，目标还是同一个；
   * 换簿（含另存为、未保存→保存）才会变。
   *
   * 这个依赖在函数体里**真的参与判断**，不是"缓存失效开关"：读现场的同时核对
   * "读到的仍是面板刚观察过的那本簿吗"。两者不一致（切簿/另存为的中间态）就不给
   * 目标 —— 宁可这一次入口不可用（按钮置灰），也不把另一本簿的名字与身份交给
   * 服务端，让这次启用悄悄绑到别的任务上去。
   */
  const resultRefFaultTargetOfPanel = useMemo(() => {
    try {
      const application = getWpsApplication();
      // 未保存的簿没有路径（`checkpointWorkbookPath` 为 null）：桥那时发的是会话
      // 内令牌，目标照样要能给，所以这里只做"有路径就核对"，不是拿路径当闸门。
      if (checkpointWorkbookPath && (listWpsWorksheets(application).fullName || null) !== checkpointWorkbookPath) {
        return null;
      }
      return wpsResultRefFaultTarget(application);
    } catch {
      // 读不到现场 ⇒ 没有可绑定的目标；`ResultRefFaultControl` 据此禁用启用按钮。
      return null;
    }
  }, [checkpointWorkbookPath]);
  /*
   * 刷新后只查询**当前会话 + 当前工作簿**里已有操作的状态：不重新执行删除，
   * 也不把别的会话/工作簿的删除卡带进聊天流。
   */
  useEffect(() => {
    if (!checkpointWorkbookIdentity) return;
    void worksheetCheckpoint.hydrate({
      conversationId: chatHistory.activeConversationId,
      workbookIdentity: checkpointWorkbookIdentity
    });
  }, [chatHistory.activeConversationId, checkpointWorkbookIdentity]);
  const deletionLive = useRef({ indexes: selectedSheetIndexes, resolve: resolveSelectedSheetIndexes, scopeSource, authorizationRevision, conversationId: chatHistory.activeConversationId });
  deletionLive.current = { indexes: selectedSheetIndexes, resolve: resolveSelectedSheetIndexes, scopeSource, authorizationRevision, conversationId: chatHistory.activeConversationId };
  /**
   * `requestMessageId` = 这次删除所属的那条请求消息。
   *
   * 结果卡只画在它下面；用户中途切换会话时，回执仍然只更新这一条，
   * 不会变成聊天底部的常驻卡。
   */
  async function executeStructuralDeletion(
    plan: AnalysisPlan,
    indexes: readonly number[],
    requestMessageId: string | null
  ) {
    const issued = deletionLive.current;
    if (!checkpointCapabilities.wpsWrite.enabled || wpsApplicationWriteVersionStatus(getWpsApplication()) === "blocked") throw new Error("当前 WPS 版本或写入开关未开放，未删除工作表。");
    if (issued.scopeSource === "folder") throw new Error("工作目录不能使用当前宿主的工作表删除通道。");
    const app = getWpsApplication();
    const before = listWpsWorksheets(app);
    const authorized = before.sheets.filter(sheet => indexes.includes(sheet.index)).map(sheet => sheet.name);
    const issue = worksheetDeletionIssue(plan, authorized, before.sheets.map(sheet => sheet.name));
    if (issue) throw new Error(issue);
    const binding = JSON.stringify({ path: before.fullName, authorized });
    if (!(await targetGuard.check())) throw new TargetConfirmationRequiredError();
    const live = deletionLive.current;
    if (live.scopeSource !== issued.scopeSource || live.authorizationRevision !== issued.authorizationRevision || live.conversationId !== issued.conversationId) throw new Error("授权或会话变化，未删除。");
    const now = listWpsWorksheets(getWpsApplication());
    const currentIndexes = live.resolve?.() ?? live.indexes;
    const current = now.sheets.filter(sheet => currentIndexes.includes(sheet.index)).map(sheet => sheet.name);
    if (binding !== JSON.stringify({ path: now.fullName, authorized: current })) throw new Error("授权或工作簿变化，未删除。");
    if (!now.fullName || !app.Hwnd) throw new Error("当前宿主未提供可验证的原工作簿身份，未删除。");
    const beforeResume = async () => {
      if (!(await targetGuard.check())) throw new TargetConfirmationRequiredError();
      const fresh = deletionLive.current;
      if (fresh.scopeSource !== issued.scopeSource || fresh.authorizationRevision !== issued.authorizationRevision || fresh.conversationId !== issued.conversationId) throw new Error("授权或会话变化，请重新发起；未继续删除。");
      const freshApp = getWpsApplication();
      const freshBook = listWpsWorksheets(freshApp);
      const freshIndexes = fresh.resolve?.() ?? fresh.indexes;
      const freshNames = freshBook.sheets.filter(sheet => freshIndexes.includes(sheet.index)).map(sheet => sheet.name);
      if (freshApp.Hwnd !== app.Hwnd || binding !== JSON.stringify({ path: freshBook.fullName, authorized: freshNames })) throw new Error("授权或工作簿变化，请重新发起；未继续删除。");
    };
    const key = `${issued.conversationId}:${plan.id}`;
    const workbookIdentity = wpsWorkbookIdentity(now.fullName) ?? now.fullName;
    /*
     * 删表成功后按回执核对过的**预期收窄**：把剩余授权范围与目标基线同步过去。
     *
     * 不做这件事，下一轮 `targetGuard.check()` 会把"表少了"读成"用户改了授权"，
     * 弹出「工作表范围发生变化 / 尚未写入」，与刚完成的结果直接冲突。
     * 但"预期"必须被证明：共享层核对同一工作簿身份、回执剩余表与真实目录逐名相同、
     * 删除清单恰好等于授权表差集；随后 `bindVerifiedShrink` 再独立卡一遍"只减不增"。
     * 任何一条不成立就不动基线 —— 守卫仍会照常拦截外部改动与换簿。
     *
     * 为什么没有 `onAuthorizeTarget` 就直接放弃：面板的 `inspect` 读的是受控属性
     * `selectedSheetIndexes`。只推进守卫基线、却不把新范围写回读取方，等于让"基线"
     * 与"读数"从此各说一套 —— 下一轮照样判范围变化。宁可原样保留（用户照常被问一次），
     * 也不做一半的同步。
     */
    const adoptVerifiedShrink = async (): Promise<void> => {
      if (!onAuthorizeTarget) return;
      const receipt = worksheetCheckpoint.receiptForMessage(requestMessageId, issued.conversationId);
      const remaining = listWpsWorksheets(getWpsApplication());
      const shrink = reconcileWorksheetDeletionScope({
        beforeIdentity: workbookIdentity,
        afterIdentity: wpsWorkbookIdentity(remaining.fullName) ?? remaining.fullName ?? null,
        authorizedSheets: current,
        receipt,
        actualSheets: remaining.sheets.map(sheet => sheet.name),
        isSystemSheet: isEBSystemSheet
      });
      if (!shrink.ok) return;
      const nextIndexes = remaining.sheets
        .filter(sheet => shrink.scope.includes(sheet.name)).map(sheet => sheet.index);
      if (nextIndexes.length !== shrink.scope.length) return;
      let rebound = false;
      try {
        rebound = targetGuard.bindVerifiedShrink(await inspectWpsAuthorizedTarget(nextIndexes));
      } catch {
        rebound = false;
      }
      // 基线没推进就不同步宿主范围：两边必须指向同一份"剩下的表"。
      if (rebound) onAuthorizeTarget(nextIndexes);
    };
    const onCompleted = () => adoptVerifiedShrink();
    const succeeded = await worksheetCheckpoint.execute(key, {
      workbookPath: now.fullName, hostWindowId: app.Hwnd, authorizedSheets: current, plan
    }, {
      conversationId: issued.conversationId,
      workbookIdentity,
      requestMessageId,
      beforeResume,
      onCompleted
    });
    if (succeeded) await adoptVerifiedShrink();
    return succeeded ? "completed" : worksheetCheckpoint.waitingForConsent(key) ? "awaiting_input" : "failed";
  }

  /**
   * 原地撤销成功后的**预期目录增加**：把授权与目标基线就地认下来。
   *
   * 撤销把表放回工作簿，目录因此比授权时多几张。不做这件事，下一轮
   * `targetGuard.check()` 会把它读成"范围变了"，弹「尚未写入」——与刚撤销的事实冲突。
   * 放过它同样要证据（共享层 `reconcileWorksheetRestoreScope`）：同簿身份、授权过的表
   * 全在、回执里放回的表真的出现、目录新增只来自这次撤销。授权集合本身不变。
   */
  const adoptVerifiedRestore = async (identity: string | null, restored: readonly string[]): Promise<boolean> => {
    if (!identity || !onAuthorizeTarget) return false;
    const live = deletionLive.current;
    const remaining = listWpsWorksheets(getWpsApplication());
    const authorized = remaining.sheets
      .filter(sheet => (live.resolve?.() ?? live.indexes).includes(sheet.index))
      .map(sheet => sheet.name);
    const check = reconcileWorksheetRestoreScope({
      beforeIdentity: identity,
      afterIdentity: wpsWorkbookIdentity(remaining.fullName) ?? remaining.fullName ?? null,
      authorizedSheets: authorized,
      restoredSheets: restored,
      actualSheets: remaining.sheets.map(sheet => sheet.name),
      isSystemSheet: isEBSystemSheet
    });
    if (!check.ok) return false;
    const nextIndexes = remaining.sheets
      .filter(sheet => check.authorized.includes(sheet.name)).map(sheet => sheet.index);
    if (nextIndexes.length !== check.authorized.length) return false;
    let rebound = false;
    try {
      rebound = targetGuard.bindVerifiedRestore(await inspectWpsAuthorizedTarget(nextIndexes), restored);
    } catch {
      rebound = false;
    }
    // 基线没推进就不同步宿主范围：两边必须指向同一份"授权集合"。
    if (rebound) onAuthorizeTarget(nextIndexes);
    return rebound;
  };

  const baseBusy = worksheetCheckpoint.pending || progress !== null || writeProgress !== null || targetGuard.checking;
  // `busy` = 交互锁定：它多含 `phase === 'reviewing'`（结果已就绪、等用户确认/放弃），
  // 用来防重复执行与操作互斥。**不能**拿它当"EB 正在跑" —— 那会让悬浮标在只等用户
  // 查看结果时也显示三点动画。
  const busy = scopeSelectionPending || baseBusy || resultReviewState.pending || resultReviewState.phase === 'reviewing';
  /*
   * 「实际运行状态」与「交互锁定状态」分开（用户口径）：
   *  - 三点动画：模型请求、执行、回读、生成对比、确认收尾、恢复等**真的在途**；
   *  - 锚图标：只是结果已生成、在等用户查看/确认/放弃。
   *
   * `resultReviewState.pending` 已经覆盖审阅通道自己的每个操作（start / confirm /
   * discard / compare / retryMarkerCleanup / settleExternally，见 `resultReview.ts`
   * 的 `finally { pending:false }`），所以这里**不减** `reviewing`、也不加新条件：
   * 减掉 `reviewing` 就是答案 —— `reviewing` 是"结果在那儿、等人"，不是"还在跑"。
   */
  const running = baseBusy || resultReviewState.pending;
  /*
   * 新一轮一开始就收掉上一次暂停请求的结论：那条小字说的是「上一轮停到哪一步」，
   * 留着它会让人以为**这一轮**也已经停了。
   */
  useEffect(() => {
    if (running) {
      pauseRequestGenerationRef.current += 1;
      setPauseRequestState(null);
    }
  }, [running]);

  const selectedModel = useMemo(
    () => models.find((model) => model.id === effectiveModelId) ?? null,
    [effectiveModelId, models]
  );

  const modelCatalogFailed = catalogStatus === "failed";
  const modelCatalogLoading = catalogStatus === "loading" || catalogStatus === "idle";
  const modelNotConfigured = catalogStatus === "ready" && models.length === 0;
  const composerStatusText = modelCatalogFailed
    ? isRealModelId(modelManagement.selectedModelId)
      ? "等待 Excel Bro 后台"
      : "点击添加模型开始"
    : modelCatalogLoading
      ? "正在读取模型配置"
      : modelNotConfigured
        ? "尚未配置模型"
        : "";

  useEffect(() => {
    let active = true;
    void refreshModelCatalog().then(() => {
      if (!active) return;
    });
    return () => {
      active = false;
      controllerRef.current?.abort();
      planningInspectionRef.current?.abort();
    };
  }, [refreshModelCatalog]);

  useEffect(() => {
    try {
      setUndoRecord(latestWpsUndo(getWpsApplication()));
    } catch {
      setUndoRecord(null);
    }
  }, []);

  /**
   * 本机恢复材料是否可用于这次执行。返回 `null` = 可用/无需材料；否则是给用户的原因。
   *
   * 读取顺序在 `ensureWpsRecoveryMaterial` 里：宿主缓存优先，缺失时从本机数据目录的
   * 恢复包水合。这里只负责把"不可用"的原因原样带到判定里 —— 不能因为读不到材料
   * 就悄悄把结论降级成"可以继续"。
   *
   * `none` 必须与"宿主缓存里没有这条记录"分开说：前者是**这次执行根本没有恢复材料**
   * （宿主缓存与持久恢复包都读不到），后者只是缓存没了、持久包还在。两种情况都还叫
   * "找不到原执行的本机恢复记录"会把一个材料齐全的任务说成材料丢了。
   */
  const recoveryMaterialReason = async (state: WpsExecutionState | null): Promise<string | null> => {
    if (!state) return null;
    try {
      const material = await ensureWpsRecoveryMaterial(getWpsApplication(), state);
      if (material.kind === "unavailable") return material.detail;
      if (material.kind === "none") {
        return "本机没有这次执行的恢复材料（宿主缓存与持久恢复包都读不到），不能精确续跑。";
      }
      return null;
    } catch (error) {
      return error instanceof Error ? error.message : "本机恢复材料不可用。";
    }
  };

  /**
   * 恢复结论的**唯一**计算点：身份、当前现场、本机恢复材料一起判。
   *
   * 挂载、刷新、点击前复核三处必须同源。以前点击前那次另算一套（不看材料），于是
   * 「显示需要重新规划 → 点下去按"可以继续"复核 → 判定不含该动作 → 直接返回」，
   * 用户看到的是按钮点了没反应、界面还停在原地（2026-10-27 真机：持久包过期时如此）。
   * 材料结果因此只在这里取一次，`resumeAvailable` 与 `resumeUnavailableReason` 同出
   * 一次判断 —— 这两者一旦分开写，就会各自代表一种"期限"。
   */
  const wpsRecoveryVerdictFor = async (
    state: WpsExecutionState | null,
    stage: WpsRecoveryDiagnosticStage
  ): Promise<{ identity: WpsIdentityVerdict; verdict: WpsReconcileVerdict }> => {
    const indexes = resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes;
    const currentIdentity = (() => {
      try {
        return wpsWorkbookIdentity(wpsReadWorkbook(getWpsApplication())?.FullName);
      } catch {
        return null;
      }
    })();
    const identity = wpsIdentityVerdict({
      currentIdentity,
      recordedIdentity: state?.workbookIdentity ?? ""
    });
    /*
     * 现场核对的结果带**原因码**（`inspectWpsRecoveryStateDetail`）。结论本身仍是
     * 那四个字符串，判定照旧；原因码只写进 DEV 诊断，用来区分"读不到现场"到底是
     * 授权没解析、身份读不出、还是宿主把值返回成 undefined。
     *
     * 这一层的 `catch` 不再静默：以前它把异常吞成 `"unknown"`，真机上就只剩
     * 「证据不足」四个字。现在只多记一个 `panel_threw`（连同异常 `name`），
     * 结论、按钮集合、授权边界全部不变。
     */
    const inspection = (() => {
      try {
        return state
          ? inspectWpsRecoveryStateDetail(getWpsApplication(), state, indexes)
          : {
              outcome: "unknown" as const,
              code: "state_missing" as const,
              phase: "authorize" as const,
              selectedSheetCount: indexes.length,
              authorizedSheetCount: 0
            };
      } catch (error) {
        return {
          outcome: "unknown" as const,
          code: "panel_threw" as const,
          phase: "authorize" as const,
          selectedSheetCount: indexes.length,
          authorizedSheetCount: 0,
          ...(safeDiagnosticErrorName(error) ? { errorName: safeDiagnosticErrorName(error)! } : {})
        };
      }
    })();
    const materialReason = await recoveryMaterialReason(state);
    const verdict = wpsReconcileVerdict({
      state,
      identityMatch: identity.kind === "match",
      missingAuthorization: (()=>{
        if(!state || state.descriptor.actions.some(a=>!state.authorizedSheetNames.includes(a.sheet)))return [];
        try {const names=authorizeWpsSheets(getWpsApplication(),indexes).sheets.map(s=>s.name);return state.authorizedSheetNames.filter(n=>!names.includes(n));}
        catch{return [];}
      })(),
      targetIdentityFailure: (()=>{if(!state)return null;try {
        assertWpsTargetWorksheets(getWpsApplication(),state.descriptor.targetWorksheetEvidence,state.workbookIdentity,
          state.descriptor.actions.map(a=>a.sheet),state.authorizedSheetNames);return null;
      }catch(error){return error instanceof Error?error.message:"目标工作表身份证据无法核实，已保留现场。";}})(),
      localInspection: [3,4].includes(state?.descriptor.resumeContext?.version ?? 0) && materialReason ? "unknown" : inspection.outcome,
      formatEvidenceIndistinguishable: inspection.code === "format_evidence_indistinguishable",
      calculatedSourceChanged: inspection.code === "calculated_source_changed",
      calculatedSourceUnverifiable: inspection.code === "calculated_source_unverifiable",
      calculatedTargetIndistinguishable: inspection.code === "calculated_target_indistinguishable",
      resumeUnavailableReason: materialReason ??
        wpsResumeUnavailableReason(getWpsApplication(), state, indexes),
      resumeAvailable: materialReason ? false :
        canResumeWpsExecution(getWpsApplication(), state, indexes)
    });
    /*
     * 诊断记录**只在这一个点**写：挂载发现、点选候选、只读重试、已选卡重算、点击动作前复核
     * 五条路都从这里出结论，`stage` 是唯一的区别。字段全是标量（原因码/阶段/计数/ID 尾部），
     * 非 DEV 直接丢弃。它不参与上面的任何判断 —— 记不下来也照样出结论。
     */
    recordWpsRecoveryDiagnostic({
      stage,
      verdict: verdict.kind,
      outcome: inspection.outcome,
      ...(inspection.code ? { code: inspection.code } : {}),
      ...(inspection.phase ? { phase: inspection.phase } : {}),
      operationIdTail: tailOf(state?.operationId ?? null),
      taskIdTail: tailOf(state?.taskId ?? null),
      ...(state && Number.isFinite(state.revision) ? { revision: state.revision } : {}),
      ...(state && Number.isFinite(state.nextActionIndex) ? { nextActionIndex: state.nextActionIndex } : {}),
      ...(state && Number.isFinite(state.totalActions) ? { totalActions: state.totalActions } : {}),
      ...(state && state.inFlightActionIndex != null ? { inFlightActionIndex: state.inFlightActionIndex } : {}),
      ...(inspection.selectedSheetCount != null ? { selectedSheetCount: inspection.selectedSheetCount } : {}),
      ...(inspection.authorizedSheetCount != null ? { authorizedSheetCount: inspection.authorizedSheetCount } : {}),
      ...(inspection.actionIndex != null ? { actionIndex: inspection.actionIndex } : {}),
      ...(inspection.errorName ? { errorName: inspection.errorName } : {})
    });
    return { identity, verdict };
  };

  /**
   * 采纳一条未完成执行：查服务端真实状态，再按**同一份**判定（身份 + 现场 + 材料）出结论。
   *
   * `isCurrent` 是代数闸：身份/范围已经变化时，这次查询的结论一律作废 —— 否则"切到另一个
   * 工作簿"之后迟到的旧响应会把上一个簿的恢复卡画到当前簿上。
   *
   * `source` 记录这张卡是**用户点出来的**还是自动发现给的。它不是装饰：
   * - `selected`：用户已经做过选择，后续自动发现（授权元数据晚到、身份观察、焦点切换）
   *   不许把它改判或换成候选列表 —— 那等于把用户的选择丢掉；
   * - `auto`：自动发现摆出来的卡，命中缓存或更权威的结论时可以替换。
   *
   * 返回值让调用方区分三种结果，**不**把"读不到"折成"没有"：`adopted` 带判定种类，
   * `unavailable` 是状态读不出来，`abandoned` 是这次查询已作废。
   */
  /**
   * 找回"执行完了、审阅没有收尾"的那次执行（2026-11-03）。
   *
   * 缺陷原状：审阅状态只活在 `ResultReview` 的内存里。刷新前端或重开任务窗格之后，
   * `resultReview.start()` 不会再被触发，`wpsRecoverVerdictFor` 又把 `completed`
   * 折成「原任务已完成」——于是待审阅整段消失，而原表停在一个没人收尾的写入现场上。
   *
   * 这里**只核验已有结果**：读账本 → 过共享判据（`reviewRestoreVerdict`）→
   * `adoptCompleted`（这条路径上没有 `prepare`/`execute` 两个回调，**物理上**没有
   * 重跑计划的能力）。判据只认账本里显式的 `review_state`，不由 `status` 反推。
   *
   * 双视图与"颜色标记"在重开后都重建不了（执行前快照与本次标记公式只在本机内存里）：
   * 如实说明，而不是把它们当成"审阅不存在"的理由。
   */
  const restoreWpsResultReview = async (
    state: WpsExecutionState,
    isCurrent: () => boolean
  ): Promise<"restorable" | "blocked" | "abandoned"> => {
    const belongsToCurrentBook = () => isCurrent() &&
      currentWpsWorkbookIdentity(getWpsApplication()) === state.workbookIdentity;
    if (!belongsToCurrentBook()) return "abandoned";
    const reviewing = resultReview.getSnapshot();
    if (reviewing.executionId === state.operationId) {
      if (reviewing.phase === "retained") return "abandoned";
      if (reviewing.phase === "reviewing") return "restorable";
    }
    const application = getWpsApplication();
    const recorded = state.authorizedSheetNames;
    let currentSheets: string[] = [];
    try {
      const indexes = resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes;
      currentSheets = listWpsWorksheets(application).sheets
        .filter((sheet) => indexes.includes(sheet.index))
        .map((sheet) => sheet.name);
    } catch {
      currentSheets = [];
    }
    let materialAvailable = false;
    let materialDetail: string | null = null;
    try {
      const material = await ensureWpsRecoveryMaterial(application, state);
      // `host` = 宿主缓存里还有；`package` = 从持久恢复包水合回来了。两者都算"读得到"。
      materialAvailable = material.kind === "host" || material.kind === "package";
      if (material.kind === "unavailable") materialDetail = material.detail;
      else if (material.kind === "none") {
        materialDetail = "本机没有这次执行的恢复材料（宿主缓存与持久恢复包都读不到），不能按恢复点放弃。";
      }
    } catch (error) {
      materialDetail = error instanceof Error ? error.message : "本机恢复材料不可用。";
    }
    if (!belongsToCurrentBook()) return "abandoned";
    const verdict = reviewRestoreVerdict({
      reviewState: state.review?.state ?? null,
      recordedIdentity: state.workbookIdentity,
      currentIdentity: currentWpsWorkbookIdentity(application),
      recordedSheets: recorded,
      /*
       * 面板还没建立授权（刚挂载）时**不拿空集合去比**：那会把"还没来得及读"误判成
       * "范围变了"。空集合按"未建立"处理，范围仍以账本为准 —— 恢复审阅不往授权里
       * 加任何表，也不会因此扩大原范围。
       */
      currentSheets: currentSheets.length ? currentSheets : recorded,
      status: state.status,
      resultPresent: Boolean(state.result),
      resultVerified: state.result != null && "verified" in state.result && state.result.verified === true,
      materialAvailable
    });
    if (verdict.kind === "settled" || verdict.kind === "legacy_unknown") {
      /*
       * 终态：刷新后不该再出现。老记录（没有审阅列）：**不推成待审阅，也不推成已确认**，
       * 只把不确定性说出来 —— 那两件事都是对用户操作历史的虚构。
       */
      setWpsRecovery(null);
      setWpsDiscoveryFailure(verdict.kind === "legacy_unknown"
        ? "这次执行是本能力上线前记录的，无法判断你是否已经处理过它的结果；不据此重建审阅入口，原表内容保持原样。"
        : null);
      return verdict.kind === "settled" ? "abandoned" : "blocked";
    }
    if (verdict.kind === "blocked") {
      const detail = verdict.blockers.map(reviewBlockerMessage).join(" ");
      setWpsRecovery({
        operationId: state.operationId,
        workbookIdentity: state.workbookIdentity,
        taskId: state.taskId,
        state,
        identity: { kind: "match" },
        verdict: { kind: "blocked", detail: `这次执行还没收尾：${detail}` },
        checking: false,
        acting: false,
        source: "auto"
      });
      setWpsDiscoveryFailure(detail);
      return "blocked";
    }
    /*
     * `WpsBeforeResult` 在这里**只是占位**：`comparisonSheets` 不提供，所以
     * `showBefore` 永远不会被调用（双视图需要执行前快照，重开后就没了）。
     */
    const savedBefore = await loadReviewBefore<WpsBeforeResult>('wps', state.workbookIdentity, state.operationId, recorded);
    if (!belongsToCurrentBook()) return "abandoned";
    const placeholderBefore = { comparisonUnavailable: "重开后没有执行前快照，双视图不可用。" } as unknown as WpsBeforeResult;
    const reviewKey = `restored-review:${state.operationId}`;
    const adoption = resultReview.adoptCompleted(
      reviewKey,
      savedBefore ?? placeholderBefore,
      {
        executionId: state.operationId,
        verified: verdict.canConfirm,
        undoable: verdict.canDiscard,
        record: null
      },
      {
        isCurrent: belongsToCurrentBook,
        // 恢复审阅不重建标记。持久规则需等待同簿同任务的账本终态。
        mark: async () => { throw new Error('恢复审阅不创建新高亮。'); },
        clearMarker: () => Promise.resolve(),
        comparisonSheets: () => savedBefore ? [...new Set(savedBefore.prepared.actions.map(action => action.sheetName))] : [],
        showBefore: (before, _receipt, sheet) => {
          if (!savedBefore) throw new Error("重开后没有执行前快照，双视图不可用；确认与放弃仍可使用。");
          return Promise.resolve(stageWpsBeforeComparison(getWpsApplication(), before, undefined, sheet));
        },
        suspendComparison: async copy => suspendWpsComparison(getWpsApplication(), copy),
        switchComparison: async (copy, sheet) => switchWpsBeforeComparison(getWpsApplication(), copy, sheet),
        loadComparisons: receipt => loadWpsComparisonCopies(getWpsApplication(), state.workbookIdentity, receipt.executionId),
        saveComparisons: (receipt, copies) => saveWpsComparisonCopies(state.workbookIdentity, receipt.executionId, copies),
        comparisonHelp: copy => ({ scope: copy.snapshotScope, layout: copy.comparisonLayoutHelp }),
      comparisonNotice: copy => copy.snapshotNotice ?? null,
        activateComparison: async copy => {
          activateWpsBeforeComparison(getWpsApplication(), copy);
        },
        copyIdentity: copy => `${copy.copyIdentity.fullName ?? ""}:${copy.copyIdentity.name}`,
      closeBefore: async copy => {
          const status = discardWpsNativeComparison(copy);
          return status === 'closed' || status === 'already_closed' ? null : `执行前副本仍保留（${status}），可重试清理。`;
        },
        restore: async receipt => {
          if (!verdict.canDiscard) {
            throw new Error(verdict.limitations.discard ??
              materialDetail ?? "本机没有这次执行的恢复材料，不能放弃变更。");
          }
          if (!(await resultUndoRef.current(receipt.executionId, "discard"))) {
            throw new Error("本次结果未恢复，未声明已放弃。");
          }
        },
        validateResult: async receipt => {
          const inspection = inspectWpsConfirmedResult(getWpsApplication(), receipt.executionId);
          if (inspection.kind === "completed") return;
          if (inspection.kind === "unknown") {
            /*
             * 完整退出 WPS 后，本机那份"每个动作都写完并回读通过"的记录会消失。
             * 这时**不能**凭账本就说"确认"：那等于接受一份无法核实的现场。
             * 如实说明，并指出仍可走的两条路（回到原窗格核对 / 放弃变更）。
             */
            throw new Error(`${inspection.detail}重开 WPS 后本机的核对记录不再保留，这里不自动确认；请核对原表后再决定，或使用放弃变更。`);
          }
          if (inspection.kind === "not_started") {
            throw new Error("核对到目标区域仍是执行前状态，未接受本次结果。");
          }
          if (inspection.kind === 'conflict' && inspection.targets?.length) throw new ReviewTargetConflictError(inspection.targets,inspection.detail);
          throw new Error(inspection.detail);
        },
        retain: receipt => retainExecutionReview('wps', receipt.executionId, currentWpsWorkbookIdentity(getWpsApplication()) ?? ''),
        settle: async (receipt, decision) => {
          await sendExecutionReview("wps", receipt.executionId, decision, state.workbookIdentity);
          await deleteReviewBefore('wps', state.workbookIdentity, receipt.executionId).catch(() => undefined);
        },
        /*
         * 没有重建"保存为工具"资格：那需要原始计划的完整语义，而账本只留了动作
         * 描述（不存单元格值）。宁可不给这个资格，也不拿残缺材料去固化一个工具。
         */
        accepted: () => undefined
      },
      { restored: true, skipMarker: true }
    );
    if (resultReview.getSnapshot().key === reviewKey) {
      reviewMarkerOwner.current = { identity: state.workbookIdentity, executionId: state.operationId };
      setReviewUpdateOnly(Boolean(state.parentOperationId));
    }
    const adopted = await adoption;
    if (!belongsToCurrentBook()) return "abandoned";
    if (!adopted) {
      if (resultReview.getSnapshot().executionId === state.operationId && (resultReview.getSnapshot().conflict || resultReview.getSnapshot().pending)) {
        setWpsRecovery(current=>current?.operationId===state.operationId?null:current);
        return "blocked";
      }
      setWpsDiscoveryFailure(
        "找到了这次执行未处理的审阅，但重建审阅入口没有成功；原表内容保持原样，执行记录仍在。"
      );
      return "blocked";
    }
    setWpsRecovery(null);
    setWpsDiscoveryFailure(verdict.limitations.discard ?? null);
    return "restorable";
  };

  const adoptWpsRecoveryCandidate = async (
    candidate: { operationId: string; taskId?: string },
    isCurrent: () => boolean,
    source: "selected" | "auto",
    readOnlyRecheck = false
  ): Promise<
    | { kind: "adopted"; verdictKind: WpsReconcileVerdict["kind"] }
    | { kind: "unavailable" }
    | { kind: "abandoned" }
  > => {
    const identityBefore = currentWpsWorkbookIdentity(getWpsApplication());
    if (!identityBefore) return { kind: "abandoned" };
    if (!readOnlyRecheck && candidate.taskId) setWpsRecovery({
      operationId: candidate.operationId,
      workbookIdentity: identityBefore,
      taskId: candidate.taskId,
      state: null,
      identity: { kind: "match" },
      verdict: { kind: "insufficient", detail: "正在查询服务端写入现场…" },
      checking: true,
      acting: false,
      source
    });
    if (!readOnlyRecheck) setWpsRecoveryChoices(null);
    let state: WpsExecutionState | null = null;
    let failure: unknown;
    try {
      state = await getWpsExecutionStatus(candidate.operationId);
    } catch (error) {
      failure = error;
    }
    if (!isCurrent() || currentWpsWorkbookIdentity(getWpsApplication()) !== identityBefore) return { kind: "abandoned" };
    if (!state || state.workbookIdentity !== identityBefore || state.operationId !== candidate.operationId ||
        (candidate.taskId && candidate.taskId !== state.taskId)) {
      // 发现说"有"、状态却读不出：不许退化成"没有未完成任务"。
      setWpsRecovery(current => current?.operationId === candidate.operationId && !current.state ? null : current);
      wpsLookup.failed(identityBefore, candidate.operationId, state ? "执行记录与当前工作簿或任务不匹配。" : executionLookupDetail(failure));
      return { kind: "unavailable" };
    }
    wpsLookup.resolved(identityBefore, candidate.operationId);
    setWpsRecoveryChoices(null);
    /*
     * 已完成**不是**"待续写"，但它可能是**待审阅**。
     *
     * 旧实现直接把它交给 `wpsReconcileVerdict`，于是结论是「原任务已完成」、卡片
     * 没有任何按钮 —— 一次还没人收尾的写入就这样在界面上消失了（2026-11-03）。
     * 判据只认账本里显式的 `review_state`，不由 `status` 反推。
     */
    if (state.status === "completed" && reviewNeedsAttention(state.review?.state ?? null)) {
      const restored = await restoreWpsResultReview(state, isCurrent);
      if (restored === "abandoned") return { kind: "abandoned" };
      return { kind: "adopted", verdictKind: restored === "restorable" ? "completed" : "blocked" };
    }
    // 「首次发现」与「点选候选」在这里分开记：两者结论往往不同，混成一个 stage 就没法对照。
    const { identity, verdict } = await wpsRecoveryVerdictFor(state, source === "selected" ? "select" : "discovery");
    if (!isCurrent() || currentWpsWorkbookIdentity(getWpsApplication()) !== identityBefore) return { kind: "abandoned" };
    setWpsRecovery({
      operationId: candidate.operationId,
      workbookIdentity: identityBefore,
      taskId: state.taskId,
      state,
      identity,
      verdict,
      checking: false,
      acting: false,
      source
    });
    setWpsDiscoveryFailure(null);
    return { kind: "adopted", verdictKind: verdict.kind };
  };

  /**
   * 对**用户已选定的那一条**执行重新核验（只读）。
   *
   * 2026-10-28 真机：授权从三张表收回两张后，`discoverWpsRecovery` 里的 `selected`
   * 保护直接 `return`，卡面永远停在按旧授权算出的"需重新规划"。保护的本意是
   * "不许被别的候选改判"，不是"不许对同一条重算结论" —— 于是刷新在这条路径上等于没刷新。
   *
   * 三条边界：
   * - **同一条**：operationId/taskId 取自当前卡，绝不换成浏览器缓存或后端发现的别的候选；
   * - **只读**：只 `GET` 状态 + 本机判定（`wpsRecoveryVerdictFor` 里的现场/材料读取都是只读），
   *   不认领、不补记、不推进 revision、不执行动作、不写单元格；
   * - **不改判据**：结论仍由 `wpsRecoveryVerdictFor` 算（与首次摆卡、点击前复核对源），
   *   这里不新增任何"宽松版本"。
   *
   * 失败与竞态：
   * - 状态读不到时**保留卡片**，只把"暂时读不到"挂出去 —— 清卡等于把用户的入口弄丢；
   * - 核对/续跑已经开始（`recoveryActionLock`）就整轮作罢，由那次操作自己刷新结论；
   * - 代数变了、或卡已经换成另一条，就不写回 —— 迟到响应不许覆盖新现场。
   */
  const reverifySelectedWpsRecovery = async (isCurrent: () => boolean): Promise<void> => {
    const current = wpsRecoveryRef.current;
    if (!current || current.source !== "selected") return;
    if (recoveryActionLock.current) return;
    const operationId = current.operationId;
    const taskId = current.taskId;
    const workbookIdentity = currentWpsWorkbookIdentity(getWpsApplication());
    if (!workbookIdentity || workbookIdentity !== current.workbookIdentity) return;
    let latest: WpsExecutionState | null = null;
    let failure: unknown;
    try {
      latest = await getWpsExecutionStatus(operationId);
    } catch (error) {
      failure = error;
    }
    if (!isCurrent() || currentWpsWorkbookIdentity(getWpsApplication()) !== workbookIdentity) return;
    if (!latest || latest.workbookIdentity !== workbookIdentity || latest.operationId !== operationId || latest.taskId !== taskId) {
      wpsLookup.failed(workbookIdentity, operationId, latest ? "执行记录与当前工作簿或任务不匹配。" : executionLookupDetail(failure));
      return;
    }
    wpsLookup.resolved(workbookIdentity, operationId);
    const { identity: nextIdentity, verdict } = await wpsRecoveryVerdictFor(latest, "reverify");
    if (!isCurrent()) return;
    // 读结论期间用户可能已经点了核对/续跑，或者卡被换成另一条：两种情况都不写回。
    if (recoveryActionLock.current) return;
    setWpsRecovery((previous) =>
      previous && previous.operationId === operationId && previous.taskId === taskId
        ? { ...previous, state: latest, identity: nextIdentity, verdict, checking: false }
        : previous
    );
    setWpsDiscoveryFailure(null);
  };

  /**
   * CAP-03 重新发现未完成执行。
   *
   * 顺序是**缓存优先、后端兜底**：
   *
   * 1. 本地索引还在（**且身份对得上**）就先查它 —— 那只是同一件事的快捷方式，不是权威；
   * 2. 索引不在、或它指向的记录读不到 / 已完成 / **根本没法续跑**，就走**后端发现**（按
   *    当前工作簿稳定身份精确查找）。完整退出 WPS 后浏览器索引消失，走的正是这一步；
   * 3. 多条候选只给选择入口，一条也不自动选；服务不可达就说"暂时读不到"。
   *
   * 全程只读：不 claim、不补记、不推进 revision、不写单元格。
   */
  const discoverWpsRecovery = async (identity: string | null, isCurrent: () => boolean, scanOnly = false): Promise<void> => {
    if (scopeSource !== "workbook" || recoveryActionLock.current) return;
    /*
     * 用户已经点选过一条：那张卡就是用户的决定，自动发现只能"补"，不能改判或退回候选列表。
     *
     * 真机（2026-10-28）：点选之后授权元数据/身份观察又跑了一次发现，缓存里那条无材料的旧
     * 记录把卡换成了"需重新规划"—— 用户选的是在处理的那次，界面给的却是另一次的结论。
     *
     * 但"不许换掉这一条"不等于"不许重新算这一条"：授权范围、授权模式或身份变化后，必须对
     * **同一条**重新读状态、复用同一份判定（`reverifySelectedWpsRecovery`）。否则卡面停在
     * 按旧范围算出的结论上 —— 用户已经改正了授权，界面却还在说上次的阻断理由。
     *
     * 边界：身份**读不出来**（`null`）时既不拦也不重算（读不到 ≠ 换簿，也没有可比的现场）；
     * 身份读得出来且明显是另一个工作簿时才继续往下走（那时卡本身已经过期）。
     */
    const current = scanOnly ? null : wpsRecoveryRef.current;
    if (current?.source === "selected" && identity !== null) {
      if (current.workbookIdentity === identity) {
        await reverifySelectedWpsRecovery(isCurrent);
        return;
      }
    } else if (current?.source === "selected") {
      return;
    }
    const pending = scanOnly ? null : loadPendingWpsExecution();
    /**
     * 缓存路径是否已经摆出一张**还能做事**的卡。
     *
     * 只有"可核对 / 可续跑"算能做事。`completed` 是终态；**`replan` 更不算** ——
     * "这条记录没法继续"不等于"这个工作簿没有在途执行"。把 `replan` 当成能做事，一条
     * 材料早已不存在的旧键就会把后端发现挡在门外，用户于是永远看不到真正待核对的执行
     * （2026-10-28 真机：面板列出三条候选、选中在途那条，卡面却仍是旧记录的"还有 1 个动作没写"）。
     */
    let actionable = false;
    if (pending && identity !== null && pending.workbookIdentity === identity) {
      const adopted = await adoptWpsRecoveryCandidate(
        { operationId: pending.operationId, taskId: pending.taskId },
        isCurrent,
        "auto"
      );
      if (adopted.kind === "abandoned") return;
      actionable = adopted.kind === "adopted" &&
        (adopted.verdictKind === "reconcile" || adopted.verdictKind === "resume");
      if (actionable) return;
    }
    if (identity === null) {
      /*
       * 身份不可读（未保存 / 宿主还没就绪）：**不**用文件名猜，也**不**采纳浏览器索引 ——
       * 那条索引只说明"某个时候在这里写过"，不说明它属于当前这个工作簿。同名异路径的
       * 两个簿正是这样互相串台的。已经摆出来的卡不动（读不到 ≠ 换簿）。
       */
      if (!pending) {
        setWpsRecovery(null);
        setWpsRecoveryChoices(null);
        setWpsDiscoveryFailure(null);
      }
      return;
    }
    const outcome = await discoverWpsPendingExecutions(getWpsApplication());
    if (!isCurrent() || currentWpsWorkbookIdentity(getWpsApplication()) !== identity) return;
    if (outcome.kind === "no_identity") return;
    const keepCurrentCard = () => {
      // 后端这条路没给出更好答案时，已经摆出来的卡**不许**被顺手清掉。
      if (pending?.workbookIdentity === identity || scanOnly) return;
      setWpsRecovery(previous => previous?.workbookIdentity === identity ? null : previous);
      setWpsRecoveryChoices(previous => previous?.workbookIdentity === identity ? null : previous);
    };
    if (outcome.kind === "unavailable") {
      wpsLookup.failed(identity, null, outcome.reason || outcome.detail);
      return;
    }
    const selection = outcome.selection;
    if (selection.kind === "mismatch") {
      wpsLookup.failed(identity, null, selection.detail);
      return;
    }
    wpsLookup.resolved(identity, null);
    if (selection.kind === "none") {
      keepCurrentCard();
      setWpsDiscoveryFailure(null);
      return;
    }
    if (selection.kind === "choose") {
      setWpsRecovery(null);
      setWpsRecoveryChoices({ workbookIdentity: identity, candidates: selection.candidates, truncated: selection.truncated });
      setWpsDiscoveryFailure(null);
      return;
    }
    if (wpsRecoveryRef.current?.operationId === selection.candidate.operationId) {
      // 已经摆着同一条（缓存给的，判定已完成）：不重复查询。
      return;
    }
    await adoptWpsRecoveryCandidate(selection.candidate, isCurrent, "auto", scanOnly);
  };

  function recheckWpsExecutionLookup(operationId: string | null) {
    const identity = currentWpsWorkbookIdentity(getWpsApplication());
    if (busy || scopeSource !== "workbook" || recoveryActionLock.current || !identity || identity !== workbookIdentityKey) return;
    return wpsLookup.recheck(operationId, async () => {
      const generation = ++discoveryGenerationRef.current;
      const isCurrent = () => generation === discoveryGenerationRef.current &&
        currentWpsWorkbookIdentity(getWpsApplication()) === identity;
      if (operationId === null) await discoverWpsRecovery(identity, isCurrent, true);
      else await adoptWpsRecoveryCandidate({ operationId }, isCurrent, "auto", true);
    });
  }

  useEffect(() => {
    /*
     * 触发条件三个，缺一不可：
     *  - `workbookIdentityKey`：挂载、切工作簿、工作簿元数据晚到；
     *  - `authorizationKey` / `scopeMode`：授权范围刷新后重新核对（只重算结论，不写入）；
     *  - `scopeSource`：从工作目录切回工作簿模式。
     *
     * 依赖只有"身份 + 范围"，**不**依赖选表序号的变化本身：同一个序号在另一个工作簿上
     * 指向另一张表，靠序号变化触发会在"换簿但序号相同"时完全不重跑。
     */
    if (scopeSource !== "workbook") return;
    const generation = (discoveryGenerationRef.current += 1);
    const isCurrent = () => generation === discoveryGenerationRef.current;
    void discoverWpsRecovery(workbookIdentityKey, isCurrent);
    return () => {
      // 依赖变化（身份/范围）即作废旧代数，迟到的响应不会再落到界面上。
      discoveryGenerationRef.current += 1;
    };
    // Scope/identity changes only repeat GET + local inspection, never claim/reconcile/write.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookIdentityKey, authorizationKey, scopeMode, scopeSource]);

  /**
   * 工作簿身份观察：界面没有"文档已切换"事件，但**不能**只靠 React 初次挂载查一次。
   *
   * 三个来源合起来覆盖真机上的三种时机：宿主窗口重新获得焦点、窗格从隐藏变可见、
   * 以及身份在挂载之后才可读（`FullName` 晚到，或用户此时才保存工作簿）。间隔读的是
   * `config/capabilities.json` 的限额，不在代码里另写一个数。
   *
   * 只有**值真的变了**才更新状态 ⇒ 不会因为定时器反复触发发现与网络请求。
   */
  useEffect(() => {
    const read = () => {
      const next = currentWpsWorkbookIdentity(getWpsApplication());
      setWorkbookIdentityKey((previous) => (previous === next ? previous : next));
    };
    const timer = window.setInterval(
      read,
      checkpointCapabilities.taskRecovery.workbookIdentityWatchIntervalMs
    );
    window.addEventListener("focus", read);
    document.addEventListener("visibilitychange", read);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener("focus", read);
      document.removeEventListener("visibilitychange", read);
    };
  }, []);

  /**
   * CAP-02 第 5 条：面板刷新后恢复可恢复的规划任务。
   *
   * 与上面 CAP-03 那段是**两条独立通路**，刻意不合并：
   *
   *  - CAP-03 处理的是"**写入**留下了未完成现场"（`pendingWpsExecution` 索引
   *    → 服务端执行账本），它关心单元格有没有被写过；
   *  - 这一段处理的是"**规划**停在等用户决定"（历史里的 `planningPause`
   *    → 服务端规划账本 `turnId`），它**一个单元格都没碰过**。
   *
   * 合并会让"只是规划暂停"也走写入核对，反过来"写入待核对"被当成可续跑的
   * 规划 —— 两类事实混在一张卡上，用户分不清到底写没写。
   *
   * 关键纪律：**重开只核对，不自动续跑**。自动续跑会在用户完全没点过任何
   * 东西的情况下触发一次模型调用；有副作用的事必须由用户点按钮发起。
   */
  useEffect(() => {
    /*
     * 筛选在共享层（`planningPausedEntriesFromHistory`），那是一条确定性规则：
     * 只挑暂停、同 `turnId` 取最后一条。本函数只负责"查回来挂到卡上"。
     */
    const paused = planningPausedEntriesFromHistory(
      messages.filter((message) => !message.planningPause?.resolved ||
        (!!message.planningPause.terminalReason && !message.planningPause.terminalCode)),
      (turnId) => {
        const message = [...messages].reverse().find(
          (item) => item.planningPause?.turnId === turnId
        );
        return message?.planningPause ?? null;
      }
    );
    if (paused.length === 0) return;
    // 最近一条决定活跃暂停；更早的卡只投影服务端已确认的来源失效终态。
    // 失效通知回执丢失后又出现新暂停，不能因此把旧卡永远留在可继续状态。
    const latest = paused[paused.length - 1];
    let active = true;
    const controller = new AbortController();
    setPlanningPauseReload({
      turnId: latest.turnId,
      checking: true,
      blockedReason: null
    });
    void (async () => {
      void Promise.all(paused.slice(0, -1).map(async (entry) => {
        try {
          const inspected = await reinspectWpsPlanningPause(
            {turnId: entry.turnId, pausedAt: entry.payload as never}, controller.signal);
          if (!active || inspected.status.status !== "failed" ||
              inspected.status.error?.code !== "SOURCE_CHANGED") return;
          invalidPlanningTurnsRef.current.add(entry.turnId);
          updateMessages(items => items.map(item => item.planningPause?.turnId === entry.turnId &&
              (!item.planningPause.resolved || !!item.planningPause.terminalReason)
            ? {...item, planningPause:{...item.planningPause, resolved:true, terminalCode:"SOURCE_CHANGED",
                terminalReason:SOURCE_CHANGED_TASK_STOPPED, reason:SOURCE_CHANGED_TASK_STOPPED,
                detail:SOURCE_CHANGED_TASK_STOPPED, canContinue:false, awaitingStatus:false}} : item));
        } catch { /* No receipt means no terminal assertion and no automatic continuation. */ }
      }));
      try {
        const inspected = await reinspectWpsPlanningPause(
          { turnId: latest.turnId, pausedAt: latest.payload as never },
          controller.signal
        );
        if (!active) return;
        /*
         * 只有**服务端确认还能精确续跑**时才把它接成当前活跃暂停。
         *
         * 两个判据必须分开看，不能合并成一个条件：
         *  - `canContinue`：服务端是否放行（允许继续）；
         *  - `action`：放行时走哪条通路。
         *
         * 合并成 `canContinue && action === "continue_checkpoint"` 的话，"
         * 放行但不是精确续跑通路"会掉进 else，被报成"该任务当前不能精确续跑" ——
         * 那是替服务端下一个它没下的结论，面板手里并没有这个证据。
         * 而"不放行"时也不能重建活跃暂停：重建会让卡片重新长出按钮，
         * 按钮点下去服务端会直接拒绝。
         */
        if (inspected.status.status === "failed" && inspected.status.error?.code === "SOURCE_CHANGED") {
          invalidPlanningTurnsRef.current.add(latest.turnId);
          updateMessages(items => items.map(item => item.planningPause?.turnId === latest.turnId
            ? {...item, planningPause:{...item.planningPause, resolved:true, terminalCode:"SOURCE_CHANGED",
                terminalReason:SOURCE_CHANGED_TASK_STOPPED, reason:SOURCE_CHANGED_TASK_STOPPED,
                detail:SOURCE_CHANGED_TASK_STOPPED, canContinue:false, awaitingStatus:false}} : item));
          setPlanningPause(current => current?.turnId === latest.turnId ? null : current);
          setPlanningPauseReload(current => current?.turnId === latest.turnId
            ? {...current,checking:false,blockedReason:SOURCE_CHANGED_TASK_STOPPED,canRecheck:false} : current);
          return;
        }
        if (latest.payload.resolved && latest.payload.terminalReason) {
          // Legacy local rejection has no server receipt. Do not revive it or
          // describe it as a successful continuation while its state is unknown.
          setPlanningPause(current => current?.turnId === latest.turnId ? null : current);
          setPlanningPauseReload(current => current?.turnId === latest.turnId
            ? {...current,checking:false,blockedReason:latest.payload.terminalReason ?? null,canRecheck:false} : current);
          return;
        }
        const canResumeExactly = inspected.view.canContinue === true &&
          inspected.view.action === "continue_checkpoint";
        if (canResumeExactly) {
          setPlanningPause({
            turnId: latest.turnId,
            payload: inspected.payload,
            view: inspected.view,
            // 原需求在历史里没存（暂停卡只留定位与归因），续跑本身也不需要它 ——
            // 继续只带身份与游标。这里如实留空，不编一句"原需求"出来。
            originalPrompt: "",
            sourceMessageId: latest.messageId
          });
          streamCursorRef.current = { turnId: latest.turnId,
            sequence: Number.isSafeInteger(latest.payload.clientLastSequence) && latest.payload.clientLastSequence! >= 0
              ? latest.payload.clientLastSequence! : 0 };
          setPlanningPauseReload({
            turnId: latest.turnId,
            checking: false,
            blockedReason: null
          });
          return;
        }
        setPlanningPause(null);
        pendingInspectionMessageRef.current = latest.messageId;
        setPlanningPauseReload({
          turnId: latest.turnId,
          checking: false,
          /*
           * 不放行时如实转述服务端的拒绝理由；放行但只能重新规划时**不编理由** ——
           * 卡片会落到"已被新的任务取代"之外的中性说明，不冒充服务端的结论。
           */
          blockedReason: inspected.view.canContinue ? null : inspected.view.reason,
          canRecheck: inspected.status.status === "running" ||
            (inspected.status.status === "completed" && latest.payload.awaitingStatus === true)
        });
      } catch {
        // 查不到（服务重启 / 这条任务的服务端记录已不在）时保持"核对中"的
        // 保守结论：既不说"能继续"，也不说"任务没了" —— 没有证据的事不下结论。
        if (!active) return;
        setPlanningPause(null);
        pendingInspectionMessageRef.current = latest.messageId;
        setPlanningPauseReload({
          turnId: latest.turnId,
          checking: false,
          blockedReason: "暂时读不到这条任务的真实进度，请确认本地 AI 服务仍在运行后重试。",
          canRecheck: true
        });
      }
    })();
    return () => {
      active = false;
      controller.abort();
    };
    // 只在挂载时核对一次：`messages` 之后的变化都由常规轮次处理，重跑会
    // 把用户刚刚点出来的活跃暂停又打回"核对中"。
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /**
   * 候选列表里显式选定一条（只读：查状态 + 核对现场，不认领、不写）。
   *
   * 与自动发现共用 `adoptWpsRecoveryCandidate`，所以"选定"和"唯一候选自动摆卡"走的是
   * **同一套**判定 —— 不会出现"手选时宽松一点"的第二套规则。
   */
  const selectWpsRecoveryCandidate = async (candidate: PendingExecutionCandidate, identity: string): Promise<void> => {
    if (busy || recoveryActionLock.current || discoveryBusyRef.current) return;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== identity) return;
    discoveryBusyRef.current = true;
    /*
     * 作废判据只看"工作簿有没有换"，**不**看发现代数。
     *
     * 用代数闸会有一个真实后果：用户点选的那一瞬间如果授权元数据/身份观察正好触发了
     * 另一次发现（代数 +1），这次点击的结论就被判"作废"，界面悄悄退回候选列表 ——
     * 用户看到的就是"点了没反应"。用户显式选择只该被"换了工作簿"作废。
     */
    const isCurrent = () =>
      currentWpsWorkbookIdentity(getWpsApplication()) === identity;
    try {
      await adoptWpsRecoveryCandidate(candidate, isCurrent, "selected");
    } finally {
      discoveryBusyRef.current = false;
    }
  };

  /**
   * 只读重查：重新走一遍"缓存 → 后端发现"。
   *
   * 拿不到服务时**不改口**成"没有未完成任务"：入口按钮旁边那句"暂时读不到"就是它的结论。
   */
  const refreshWpsDiscovery = async (): Promise<void> => {
    if (busy || recoveryActionLock.current || discoveryBusyRef.current) return;
    discoveryBusyRef.current = true;
    const generation = (discoveryGenerationRef.current += 1);
    try {
      await discoverWpsRecovery(
        currentWpsWorkbookIdentity(getWpsApplication()),
        () => generation === discoveryGenerationRef.current
      );
    } finally {
      discoveryBusyRef.current = false;
    }
  };

  /**
   * 重开后重算恢复结论：拿到了新的服务端状态就重新核对一次。
   *
   * 与初始化那次走**同一条** `wpsReconcileVerdict`，不另写一套宽松规则 ——
   * 补记/核对之后再判断"接下来还能做什么"，必须和第一次一样严。
   */  const refreshWpsRecoveryVerdict = async (
    operationId: string,
    taskId: string,
    state: WpsExecutionState | null
  ) => {
    /*
     * 先把本机材料补齐再算结论：完整退出宿主后 `PluginStorage` 可能是空的，
     * 这时必须从**本机后端数据目录的恢复包**水合，否则界面会如实报"找不到原执行的
     * 本机恢复记录"——那正是这次要修的缺陷。水合只读：读不到就带着原因显示，
     * 不因为没有材料就放宽任何判据。
     */
    if(state?.successorOperationId){
      state=await getWpsExecutionContinuation(state.operationId,getWpsExecutionStatus);operationId=state.operationId;taskId=state.taskId;
      const pending=loadPendingWpsExecution();if(pending)savePendingWpsExecution({...pending,operationId,taskId});
    }
    const {identity, verdict} = await wpsRecoveryVerdictFor(state, "recheck");
    /*
     * 来源标记随卡片一起保留：刷新只是把结论算新，不改"这张卡是用户点出来的"这件事 ——
     * 否则刷新一次就等于把用户的选择降级成自动发现，下一次自动发现又能把它改判。
     */
    const previous = wpsRecoveryRef.current;
    const workbookIdentity = currentWpsWorkbookIdentity(getWpsApplication());
    if (!workbookIdentity || state?.workbookIdentity !== workbookIdentity) return;
    setWpsRecovery({
      operationId,
      workbookIdentity,
      taskId,
      state,
      identity,
      verdict,
      checking: false,
      acting: false,
      source: previous?.operationId === operationId ? previous.source : "auto"
    });
  };

  /**
   * CAP-03 恢复动作。
   *
   * 按钮只可能来自 `wpsReconcileActions`（判定给什么才画什么），这里再复核一次
   * 才执行 —— 不画"点了没反应"的按钮，也不拿「重新生成预览」冒充断点续跑：
   * `replan` 走重新读取和规划，使用当前授权，通过校验后执行，再审阅；生成新计划、
   * 新执行身份，与这次未完成的执行不是同一件事。
   */
  const restoreWpsWrittenCopy=async()=>{
    const current=wpsRecoveryRef.current;if(!current||wpsWrittenInspectionLock.current||busy)return;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
    wpsWrittenInspectionLock.current=true;
    let restored=false;
    try{
      const application=getWpsApplication(),state=await getWpsExecutionStatus(current.operationId),indexes=()=>resolveSelectedSheetIndexes?.()??selectedSheetIndexes;
      const checked=await inspectWpsCellCopy(application,state,indexes());
      if(!checked.writtenCount)throw new Error("没有已证明写入的格子。");
      const top=latestWpsUndo(application);if(top&&top.executionId!==state.operationId)throw new Error("其他任务占用恢复栈顶，未恢复。");
      if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
      await claimCellCopyRestore("wps",state.operationId,state.revision);
      const fresh=await getWpsExecutionStatus(state.operationId),again=await inspectWpsCellCopy(application,fresh,indexes());
      if(again.writtenCount!==checked.writtenCount)throw new Error("领取后恢复范围变化，未恢复。");
      const record={...again.record,state:"partial_write_recoverable" as const,actions:again.record.actions.map((a,i)=>({...a,
        appliedRows:i<again.writtenCount?1:0,afterFingerprint:i<again.writtenCount?state.descriptor.actions[i].expectedFingerprint??null:null}))};
      adoptWpsUndoRecord(application,record);
      await undoWpsExecution(application,state.operationId);restored=true;
      await sendExecutionDisposition("wps",state.operationId,"undone");
      clearPendingWpsExecution(state.operationId);setWpsRecovery(null);
      append({role:"system",text:`已恢复本次已证明写入的 ${again.writtenCount} 格；来源保留当前修改，剩余动作没有执行。`});
    }catch(error){setWpsWrittenInspection({operationId:current.operationId,detail:(restored?"主表已恢复，处置记录尚未保存；不会再次恢复单元格。":"")+turnErrorMessage(error)});}
    finally{wpsWrittenInspectionLock.current=false;}
  };

  const continueWpsLatestCopy = async () => {
    const current=wpsRecoveryRef.current;
    if(!current||busy||recoveryActionLock.current)return;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
    recoveryActionLock.current=true;
    try{
      const application=getWpsApplication(),old=await getWpsExecutionStatus(current.operationId);
      let next:WpsExecutionState;
      if(old.successorOperationId)next=await getWpsExecutionStatus(old.successorOperationId);
      else {
        const indexes=resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes;
        const draft=await prepareWpsLatestCopy(application,old,indexes);
        const id=`wps-execution-${crypto.randomUUID()}`;
        const material=buildWpsRecoveryPackage(prepareWpsExecutionRecord(application,draft.prepared,id,old.taskId));
        if(!material)throw new Error("后继恢复材料无法完整保存，没有交接或写入。");
        if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
        next=await continueWpsCellCopy(old.operationId,old.revision,{operationId:id,descriptor:wpsRecoveryDescriptor(draft.prepared),
          authorizedSheetNames:old.authorizedSheetNames,workbookIdentity:old.workbookIdentity,taskId:old.taskId},JSON.stringify(material),draft.noWrite);
        if(next.ownerToken && next.status==="running")next=await suspendWpsExecution(next.operationId,{expectedRevision:next.revision,ownerToken:next.ownerToken,
          code:"COPY_LATEST_READY",message:"原任务已交接，最新数据更新待执行。"});
      }
      const cachedPending=loadPendingWpsExecution();
      const pending=cachedPending?.operationId===old.operationId?cachedPending:null;
      savePendingWpsExecution({schemaVersion:1,operationId:next.operationId,taskId:old.taskId,workbookIdentity:next.workbookIdentity,
        conversationId:next.taskOrigin?.conversationId ?? pending?.conversationId ?? chatHistory.activeConversationId,activityMessageId:next.taskOrigin?.messageId ?? pending?.activityMessageId ?? `activity-${next.operationId}`,createdAt:new Date().toISOString()});
      if(next.status==="completed"&&!next.review?.state){clearPendingWpsExecution(next.operationId);setWpsRecovery(null);append({role:"system",text:"全部目标已符合最新数据；本次零写入，原执行已关联后继记录。"});return;}
      const {identity,verdict}=await wpsRecoveryVerdictFor(next,"recheck");
      const entry={...current,operationId:next.operationId,workbookIdentity:next.workbookIdentity,
        taskId:next.taskId,state:next,identity,verdict,acting:false,checking:false};
      setWpsRecovery(entry);
      recoveryActionLock.current=false;
      await runWpsRecoveryAction("resume",entry);
    }catch(error){if(error instanceof CopyAuthorizationMissing)onOpenScope?.();setWpsWrittenInspection({operationId:current.operationId,detail:turnErrorMessage(error)});}
    finally{recoveryActionLock.current=false;}
  };

  const inspectWpsWrittenPart = async () => {
    const current=wpsRecoveryRef.current;
    if(!current || wpsWrittenInspectionLock.current)return;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
    wpsWrittenInspectionLock.current=true;
    try {
      const state=await getWpsExecutionStatus(current.operationId);
      if(state.successorOperationId || state.disposition?.undoneAt || state.disposition?.abandonedAt)throw new Error("原执行已交接或已有处置，未核对旧任务。");
      const material=await ensureWpsRecoveryMaterial(getWpsApplication(),state);
      if(material.kind==="none" || material.kind==="unavailable")throw new Error(material.kind==="unavailable"?material.detail:"缺少本次执行的恢复材料，未核对恢复范围。");
      const inspection=inspectWpsRecoveryStateDetail(getWpsApplication(),state,resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes,"inspect-written");
      if(inspection.outcome==="unknown"||inspection.outcome==="conflict")throw new Error(`第 ${(inspection.actionIndex ?? state.nextActionIndex)+1} 步无法安全核实（${inspection.code}）；未撤销任何格。`);
      const count=state.nextActionIndex+(state.inFlightActionIndex!=null&&inspection.outcome==="completed"?1:0);
      const cells=state.descriptor.actions.slice(0,count).map(a=>`${a.sheet}!${a.range}`);
      setWpsWrittenInspection({operationId:state.operationId,canUndo:count>0,detail:`只读核对：可证明已写 ${count} 步（${cells.join("、")||"无"}）；未补记、未推进游标、未恢复单元格。撤销仍须独立取得恢复执行权并复核现场。`});
    }catch(error){setWpsWrittenInspection({operationId:current.operationId,detail:error instanceof Error?error.message:String(error)});}
    finally {wpsWrittenInspectionLock.current=false;}
  };
  const refreshWpsRecovery = async () => {
    const current = wpsRecovery;
    if (!current || busy || current.acting || current.checking || recoveryActionLock.current) return;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== current.workbookIdentity) return;
    recoveryActionLock.current = true;
    setWpsRecovery({ ...current, acting: true });
    try {
      await refreshWpsRecoveryVerdict(current.operationId, current.taskId,
        await getWpsExecutionStatus(current.operationId));
    } catch (error) {
      append({ role: "system", text: `恢复状态查询失败；未进行写入。${turnErrorMessage(error)}` });
      setWpsRecovery((previous) => previous ? { ...previous, acting: false } : previous);
    } finally { recoveryActionLock.current = false; }
  };

  /**
   * 恢复动作把某次执行推到终态之后，收尾**它自己那张**计划卡。
   *
   * 为什么必须有这一步：计划卡是"待执行"的现场。执行在第二步中断时它被刻意留着
   * （用户还要靠它看计划、决定撤销还是重来）。但续跑 / 补记 / 核对最后一步一旦
   * 真的把这次执行做完，它就不再是"待执行"了；不收尾，`pendingPlan` 会一直非空，
   * 新任务永远被"请先确认或取消当前写入计划，再开始新的任务。"挡住。
   * 用户当时是点「＋ → 放弃计划并新建」绕过去的 —— 那是绕行，不是修复。
   *
   * 归属必须**两侧都对上**才动手（判据在 `@excel-bro/core` 的 `planSettlesExecution`）：
   * - 绑定里的 `operationId` 必须就是这次执行的；
   * - 当前 `pendingPlan` 必须还是**同一个计划对象**（按引用比），消息 id 也要一致。
   * 任一侧对不上就什么都不做 —— 宁可让用户手动处理，也不清掉别人的计划：
   * 用户可能已经重新规划、拿到了另一份预览。
   *
   * 只做"这份计划不再是待执行"这件事：标预览已执行、留住计划摘要供事后复核、
   * 把任务恢复记录置成不可续跑。**不重放任何动作、不加执行前确认按钮。**
   */
  const settleRecoveredPlan = (operationId: string): boolean => {
    const binding = pendingPlanExecutionRef.current;
    if (!planSettlesExecution({
      binding,
      pendingPlan: resultFacts.current.pendingPlan,
      pendingPlanMessageId: resultFacts.current.pendingPlanMessageId,
      operationId
    })) return false;
    // 判据已确认归属，这里 `binding` 一定非空。
    const owned = binding!;
    pendingPlanExecutionRef.current = null;
    advanceTaskResume(owned.messageId, taskResumePatchForEvidence({
      kind: "completed",
      executionId: operationId
    }));
    if (owned.messageId) {
      setExecutedPlan({ messageId: owned.messageId, plan: owned.plan, revised: owned.revised });
      // Persist the original message's execution binding for the shared current
      // outcome projection; do not infer it from another task's review state.
      updateMessages(previous=>previous.map(message=>message.id===owned.messageId
        ? {...message,changeReviewExecutionId:operationId}:message));
    }
    markPlanPreview("executed", owned.messageId);
    setPendingPlan(null);
    setPendingPlanMessageId(null);
    return true;
  };

  const runWpsRecoveryAction = async (action: WpsReconcileAction, override?:NonNullable<typeof wpsRecovery>) => {
    let current = override ?? wpsRecovery;
    if (!current || current.checking || current.acting || busy || !current.state || recoveryActionLock.current) return;
    const workbookIdentity = current.state.workbookIdentity;
    if (currentWpsWorkbookIdentity(getWpsApplication()) !== workbookIdentity) return;
    if (action === "replan" && !recoveryScopeConfirmed) return;
    if (!wpsReconcileActions(current.verdict).includes(action)) return;
    const operationId = current.operationId;
    let revision = current.state.revision;
    recoveryActionLock.current = true;
    try {
      // Lock before the first await: two clicks can otherwise pass the same render's guard.
      if (action !== "dismiss" && !(await targetGuard.check())) return;
      if (currentWpsWorkbookIdentity(getWpsApplication()) !== workbookIdentity) return;
      setWpsRecovery({ ...current, acting: true });
      if (action === "dismiss") {
        /*
         * 「清除恢复提示」的语义刻意很小：只记下"这条提示用户已看过"。
         *
         * - 不许伪造账本完成、不许删恢复材料、不许改动作进度（那会毁掉下一次续跑的依据）；
         * - 但要写服务端处置元数据，否则后端发现会在每次重开时把同一条提示重新摆出来；
         * - 写不进去就如实说"只清掉了本窗口的提示"，不假装已经处置成功。
         */
        const recorded = await dismissWpsExecutionDiscovery(operationId)
          .then(() => true)
          .catch(() => false);
        clearPendingWpsExecution(operationId);
        setWpsRecovery(null);
        setWpsRecoveryChoices((previous) =>
          previous
            ? { ...previous, candidates: previous.candidates.filter((item) => item.operationId !== operationId) }
            : previous
        );
        if (!recorded) {
          append({
            role: "system",
            text:
              "这次只清掉了本窗口的提示：没能把「已核对」记到服务端，重新打开窗格后这条提示可能再次出现。" +
              "原表与执行记录未改动。"
          });
        }
        return;
      }
      // A displayed badge is not authority. Requery AND reread on each click.
      const fresh = await getWpsExecutionStatus(operationId);
      if (fresh.operationId !== operationId || fresh.workbookIdentity !== workbookIdentity ||
          currentWpsWorkbookIdentity(getWpsApplication()) !== workbookIdentity) return;
      /*
       * 复核必须与显示结论**同源**（身份 + 现场 + 本机材料）。这一处以前自己算了一份
       * 不含材料的样子，于是"材料已过期 ⇒ 界面说需要重新规划"点下去会被判成"可以继续"，
       * 判定不含该动作就直接 return —— 按钮看似失效，界面也没换说法。
       */
      const {identity, verdict} = await wpsRecoveryVerdictFor(fresh, "pre-action");
      if (currentWpsWorkbookIdentity(getWpsApplication()) !== workbookIdentity) return;
      if (!wpsReconcileActions(verdict).includes(action)) {
        await refreshWpsRecoveryVerdict(operationId, current.taskId, fresh);
        return;
      }
      current = { ...current, state: fresh, identity, verdict };
      revision = fresh.revision;
      /*
       * 补记完成：服务端已把全部动作记为"回读一致后完成"，缺的只是最终回执。
       * 这里**一次宿主写入都不做** —— 先领取执行权（旧 token 同时作废），
       * 再用新 revision + 新 token 提交完成回执。领取失败就不碰账本。
       */
      const completedRecord = action === "backfill" ? wpsUndoRecordFor(getWpsApplication(), operationId) : null;
      if (action === "resume" || (action === "backfill" && completedRecord?.state === "verified" &&
          completedRecord.actions.every(item => item.type === "writeValues" ||
            (item.type==="setNumberFormat" && completedRecord.resume?.context.version===3)))) {
        const application = getWpsApplication();
        const indexes = () => resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes;
        const {prepared, record: prior} = action === "resume"
          ? prepareWpsResume(application, fresh, indexes()) : prepareWpsCompletedReview(application, fresh, indexes());
        const revisionAtStart = authorizationRevision;
        const isCurrent = () => resultFacts.current.authorizationRevision === revisionAtStart &&
          String(wpsReadWorkbook(getWpsApplication())?.FullName ?? "") === prepared.authorization.workbookFullName;
        let formula: string | null = null;
        releaseWpsReviewTarget();
        setReviewUpdateOnly(Boolean(fresh.parentOperationId));
        setResultTitle(prepared.plan.title);
        await resultReview.start(`resume:${operationId}:${fresh.revision}`, {
          isCurrent,
          prepare: async () => ({prepared, workbookFullName: prepared.authorization.workbookFullName!,
            values: prior.actions.map(a => ({values: a.beforeValues, formulas: a.beforeFormulas, valuesCaptured: true})),
            formats: prior.actions.map(a => a.type==="setNumberFormat"?a.beforeFormatSnapshot:undefined)}),
          execute: async () => {
            let record = prior;
            wpsReviewExecutionOperationIdRef.current = {
              key: `resume:${operationId}:${fresh.revision}`, operationId
            };
            if (action === "resume") {
              record = await resumeWpsExecution(application, fresh, indexes, update => { setHostStage(update.stage); setWriteProgress(update.message); });
            } else {
              const claimed = await claimWpsExecutionResume(operationId, fresh.revision);
              if (!claimed.ownerToken) throw new Error("没有取得补记执行权。");
              try {
                if (!isCurrent() || claimed.operationId !== operationId || claimed.taskId !== fresh.taskId) throw new Error("补记时任务或授权身份已变化。");
                prepareWpsCompletedReview(application, claimed, indexes());
                await finishWpsExecution(operationId, {expectedRevision: claimed.revision,
                  ownerToken: claimed.ownerToken, result: {backfilled: true, actionCount: claimed.totalActions}});
              } catch (error) {
                try { await suspendWpsExecution(operationId, {expectedRevision: claimed.revision,
                  ownerToken: claimed.ownerToken, code: "WPS_BACKFILL_FAILED", message: "补记未完成，请重新核对。"}); } catch { /* retain discovery */ }
                throw error;
              }
            }
            setHostStage(null);
      setWriteProgress(null);
            const reviewIdentity = wpsWorkbookIdentity(prepared.authorization.workbookFullName);
            if (reviewIdentity) reviewMarkerOwner.current = { identity: reviewIdentity, executionId: record.executionId };
            setUndoRecord(record);
            clearPendingWpsExecution(operationId);
            setWpsRecovery(null);
            // 这次执行到这里是真做完了：它自己的计划卡不再是"待执行"。
            settleRecoveredPlan(operationId);
            append({role: "system", text: action === "resume" ? "已按原执行身份续跑剩余动作并回读验证，已完成动作未重复写入。请审阅主表结果。" : "已补记完成回执，未重写原表。请审阅主表结果。"});
            return {record, executionId: record.executionId, verified: true, undoable: true};
          },
          // 公式在第一次 Add 之前就到手：标记部分失败时双视图仍能按它清本次残留。
          mark: async receipt => {
            return markWpsResult(application, prepared, value => { formula = value; }, receipt.executionId);
          },
          clearMarker: async marks => { clearWpsResultMarks(application, marks); },
          comparisonSheets: before => [...new Set(before.prepared.actions.map(action => action.sheetName))],
      showBefore: async (before, _receipt, sheet) => {
        if (nativeSessionContext(prepared)) {
          const staged=await showNativeComparison(getWpsApplication(),before);
          bindWpsReviewTarget({original:staged.original,
            originalIdentity:identityOf(staged.original)!,
            copyIdentity:{name:staged.copyIdentity.name,fullName:String(staged.copyIdentity.fullName??''),path:staged.copyIdentity.path},
            writeSheet:staged.writeSheet,copySheets:prepared.actions.map(action=>({index:action.sheetIndex,name:action.sheetName}))});
          return staged;
        }
            const staged = stageWpsBeforeComparison(application, before, formula ?? undefined, sheet);
            bindWpsReviewTarget({original: staged.original,
              originalIdentity: identityOf(staged.original) ?? {name: staged.plan.authorization.workbookName,
                fullName: String(staged.plan.authorization.workbookFullName ?? ""), path: staged.plan.authorization.workbookPath ?? null},
              copyIdentity: {name: staged.copyIdentity.name, fullName: String(staged.copyIdentity.fullName ?? ""), path: staged.copyIdentity.path ?? null},
              writeSheet: {index: staged.writeSheet.index, name: staged.writeSheet.name}});
            return staged;
          },
          suspendComparison: async copy => suspendWpsComparison(getWpsApplication(), copy),
          switchComparison: async (copy, sheet) => switchWpsBeforeComparison(getWpsApplication(), copy, sheet),
          saveComparisons: (receipt, copies) => saveWpsComparisonCopies(currentWpsWorkbookIdentity(getWpsApplication()) ?? '', receipt.executionId, copies),
          activateComparison: async copy => {
        activateWpsBeforeComparison(getWpsApplication(), copy);
      },
      comparisonHelp: copy => ({ scope: copy.snapshotScope, layout: copy.comparisonLayoutHelp }),
      comparisonNotice: copy => {
            const marks = copy.reviewMarks;
            if (!marks || marks.unconfirmed === 0) return copy.snapshotNotice ?? null;
            return [copy.snapshotNotice, `执行前副本的审阅标记未能核实清理（${marks.unconfirmed} 处区域，可能读不到或删不掉）；两张表可能显示相同底色，请以原表与回读结果为准。`].filter(Boolean).join(' ');
          },
          copyIdentity: copy => `${copy.copyIdentity.fullName ?? ""}:${copy.copyIdentity.name}`,
      closeBefore: async copy => {
            const outcome = discardWpsNativeComparison(copy);
            if (outcome === "closed" || outcome === "already_closed") { releaseWpsReviewTarget(); return null; }
            return `执行前副本仍保留（${outcome}），可重试清理。`;
          },
          restore: async receipt => {
            if (!await resultUndoRef.current(receipt.executionId, "discard")) throw new Error("恢复未完成，未声明已放弃。");
          },
          validateResult: async receipt => {
            const inspection = inspectWpsConfirmedResult(application, receipt.executionId);
            if (inspection.kind === 'conflict' && inspection.targets?.length) throw new ReviewTargetConflictError(inspection.targets,inspection.detail);
            if (inspection.kind !== 'completed') throw new Error(inspection.kind === 'not_started'
              ? '核对到目标区域仍是执行前状态，未接受本次结果。'
              : inspection.detail);
          },
          retain: receipt => retainExecutionReview('wps',receipt.executionId,currentWpsWorkbookIdentity(getWpsApplication()) ?? ''),
          accepted: receipt => { verifiedPlanForSaveRef.current = {plan: prepared.plan,
            sourceSheetNames: prepared.authorization.sheets.map(sheet => sheet.name), executionId: receipt.executionId}; }
        });
        setHostStage(null);
      setWriteProgress(null);
        // ResultReview captures errors in its notice; retain recovery discovery and allow a fresh inspection.
        setWpsRecovery(previous => previous ? {...previous, acting: false} : previous);
        if (resultReview.getSnapshot().phase !== "reviewing") {
          await refreshWpsRecoveryVerdict(operationId, fresh.taskId, await getWpsExecutionStatus(operationId));
        }
        return;
      }
      if (action === "backfill") {
        const claimed = await claimWpsExecutionResume(operationId, revision);
        if (!claimed.ownerToken) {
          append({
            role: "system",
            text: "服务端没有授予补记这次执行的权限，账本未改动；请重开面板后重新核对。"
          });
          await refreshWpsRecoveryVerdict(operationId, current.taskId, claimed);
          return;
        }
        if (inspectWpsRecoveryState(getWpsApplication(), fresh,
          resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes) !== "completed") {
          await suspendWpsExecution(operationId, { expectedRevision: claimed.revision,
            ownerToken: claimed.ownerToken, code: "WPS_RECOVERY_CONFLICT", message: "领取后现场变化。" });
          throw new Error("领取执行权后现场发生变化，未补记完成。");
        }
        const finished = await finishWpsExecution(operationId, {
          expectedRevision: claimed.revision,
          ownerToken: claimed.ownerToken,
          result: { backfilled: true, actionCount: claimed.totalActions }
        });
        clearPendingWpsExecution(operationId);
        setWpsRecovery(null);
        settleRecoveredPlan(operationId);
        append({
          role: "system",
          text:
            `已补记这次写入的完成回执（${finished.totalActions} 个动作）。` +
            "补记只改账本状态，原表未再做任何写入。"
        });
        return;
      }
      /*
       * 核对在途动作：结论来自授权目标的实际回读（`inspectWpsRecoveryState`），
       * 只有当现场与写后一致 / 仍是写前这两类**正面证据**时才提交。
       * 冲突与未知在判定层就已经拦下，这里不再补送任何回执。
       */
      if (action === "reconcile") {
        if (current.verdict.kind !== "reconcile") return;
        if(inspectWpsRecoveryState(getWpsApplication(),fresh,resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes) !==
          (current.verdict.outcome === "applied" ? "completed" : "not_started")) throw new Error("补记前目标身份、来源或授权已变化，未推进游标。");
        const descriptor = fresh.descriptor.actions[current.verdict.actionIndex];
        let afterFingerprint = descriptor.expectedFingerprint;
        if ([3,4].includes(fresh.descriptor.resumeContext?.version ?? 0)) {
          const live = inspectWpsRecoveryStateDetail(getWpsApplication(), fresh,
            resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes);
          const applied = current.verdict.outcome === "applied";
          if (live.outcome !== (applied ? "completed" : "not_started") || (applied && !live.observedAfterFingerprint)) {
            throw new Error("补记前的来源、目标或授权无法核实，请重新核对。");
          }
          if (applied) afterFingerprint = live.observedAfterFingerprint!;
        }
        const reconciled = await reconcileWpsActionReceipt(operationId, {
          expectedRevision: revision,
          actionIndex: current.verdict.actionIndex,
          outcome: current.verdict.outcome,
          ...(current.verdict.outcome === "applied" ? { checkpoint: {
            sheetName: fresh.descriptor.actions[current.verdict.actionIndex].sheet,
            range: fresh.descriptor.actions[current.verdict.actionIndex].range,
            type: fresh.descriptor.actions[current.verdict.actionIndex].type,
            beforeFingerprint: fresh.descriptor.actions[current.verdict.actionIndex].previewFingerprint,
            afterFingerprint
          }} : {})
        });
        // A final action receipt was lost: finish the ledger with the newly
        // granted token, never replay any host action.
        if (current.verdict.outcome === "applied" && reconciled.nextActionIndex === reconciled.totalActions &&
            reconciled.ownerToken && inspectWpsRecoveryState(getWpsApplication(), reconciled,
              resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes) === "completed") {
          await finishWpsExecution(operationId, { expectedRevision: reconciled.revision,
            ownerToken: reconciled.ownerToken, result: { backfilled: true, actionCount: reconciled.totalActions } });
          clearPendingWpsExecution(operationId);
          setWpsRecovery(null);
          settleRecoveredPlan(operationId);
          append({ role: "system", text: "已核对最后一个动作并补记完成；原表未重复写入。" });
          return;
        }
        if (reconciled.ownerToken) await suspendWpsExecution(operationId, {
          expectedRevision: reconciled.revision, ownerToken: reconciled.ownerToken,
          code: "WPS_RECOVERY_RECHECK_REQUIRED", message: "核对完成，剩余动作等待来源与本机材料复核。"
        });
        const suspended = await getWpsExecutionStatus(operationId);
        await refreshWpsRecoveryVerdict(operationId, current.taskId, suspended);
        append({
          role: "system",
          text:
            current.verdict.outcome === "applied"
              ? `已把第 ${current.verdict.actionIndex + 1} 个动作补记为已写入（现场与写后一致），未重复写入。`
              : `已把第 ${current.verdict.actionIndex + 1} 个动作补记为未写入（现场仍是写前）。`
        });
        return;
      }
      /*
       * 本机材料不满足续跑条件时，重新读取并规划，生成新的执行身份。
       * 新计划仍先执行后审阅，不能把它称为原动作的精确续跑。
       */
      const taskId = current.taskId;
      const record = messages
        .map((message) => (message.taskResume ? sanitizeTaskResumeRecord(message.taskResume) : null))
        .find((item) => item?.taskId === taskId);
      append({
        role: "system",
        text:
          "这次写入还有未完成的动作，本机材料不满足精确续跑条件。" +
          "下面按原需求重新读取和规划，在当前授权范围内通过校验后执行，再审阅结果；" +
          "不是从上次进度接着写。"
      });
      if (!record) {
        append({
          role: "system",
          text: "没有找到这次任务的原始需求记录，请重新输入需求，通过校验后执行，再审阅结果。"
        });
        return;
      }
      // Fence the previous owner before generating a NEW preview. This does not
      // resume its plan, and no cells are written by this recovery handler.
      const claimed = await claimWpsExecutionResume(operationId, revision);
      if (!claimed.ownerToken) throw new Error("未取得旧执行的处置权，不能重新规划。");
      await suspendWpsExecution(operationId, {
        expectedRevision: claimed.revision, ownerToken: claimed.ownerToken,
        code: "WPS_REPLAN_REQUESTED", message: "用户选择重新读取并规划。"
      });
      // 沿用原 taskId 与已确认信息：重新规划仍是同一件事，用户不必重答。
      resumeCarryRef.current = {
        taskId: record.taskId,
        confirmations: record.confirmations
      };
      await runTurn(resumePrompt(record), { showUser: false });
      // Keep the durable discovery index until a new preview is confirmed or the
      // user explicitly dismisses it; a failed planner must not erase evidence.
      // A newly registered execution supersedes discovery of the old attempt.
      // Do not revive its card after the new plan has already executed/reached review.
      if (loadPendingWpsExecution()?.operationId === operationId) {
        const state = await getWpsExecutionStatus(operationId);
        if (loadPendingWpsExecution()?.operationId === operationId)
          await refreshWpsRecoveryVerdict(operationId, current.taskId, state);
      } else {
        setWpsRecovery(previous => previous?.operationId === operationId ? null : previous);
      }
    } catch (error) {
      append({
        role: "system",
        text: `恢复动作没有完成；请核对执行记录与原表现场，不会自动重试。${turnErrorMessage(error)}`
      });
      setWpsRecovery((previous) =>
        previous && previous.operationId === operationId
          ? { ...previous, acting: false }
          : previous
      );
    } finally {
      recoveryActionLock.current = false;
    }
  };

  useEffect(() => {
    /*
     * 授权版本只认**已提交**的范围。WpsProbePanel 里勾选只改草稿，
     * 直到用户点「确认范围」才把新的已提交范围传下来 —— 所以"取消勾选又选回来"
     * 不会疯狂递增版本，也不会顺手作废用户正要回答的那张澄清卡。
     */
    const nextKey = authorizationKeyOf(selectedSheetIndexes);
    if (authorizationRevisionBaseRef.current !== nextKey) {
      authorizationRevisionBaseRef.current = nextKey;
      setAuthorizationRevision((current) => current + 1);
    }
  }, [selectedSheetIndexes]);

  useEffect(() => {
    if (authorizationKeyRef.current === authorizationKey) return;
    authorizationKeyRef.current = authorizationKey;
    setPendingPlan(null);
    setPendingPlanMessageId(null);
    setChatHistory((current) => ({
      ...current,
      conversations: current.conversations.map((conversation) =>
        conversation.id === current.activeConversationId
          ? { ...conversation, messages: invalidatePendingClarifications(conversation.messages) }
          : conversation
      )
    }));
    setClarification(null);
  }, [authorizationKey]);

  // 目录成功加载后才迁移旧记录：本机存过已被移除的 local、或指向已删除连接的
  // 选择，会在这里被换成当前有效模型；目录读取失败时不迁移，以免依据空列表
  // 删掉仍然有效的选择。
  useEffect(() => {
    if (catalogStatus !== "ready") return;
    modelManagement.migrateModelSelection({
      modelOptions: models,
      defaultModelId
    });
  }, [
    catalogStatus,
    models,
    defaultModelId,
    modelManagement.migrateModelSelection
  ]);

  useEffect(() => {
    if (!newConversationNotice) return;
    const timer = window.setTimeout(() => setNewConversationNotice(null), 1500);
    return () => window.clearTimeout(timer);
  }, [newConversationNotice]);

  useEffect(() => {
    if (!copiedMessageId && !copyError) return;
    const timer = window.setTimeout(() => {
      setCopiedMessageId(null);
      setCopyError(false);
    }, 1600);
    return () => window.clearTimeout(timer);
  }, [copiedMessageId, copyError]);

  /**
   * 落盘失败提示的展示状态。与 Excel 端一致：失败时明确告知用户，不静默降级。
   *
   * 用 state 而不是直接 append 系统消息，理由有两条：
   * 1. 落盘失败本身也是"这条历史不会被保留"，把它写进历史会在下一次落盘时
   *    又被写丢，自相矛盾；提示应当独立于可持久化的内容存在。
   * 2. 避免"提示写进历史 → 触发落盘 → 又失败 → 再提示"的循环。
   */
  const [historyNotice, setHistoryNotice] = useState<string | null>(null);
  const storageFailedRef = useRef(false);

  useEffect(() => {
    try {
      // 落盘前统一脱敏：对话文本可能来自服务端错误、模型回答或用户粘贴，
      // 任何一条都不该把凭据带进 localStorage。与 Excel 端同一实现。
      // `legacyCredentialConversationIds` 一并写下去：脱敏之后就只能靠这个标记
      // 判断哪些会话是旧记录，靠它重开后发送闸才仍然有效。
      localStorage.setItem(WPS_CHAT_STORAGE_KEY, serializeHistoryForStorage(chatHistory));
    } catch {
      // 宿主写入失败：内存里的历史在读取路径已经脱敏（原文此时已不存在），
      // 所以这里要做的不是"再脱一遍原文"，而是明确告知用户本次会话不会被保留。
      // 关键：**不把错误对象原文写进提示或日志** —— 异常里可能带着写入失败
      // 的上下文（键名、配额乃至被拒绝的值），一律折叠成固定文案。
      //
      // 提示只提示一次；发送闸不受影响（判据是内存里的 `legacyCredentialConversationIds`，
      // 与是否写进存储无关），所以"落盘失败"不会让旧记录被误当成正常历史续聊。
      if (!storageFailedRef.current) {
        storageFailedRef.current = true;
        setHistoryNotice(
          "无法把对话历史写入本机存储（宿主可能禁止了本地存储或空间已满）。" +
            "本次会话仍可继续，但关掉任务窗格后不会被保留。"
        );
      }
      return;
    }
    storageFailedRef.current = false;
    setHistoryNotice(null);
  }, [chatHistory]);

  useEffect(() => {
    try {
      localStorage.setItem(
        PET_VISIBILITY_STORAGE_KEY,
        petVisible ? "visible" : "hidden"
      );
    } catch {
      // 存储不可用时，本次会话仍保留当前选择。
    }
  }, [petVisible]);

  /**
   * 更新当前对话的消息。
   *
   * `clearLegacyMark` 决定这次写入是否算"用户明确放弃旧记录拦截"。
   *
   * **默认必须为 false。** 起初这里无条件清标记，结果是：用户对一段旧记录
   * 提问 → 发送闸拦下并追加一条系统提示 → 那条提示本身把标记清掉了 →
   * 第二次提问就畅通无阻。等于"拦一次就失效"，发送闸形同虚设。
   *
   * 只有真正把用户的新提问（`runTurn` 的 `append({role:"user"})`）写进历史时，
   * 才显式传 true —— 那一刻才是"这段历史已经翻篇，后续是新内容"。
   */
  const updateMessages = useCallback(
    (
      updater: (current: ChatMessage[]) => ChatMessage[],
      clearLegacyMark = false,
      conversationId?: string
    ) => {
      setChatHistory((current) => {
        const now = new Date().toISOString();
        const legacyIds = (current as WpsChatHistory).legacyCredentialConversationIds;
        const targetId = conversationId ?? current.activeConversationId;
        return {
          ...current,
          legacyCredentialConversationIds: clearLegacyMark
            ? (legacyIds ?? []).filter(
                (id) => id !== targetId
              )
            : legacyIds,
          conversations: current.conversations.map((conversation) => {
            if (conversation.id !== targetId) return conversation;
            const nextMessages = updater(conversation.messages);
            return {
              ...conversation,
              title: conversationTitle(nextMessages),
              messages: nextMessages,
              updatedAt: now
            };
          })
        };
      });
    },
    []
  );

  const append = (message: Omit<ChatMessage, "id" | "createdAt">): string => {
    const id = messageId();
    updateMessages((current) => [
      ...current,
      { id, createdAt: new Date().toISOString(), ...message,
        hasImageAttachments: message.hasImageAttachments ||
          Boolean(message.taskResume && taskImagesRef.current.get(message.taskResume.taskId)?.length) }
    ], false, message.taskOriginLabel ? chatHistory.activeConversationId : undefined);
    return id;
  };

  /*
   * 专注窗口（父窗格侧）。
   *
   * WPS 没有 Office 的 `dialog.messageChild`：父子窗口是同一加载项源下的两个 WebView，
   * 通道走 `wpsFocusChannel.ts`（BroadcastChannel → 同源 localStorage 邮箱，按顺序尝试、
   * 宿主自报名字）。打开靠 `Application.ShowDialog` / `CreateWebDialog`（见 `wpsHost.ts`）。
   *
   * 一条不可让渡的口径：**ShowDialog 返回 true 只代表宿主接受了打开请求**，不代表窗口
   * 已显示、也不代表子页面已加载。只有子窗口发出 `hello`、父窗格回以带会话标识的快照
   * （`startWpsFocusParentSession` 进入 `ready`）才算握手完成。因此"专注窗口已就绪"只以
   * 父会话 `ready` 为准，`focusOpening` 只表示"正在打开"。
   */
  const [focusOpening, setFocusOpening] = useState(false);
  const focusSessionRef = useRef<WpsFocusParentSession | null>(null);
  const focusDialogRef = useRef<ReturnType<WpsShowDialog> | null>(null);
  const focusWorkbookRef = useRef<FocusWorkbookRef>({ name: "", identity: null });

  /** 关闭专注窗口（子窗口要求关闭，或本侧收尾）。宿主句柄可关则关，否则尽力 window.close。 */
  function closeFocusWindow() {
    const dialog = focusDialogRef.current;
    if (dialog && typeof dialog === "object") {
      try {
        if (typeof dialog.Close === "function") dialog.Close();
      } catch {
        // 句柄关闭失败不影响本地会话收尾；ShowDialog 只回 boolean 时更没有句柄可关。
      }
    }
    focusSessionRef.current?.stop();
    focusSessionRef.current = null;
    focusDialogRef.current = null;
    setFocusOpening(false);
  }

  /**
   * 从 WPS 的对话/工具/工作簿构建展示快照（与 Excel `App.tsx` 的 `buildFocusSnapshot`
   * 同一份结构）。**只取展示所需**：对话文本、计划摘要、结果表头与前若干行、工具说明；
   * 凭据、连接元数据、工作表原始数据行都不放进来。
   */
  function buildFocusSnapshot(initialView: FocusSnapshot["initialView"]): FocusSnapshot {
    return {
      initialView,
      activeConversationId: chatHistory.activeConversationId,
      conversations: chatHistory.conversations.map((conversation) => ({
        id: conversation.id,
        title: conversation.title,
        updatedAt: conversation.updatedAt,
        messages: conversation.messages.slice(-100).map((message) => ({
          id: message.id,
          role: message.role,
          text: message.text ?? "",
          createdAt: message.createdAt,
          // WPS 的消息用 `planPreview` 表达计划（没有 `plan` 字段）；结果卡与 Excel 同源。
          plan: message.planPreview
            ? { title: message.planPreview.title, summary: "", steps: [] }
            : undefined,
          result: message.resultContext
            ? {
                title: message.resultContext.title,
                headers: message.resultContext.headers,
                rows: message.resultContext.rows.slice(0, 200)
              }
            : undefined
        }))
      })),
      tools: [
        ...tools.map((tool) => ({
          id: tool.id,
          kind: "workflow" as const,
          name: tool.name,
          description: tool.description,
          category: workflowToolPresentation(tool).label,
          steps: tool.planTemplate.actions.length,
          stepLabels: tool.planTemplate.actions.map(actionLabel),
          dsl: renderToolDsl(tool.planTemplate)
        })),
        ...queryTools.map((tool) => ({
          id: tool.id,
          kind: "query" as const,
          name: tool.name,
          description: tool.description,
          category: "本地查询",
          steps: 1,
          stepLabels: []
        }))
      ],
      workbook: {
        name: focusWorkbookRef.current.name,
        identity: focusWorkbookRef.current.identity
      }
    };
  }

  /** 打开专注窗口：真实调用宿主 ShowDialog / CreateWebDialog，绝不退回窗格内浮层。 */
  function openFocusWindow() {
    // 已打开：只同步最新内容，不重复创建窗口会话。
    if (focusSessionRef.current && focusDialogRef.current) {
      focusSessionRef.current.sync();
      return;
    }
    const sessionId = createFocusSessionId();
    if (!sessionId) {
      append({ role: "system", text: "无法创建专注窗口会话：当前运行环境不支持安全随机数。" });
      return;
    }
    let application: WpsApplication;
    try {
      application = getWpsApplication();
    } catch (reason) {
      append({ role: "system", text: `无法打开专注窗口：${reason instanceof Error ? reason.message : String(reason)}` });
      return;
    }
    // 记录当前工作簿身份：切换工作簿时据此关窗，不把旧内容冒充新现场。
    focusWorkbookRef.current = {
      name: (() => {
        try { return listWpsWorksheets(application).name; } catch { return "当前工作簿"; }
      })(),
      identity: workbookIdentityKey
    };

    const showDialog = (typeof application.ShowDialog === "function" ? application.ShowDialog : undefined) ??
      (typeof application.CreateWebDialog === "function" ? application.CreateWebDialog : undefined);
    if (!showDialog) {
      append({ role: "system", text: "当前 WPS 版本没有 Web 对话框能力（ShowDialog / CreateWebDialog），无法打开专注窗口。" });
      return;
    }

    const url = new URL(`./focus.html?session=${sessionId}`, window.location.href).toString();
    setFocusOpening(true);

    // 父窗格会话先建起来：子窗口一旦发出 hello 就能收到快照；通道不可用时如实报错并收尾。
    const parentSession = startWpsFocusParentSession({
      sessionId,
      workbook: focusWorkbookRef.current,
      snapshot: () => buildFocusSnapshot(toolsOpen ? "tools" : "conversation"),
      onStatus: (status) => {
        if (status.phase === "transport-unavailable") {
          append({ role: "system", text: `无法与专注窗口建立同步：${status.reason}` });
          closeFocusWindow();
        } else if (status.phase === "handshake-timeout") {
          append({ role: "system", text: "专注窗口未能完成握手：子窗口未在时限内响应，无法确认这是当前工作簿的现场。" });
          closeFocusWindow();
        } else if (status.phase === "child-closed") {
          closeFocusWindow();
        }
      }
    });
    focusSessionRef.current = parentSession;

    let opened: ReturnType<WpsShowDialog> = false;
    try {
      // 尽可能大：用当前屏幕可用区域打开，接近满屏但不越界（WPS 无"最大化"标志）。
      const { width, height } = maxFocusWindowSize();
      opened = showDialog.call(application, url, "Excel Bro · 专注窗口", width, height, false);
    } catch (reason) {
      append({ role: "system", text: `无法打开专注窗口：${reason instanceof Error ? reason.message : String(reason)}` });
      closeFocusWindow();
      return;
    }
    if (!opened) {
      append({ role: "system", text: "宿主未确认专注窗口已创建，请检查 WPS 是否允许加载项打开独立窗口。" });
      closeFocusWindow();
      return;
    }
    // ShowDialog 官方签名返回 boolean；CreateWebDialog 可能返回句柄。boolean 只代表
    // "请求被接受"，不能当句柄用 —— 所以这里只存句柄对象（若有），其余交给握手判定。
    if (typeof opened === "object") {
      focusDialogRef.current = opened;
    } else {
      // boolean true：没有句柄。会话仍在握手；关窗时只能依赖 window.close 或用户手关。
      focusDialogRef.current = true as ReturnType<WpsShowDialog>;
    }
  }

  // 工作簿切换：明确告知子窗口"现场已过期"，并收尾。
  useEffect(() => {
    if (!focusSessionRef.current) return;
    if (focusWorkbookRef.current.identity !== workbookIdentityKey) {
      focusSessionRef.current.sendClosing("当前工作簿已切换。");
      closeFocusWindow();
    }
    // `closeFocusWindow` 是组件内普通函数，每次渲染都会新建；这里只依赖身份值，避免
    // 随渲染抖动反复触发。
  }, [workbookIdentityKey]);

  // 卸载前收尾：清心跳、清通道，不让旧窗口继续冒充当前现场。
  useEffect(() => () => {
    focusSessionRef.current?.sendClosing("任务窗格已关闭或刷新。");
    focusSessionRef.current?.stop();
    focusSessionRef.current = null;
    focusDialogRef.current = null;
  }, []);

  const beginActivity = (step: WpsActivityUpdate) => {
    const startedAt = Date.now();
    const id = append({ role: "assistant", text: "", activityLog: startWpsActivity(step, startedAt) });
    setActiveActivityMessageId(id);
    return { id, startedAt };
  };

  const updateActivity = (activity: { id: string; startedAt: number }, step: WpsActivityUpdate) => {
    updateMessages((current) => updateWpsActivityMessage(current, activity.id,
      (log) => advanceWpsActivity(log, step, activity.startedAt), step.operationId));
  };

  /**
   * 「继续」永远开一个**新的回复段**（与 Excel 端同一口径）。
   *
   * 以前是把进度接回原来那张卡：用户按了继续之后，最新消息下面没有任何反馈，
   * 进度出现在上方一条更早的回复里。现在换成"同一任务、多段回复"——
   * 旧段保留它停止时的状态并给出"查看后续进展"入口，新段承接后续进度。
   *
   * 执行身份一个都不换：`turnId` 仍是原任务，事件序号仍从原游标往后接。
   * 段链判据（父段是谁、谁降级成 `superseded`、`nextSegmentId` 指向谁）**只**
   * 走 `packages/core/replySegments.ts` —— 两端各写一遍同构但会漂移的链式改写，
   * 正是"第二次继续覆盖第一段后继"那类缺陷的来源。
   */
  const openReplySegmentActivity = (params: {
    /** 同一次继续里重复调用必须用**同一个**键，否则会多开一段。 */
    key: string;
    /** 这一段在展示哪个执行任务；早期暂停没有服务端任务身份，这里给 null。 */
    taskId?: string | null;
    /** 上一段承载的消息。 */
    previous?: ChatMessage;
    step: WpsActivityUpdate;
  }): { id: string; startedAt: number } => {
    const { key, taskId = null, previous, step } = params;
    // 同一次继续里的第二次调用：复用已经开出的那一段，不另开新段。
    // 判据全部来自 ref 自己（`messages` 在这条链上还是渲染期的旧值）。
    const already = resumeSegmentRef.current;
    if (already && already.key === key) {
      setActiveActivityMessageId(already.messageId);
      return { id: already.messageId, startedAt: already.startedAt };
    }
    const startedAt = Date.now();
    const id = append({
      role: "assistant",
      text: "",
      activityLog: startWpsActivity(step, startedAt)
    });
    const parentId = previous?.id ?? null;
    updateMessages((items) => {
      /*
       * 段身份 = 承载它的消息 id：段链与「查看后续进展」都按同一个键对齐。
       * 早期暂停的旧消息可能还没有段身份（比段机制更早落盘），这里只给"这一轮
       * 要被接管的上一段"补一条 `live` —— 给所有带日志的老消息补 `live` 会把它们
       * 集体降级成 `superseded`，历史卡上的「继续」入口就全没了。
       */
      const seeded = items.map((item) =>
        parentId && item.id === parentId && !item.replySegment
          ? { ...item, replySegment: { id: item.id, status: "live" as const } }
          : item
      );
      const planned = openReplySegment(
        seeded.flatMap((item) => (item.replySegment ? [item.replySegment] : [])),
        {
          id,
          taskId,
          continuesTask: true,
          previousSegmentId: parentId
        }
      );
      const byId = new Map(planned.map((segment) => [segment.id, segment]));
      return seeded.map((item) => {
        const segment = byId.get(item.replySegment?.id ?? item.id);
        if (!segment) return item;
        const supersededNow =
          segment.status === "superseded" &&
          item.replySegment?.status !== "superseded";
        return {
          ...item,
          replySegment: segment,
          ...(supersededNow &&
          item.activityLog &&
          item.activityLog.outcome === undefined
            ? {
                // 只冻结还在进行中的那一段：已有结论的段不能在这里重算耗时，
                // 否则暂停时长会被并进执行时间。
                activityLog: freezeSegmentLog(
                  item.activityLog,
                  startedAt
                ) as unknown as ActivityLog
              }
            : {})
        };
      });
    });
    setActiveActivityMessageId(id);
    resumeSegmentRef.current = { key, messageId: id, startedAt };
    return { id, startedAt };
  };

  const resumeTaskActivity = (turnId: string, sourceMessageId?: string) => {
    // 同一次继续里的第二次调用：复用已经开出的那一段。
    const already = resumeSegmentRef.current;
    if (already && already.key === `task:${turnId}`) {
      setActiveActivityMessageId(already.messageId);
      return { id: already.messageId, startedAt: already.startedAt };
    }
    // Older histories did not bind the timeline to a task. Only use the log
    // immediately preceding this pause within the same user turn.
    const sourceIndex = messages.findIndex((item) => item.id === sourceMessageId);
    const preceding = sourceIndex < 0 ? [] : messages.slice(0, sourceIndex).reverse();
    const boundary = preceding.findIndex((item) => item.role === "user");
    const legacy = (boundary < 0 ? [] : preceding.slice(0, boundary))
      .find((item) => item.activityLog);
    /*
     * 父段 = 该任务**最新**那一段（共享判据），不是"列表里第一条匹配这个
     * turnId 的消息"。用后者的话第二次继续仍然改写第一段：A 的
     * `nextSegmentId` 被反复覆盖，B 永远没有后继，A→B→C→D 的链断在中间。
     */
    const continuation = planSegmentContinuation(
      messages.flatMap((item) => (item.replySegment ? [item.replySegment] : [])),
      turnId
    );
    const original =
      (continuation.previousSegmentId
        ? messages.find((item) => item.id === continuation.previousSegmentId)
        : undefined) ??
      [...messages]
        .reverse()
        .find((item) => item.activityLog?.operationId === turnId) ??
      (legacy?.activityLog?.operationId ? undefined : legacy);
    if (!original?.activityLog) {
      const begun = beginActivity({
        id: "planning-continue", label: "继续规划（此前未记录步骤）", phase: "planning"
      });
      resumeSegmentRef.current = { key: `task:${turnId}`, messageId: begun.id, startedAt: begun.startedAt };
      return begun;
    }
    return openReplySegmentActivity({
      key: `task:${turnId}`,
      taskId: turnId,
      previous: original,
      step: { id: "planning.attach", label: "接回原任务进度", phase: "planning" }
    });
  };

  /**
   * 「查看后续进展」：只把视口带到接续这一段的那条回复。
   *
   * 不是"把状态搬回去"——目标任务、事件游标、结果引用都不动，历史段保留它
   * 停止时的内容。找不到那条消息时静默不动。
   */
  /**
   * 这一次「继续」已经开出的展示段。
   *
   * 一次继续动作可能分几段代码走：先接回 running 任务、任务结束后再取结果，两条
   * 分支都会要求"把进度落到当前回复"。**它们属于同一次继续**，只能有一段新的
   * 回复 —— 记在这里，第二次直接复用，不再另开一段（否则一次点击会串出两段）。
   * 这一段收尾时清空，下一次继续自然开新段。
   */
  const resumeSegmentRef = useRef<{
    /**
     * 这一次继续的键。规划续跑用 `task:<turnId>`，早期分析（还没有服务端任务）
     * 用 `early:<原消息 id>`。**不伪造 turnId**：没有服务端任务就没有这个键值。
     */
    key: string;
    messageId: string;
    startedAt: number;
  } | null>(null);

  const jumpToMessage = (id: string) => {
    const row = document.querySelector<HTMLElement>(`[data-message-id="${id}"]`);
    row?.scrollIntoView?.({ block: "start", behavior: "smooth" });
  };

  const discardRecoveryRoutingActivity = (activity: { id: string }) => {
    updateMessages((items) => items.filter((item) => item.id !== activity.id));
    setActiveActivityMessageId((current) => current === activity.id ? null : current);
  };

  const endActivity = (activity: { id: string; startedAt: number }, outcome: ActivityOutcome, presentation: { defaultCollapsed?: boolean } = {}) => {
    updateMessages((current) => updateWpsActivityMessage(current, activity.id, (log) => ({
      ...finishWpsActivity(log, outcome, activity.startedAt),
      ...(outcome === "completed" && presentation.defaultCollapsed === true ? { defaultCollapsed: true } : {})
    })));
    setActiveActivityMessageId((current) => current === activity.id ? null : current);
  };

  /**
   * 只关**自己立的**桥。
   *
   * 以前四处 `sdkBridge.end()` 各自判断"这一轮还归我吗"，而 `controllerRef` 会被
   * 状态核对接管：核对一接走，`ownsTurn` 就假，桥永远不收 —— 迟到的读表进度于是
   * 又能把按钮点亮。桥的主人是**立它的那次执行**，与 controller 无关。
   */
  const endBridgeOwnedBy = (owner: string): boolean => {
    if (bridgeOwnerRef.current !== owner) {
      recordPauseDiagnostic({
        kind: "teardown",
        source: "system",
        executionId: owner,
        bridge: bridgeOwnerRef.current ? "other" : "none",
        outcome: "skipped"
      });
      return false;
    }
    sdkBridge.end();
    bridgeOwnerRef.current = null;
    recordPauseDiagnostic({
      kind: "teardown", source: "system", executionId: owner, bridge: "owned", outcome: "ended"
    });
    return true;
  };
  /**
   * 一次执行的收尾：活动、controller、桥**分别**按归属判断。
   *
   * 判据在共享层（`planExecutionTeardown`），两端读同一份；这里只负责把三件事
   * 落到各自的对象上。重复调用是安全的：活动已收、controller 已不是自己、桥已收，
   * 都会得到 `false`，于是什么都不做。
   */
  const settleExecution = (params: {
    owner: string;
    activity: { id: string; startedAt: number } | null;
    activitySettled: boolean;
    /** 活动收尾用哪种结局。 */
    outcome: ActivityOutcome;
  }) => {
    const plan = planExecutionTeardown({
      owner: params.owner,
      controllerOwner: controllerOwnerOf(controllerRef.current),
      bridgeOwner: bridgeOwnerRef.current,
      hasActivity: params.activity !== null,
      activitySettled: params.activitySettled
    });
    if (plan.settleActivity && params.activity) {
      endActivity(params.activity, params.outcome);
      recordPauseDiagnostic({
        kind: "teardown", source: "system", executionId: params.owner, outcome: "settled"
      });
    }
    if (plan.clearController) {
      controllerRef.current = null;
      setProgress(null);
      recordPauseDiagnostic({
        kind: "teardown", source: "system", executionId: params.owner, controller: "owned", outcome: "cleared"
      });
    } else {
      /*
       * 不是我的 controller：**可能**别人正拿它执行（不许动它的进度），也**可能**
       * 谁都没拿着（`controllerRef` 已空）。后一种情况下本端并没有任何可中止的
       * 执行，进度提示必须收掉 —— 否则界面会一直显示"处理中"，按钮却点不动。
       */
      const holder = controllerOwnerOf(controllerRef.current);
      if (holder === null && controllerRef.current === null) setProgress(null);
      recordPauseDiagnostic({
        kind: "teardown",
        source: "system",
        executionId: params.owner,
        controller: holder ? "stale" : "none",
        outcome: "skipped"
      });
    }
    endBridgeOwnedBy(params.owner);
    return plan;
  };

  const markPlanPreview = (
    outcome: "executed" | "not_written",
    targetMessageId: string | null | undefined = pendingPlanMessageId
  ) => {
    const messageId = targetMessageId === undefined ? pendingPlanMessageId : targetMessageId;
    if (!messageId) return;
    updateMessages((current) => current.map((message) =>
      message.id === messageId && message.planPreview
        ? { ...message, planPreview: outcome === "not_written"
          ? { ...message.planPreview, status: "cancelled", stoppedBeforeFirstWrite: true }
          : { ...message.planPreview, status: "executed" } }
        : message
    ));
  };

  function recordNativePlanPreview(
    messageId: string,
    executionId: string,
    decision?: "confirmed" | "discarded"
  ) {
    // The controller's key comes from the original plan message, including
    // when it is recovered from the same-session grant after WebView reload.
    const owners = chatHistory.conversations.flatMap(conversation => conversation.messages
      .filter(message => message.id === messageId)
      .map(message => ({ conversationId: conversation.id, preview: message.planPreview })));
    if (owners.length !== 1 || !canRecord(owners[0].preview)) return;
    updateMessages(current => current.map(message => {
      if (message.id !== messageId || !canRecord(message.planPreview)) return message;
      return {
        ...message,
        planPreview: { ...message.planPreview, status: "executed", nativeReceipt: { executionId, decision } }
      };
    }), false, owners[0].conversationId);

    function canRecord(preview: ChatMessage["planPreview"]): preview is NonNullable<ChatMessage["planPreview"]> {
      if (!preview || preview.status === "cancelled") return false;
      const previous = preview.nativeReceipt;
      if (decision) {
        return previous?.executionId === executionId && previous.decision !== decision && previous.decision !== "discarded";
      }
      return !previous;
    }
  }

  const completeNewConversation = () => {
    planningInspectionRef.current?.abort();
    planningInspectionRef.current = null;
    pendingInspectionMessageRef.current = null;
    setPlanningPause(null);
    setPlanningPauseReload(null);
    pauseCarryRef.current = null;
    streamCursorRef.current = null;
    planningTargetRef.current = null;
    const previousSaved = messages.some((message) => message.role === "user");
    if (previousSaved) {
      const conversation = createWpsConversation();
      setChatHistory((current) => ({
        activeConversationId: conversation.id,
        conversations: [
          conversation,
          ...current.conversations.map((item) => item.id === current.activeConversationId
            ? { ...item, messages: invalidatePendingClarifications(item.messages) }
            : item)
        ].slice(0, checkpointCapabilities.conversation.wps.maxStoredConversations),
        // 标记跟着会话走，只保留配置限额内仍存在的记录。
        legacyCredentialConversationIds: (
          current.legacyCredentialConversationIds ?? []
        ).filter((id) =>
          current.conversations.slice(0, checkpointCapabilities.conversation.wps.maxStoredConversations - 1).some((item) => item.id === id)
        )
      }));
    }
    setPrompt("");
    setProgress(null);
    setActiveActivityMessageId(null);
    setClarification(null);
    setPendingPlan(null);
    setPendingPlanMessageId(null);
    setCopiedMessageId(null);
    setHistoryOpen(false);
    setToolsOpen(false);
    setBackupOpen(false);
    setMoreMenuOpen(false);
    setModelMenuOpen(false);
    setNewConversationConfirmOpen(false);
    clearImages();
    taskImagesRef.current.clear();
    setNewConversationNotice({ id: Date.now(), previousSaved });
    window.requestAnimationFrame(() => composerInputRef.current?.focus());
  };

  const startNewConversation = () => {
    if (busy) return;
    if (pendingPlan) {
      setHistoryOpen(false);
      setToolsOpen(false);
      setBackupOpen(false);
      setMoreMenuOpen(false);
      setModelMenuOpen(false);
      setNewConversationConfirmOpen(true);
      return;
    }
    completeNewConversation();
  };

  const openConversation = (conversationId: string) => {
    planningInspectionRef.current?.abort();
    planningInspectionRef.current = null;
    pendingInspectionMessageRef.current = null;
    setPlanningPause(null);
    setPlanningPauseReload(null);
    pauseCarryRef.current = null;
    streamCursorRef.current = null;
    planningTargetRef.current = null;
    clearImages();
    taskImagesRef.current.clear();
    setChatHistory((current) =>
      current.conversations.some((conversation) => conversation.id === conversationId)
        ? {
            ...current,
            activeConversationId: conversationId,
            conversations: current.conversations.map((conversation) =>
              conversation.id === current.activeConversationId
                ? { ...conversation, messages: invalidatePendingClarifications(conversation.messages) }
                : conversation
            )
          }
        : current
    );
    setPrompt("");
    setClarification(null);
    setClarificationChoice(null);
    setPendingPlan(null);
    setPendingPlanMessageId(null);
    setCopiedMessageId(null);
    setHistoryOpen(false);
  };

  const deleteConversation = (conversationId: string) => {
    if (busy || !chatHistory.conversations.some((item) => item.id === conversationId)) return;
    setPendingDeleteConversationId(conversationId);
  };

  const confirmDeleteConversation = () => {
    if (busy || !pendingDeleteConversationId) return;
    setChatHistory((current) => removeHistoryConversation(
      current, pendingDeleteConversationId, createWpsConversation
    ));
    setPendingDeleteConversationId(null);
    setClarification(null);
    setPendingPlan(null);
    setPendingPlanMessageId(null);
  };

  const closeHeaderSurfaces = () => {
    setModelMenuOpen(false);
    setToolsOpen(false);
    setBackupOpen(false);
    setHistoryOpen(false);
    setMoreMenuOpen(false);
  };

  const copyMessage = async (messageId: string, text: string) => {
    const trimmed = text.trim();
    if (!trimmed) return;
    const copied = await copyTextToClipboard(trimmed);
    if (copied) {
      setCopiedMessageId(messageId);
      setCopyError(false);
    } else {
      setCopyError(true);
    }
  };

  const runTurn = async (
    question: string,
    options: { intentOverride?: SourceQueryIntent; displayText?: string; messageOnlyContinuation?: boolean; intentConfirmed?: boolean; clarificationRound?: number; showUser?: boolean; targetConfirmedRetry?: boolean; retryingStoppedTurn?: boolean; images?: PendingImage[]; messageUnderstanding?: Awaited<ReturnType<typeof understandMessage>>; taskContext?: AgentTaskContext; restartingAnalysis?: boolean; activityMessageId?: string } = {}
  ) => {
    const sentImages = options.images ?? (options.showUser === false && !pendingImages.length
      ? taskImagesRef.current.get(taskIdRef.current) ?? [] : pendingImages);
    const text = question.trim() || (sentImages.length ? "请结合附件图片分析当前工作簿，并说明发现的问题。" : "");
    const originalTarget = targetGuard.binding;
    const originalMode = `${scopeSource}:${scopeMode}`;
    let completedUnderstanding = options.messageUnderstanding;
    /**
     * 失败时把原需求放回输入框，但**不覆盖用户后来打的字**。
     *
     * 一次请求失败可能发生在几秒之后；这段时间里用户完全可能已经开始写下一句。
     * 无条件 `setPrompt(text)` 会把他刚写的东西冲掉 —— 那不是"恢复"，是丢草稿。
     */
    const restorePromptUnlessEdited = (value: string) =>
      { if (!pendingSupplementRef.current) setPrompt((current) => (current.trim() === "" ? value : current)); };
    const rememberEarlyPause = () => {
      const messageId = activity.id;
      prePlanningPause.remember({
        messageId,
        conversationId: chatHistory.activeConversationId,
        target: originalTarget,
        mode: originalMode,
        data: {
          prompt: text,
          images: [...sentImages],
          taskContext: options.taskContext,
          activityMessageId: activity.id,
          messageUnderstanding: completedUnderstanding
        }
      });
    };
    const rememberStoppedRetry = () => {
      const messageId = activity.id;
      if (sentImages.length > 0) {
        stoppedRetryImagesRef.current.set(messageId, [...sentImages]);
      }
      updateMessages((items) =>
        items.map((item) => (item.id === messageId ? { ...item, retryPrompt: text } : item))
      );
    };
    if (!options.intentOverride && sourceAuthorization.task && sourceAuthorization.task.status !== 'deferred') return;
    if (!text || busy || preparingImages) return;
    if (options.showUser !== false) { sourceQueryFences.current.clear(); nativeReadonly.dispose(); }
    if (sentImages.length && !selectedModel?.supportsVision) {
      setImageError("当前模型不支持图片，请切换到支持视觉输入的模型后发送。附件已保留。");
      setModelMenuOpen(true);
      return;
    }
    if (pendingPlan) {
      append({ role: "system", text: "请先确认或取消当前写入计划，再开始新的任务。" });
      return;
    }
    // 续聊前的旧记录闸：与 Excel 端同一判据 —— 查的是读取时登记的持久标记
    // （`legacyCredentialConversationIds`），不是"文本里还能不能匹配到凭据"。
    // 这段历史在读取时已被脱敏，真凭据不会进入界面、内存或请求；标记只是为了
    // 让用户明确知道这是一段旧记录、并据此新开一段对话。
    if (staleCredentials) {
      append({
        role: "system",
        text:
          "这段历史里的凭据是在旧版本写进去的，已被拦下，不会随本次提问发送。" +
          "请点「新对话」开始一段干净的对话，或先删除这段历史。"
      });
      setPrompt(text);
      return;
    }
    // 没有可用模型时必须明确反馈，并保留用户已经输入的任务文本：
    // 不清空输入框、不伪造一次成功回答，也不擅自改用别的连接。
    if (!effectiveModelId) {
      setModelMenuOpen(true);
      return;
    }
    /**
     * 工作目录范围下的发送闸。
     *
     * 这一轮**没有**把服务端的查询/执行链路接到 WPS 上，所以这里必须明确拒绝，
     * 而不是拿当前打开的工作簿顶上 —— 那会让用户以为"问的是目录里的文件"，
     * 实际读的却是他屏幕上那本，属于用未经授权的对象冒充他要的数据。
     * 判据与文案都在共享层 `workDirectorySendRefusal`（两端同一份声明）。
     * 输入框里的字**原样保留**，用户切个范围就能直接发。
     */
    const folderRefusal = workDirectorySendRefusal({
      sourceMode: scopeSource,
      folderName: folderScope?.folderName,
      sheetCount: folderScope?.sheetCount
    });
    if (folderRefusal) {
      append({ role: "system", text: folderRefusal });
      setPrompt(text);
      return;
    }
    const conversation = messages
      .filter((message) => message.role !== "system" && message.text.trim().length > 0)
      .slice(-6)
      .map((message) => ({ role: message.role as "user" | "assistant", text: message.text.slice(0, 1000) }));
    retainPlanningContext();
    const earlyTasks = prePlanningPause.pendingEntries().filter((entry) => entry.conversationId === chatHistory.activeConversationId);
    // A selected original request is a fresh analysis, not another recovery
    // selection (including other still-paused tasks in this conversation).
    const recoveryTasks = options.restartingAnalysis ? [] : planningRecoveryCandidates(messages.map((message) =>
      message.planningPause && !message.planningPause.resolved &&
      (message.planningPause.awaitingStatus !== false || message.planningPause.canContinue)
        ? message.planningPause.turnId : earlyTasks.find((entry) => entry.messageId === message.id)?.id));
    let requestMessageId: string | undefined;
    if (options.showUser !== false && !options.targetConfirmedRetry && !options.restartingAnalysis && !options.retryingStoppedTurn) {
      const id = messageId();
      requestMessageId = id;
      updateMessages((current) => [...current, {
        id, role: "user", text: options.displayText ?? text,
        attachmentNames: sentImages.map((image) => image.name),
        hasImageAttachments: sentImages.length > 0, createdAt: new Date().toISOString()
      }], true);
      /*
       * **本地接受即清空。**
       *
       * 以前这里等异步的"理解消息"跑完才清输入框，于是用户按了发送、消息已经
       * 进了对话流，输入框里却还留着同一句话（看起来像没发出去，有人会再按一次，
       * 于是同一句话发两遍）。清空只需要"这句话已经进了对话流"这一个条件。
       *
       * 原需求不会丢：`text` 一直在本轮的闭包里，失败时按下面的
       * `restorePromptUnlessEdited` 放回去。
       */
      setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
      clearImages();
    }
    const retainedActivity = options.activityMessageId && messages.find((item) => item.id === options.activityMessageId);
    /*
     * 早期分析（理解消息 / 读表结构 / 字段意图）的继续：**另开一个新回复段**。
     *
     * 这一步还没有服务端任务身份（没形成规划检查点），所以段上不写 `taskId`、
     * 不伪造 turnId、也不声称 SDK 内部断点续算 —— 它是本机按原需求重跑，归属
     * 就是这条本机消息。把进度接回旧卡正是"用户又发了一句话，下方什么都没有"
     * 的那个缺陷。旧卡保留它暂停那一刻的内容与耗时，并给出「查看后续进展」。
     */
    const activity = retainedActivity && retainedActivity.activityLog
      ? openReplySegmentActivity({
          key: `early:${retainedActivity.id}`,
          previous: retainedActivity,
          step: {
            id: "message-intent",
            label: "继续分析",
            phase: "intent",
            detail: "正在核验当前现场并继续原需求"
          }
        })
      : beginActivity({
      id: "message-intent", label: "理解消息", phase: "intent",
      detail: "先判断是否需要工作簿上下文；尚未读取字段或数据。"
    });
    const messageController = new AbortController();
    /*
     * 这一次发送的执行身份：从"理解消息"一直活到本轮收尾。活动、controller、
     * 桥三样资源的归属都按它算（`planExecutionTeardown`），不按"ref 还指着我吗"。
     */
    const executionOwner = newExecutionId("send");
    // Snapshot the origin in the sending closure; a later workbook or task is independent.
    let errorOrigin = taskMessageOrigin(originalTarget?.name, activity.id, requestMessageId);
    tagControllerOwner(messageController, executionOwner);
    activePromptRef.current = text;
    activeImagesRef.current = sentImages;
    controllerRef.current = messageController;
    setProgress({ stage: "intent", message: "正在理解消息…" });
    let messageUnderstanding: Awaited<ReturnType<typeof understandMessage>>;
    let needsContext = false;
    try {
      messageUnderstanding = options.messageUnderstanding ?? await waitForPlanning(understandMessage({
        prompt: text, conversation, imageCount: sentImages.length, modelId: effectiveModelId,
        ...(recoveryTasks.length ? { recoveryTasks } : {})
      }, messageController.signal), messageController.signal);
      if (messageController.signal.aborted) throw new DOMException("Aborted", "AbortError");
      updateActivity(activity, {
        id: "message-intent",
        label: "理解消息",
        phase: "intent",
        status: "completed",
        ...(messageUnderstanding.kind === "needs_workbook_context" && messageUnderstanding.summary?.trim()
          ? { note: `目标判断：${messageUnderstanding.summary.trim()}` }
          : {})
      });
      if (messageUnderstanding.kind === "clarification") {
        const question = messageUnderstanding.clarification;
        const messageId = append({ role: "assistant", text: "", clarification: {
          ...question, status: "pending"
        } });
        setClarification({ messageId, originalPrompt: text, round: 0, options: question.options, messageOnly: true });
        setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
        endActivity(activity, "awaiting_input");
        return;
      }
      if (options.messageOnlyContinuation && messageUnderstanding.kind !== "conversation") {
        append({ role: "assistant", text: "回答已记录，尚未读取或修改工作表。若要开始处理，请另行发送明确需求。" });
        endActivity(activity, "completed");
        return;
      }
      if (messageUnderstanding.kind === "conversation") {
        append({ role: "assistant", text: messageUnderstanding.message });
        setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
        clearImages();
        endActivity(activity, "completed", { defaultCollapsed: true });
        return;
      }
      if (messageUnderstanding.kind === "task_recovery") {
        const turnId = messageUnderstanding.turnId;
        if (!sentImages.length && isOfferedPlanningRecovery(turnId, recoveryTasks) && earlyTasks.some((entry) => entry.id === turnId)) {
          discardRecoveryRoutingActivity(activity);
          setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
          if (messageUnderstanding.action === "continue") await restartEarlyAnalysis(turnId);
          else append({ role: "assistant", text: "原需求已暂停，尚未写入。可以继续分析。" });
          return;
        }
        const original = messages.find((message) => message.planningPause?.turnId === turnId && !message.planningPause.resolved);
        if (sentImages.length || !isOfferedPlanningRecovery(turnId, recoveryTasks) || !original) {
          throw new Error("无法确定要恢复的原任务；请在原任务卡片上核对状态。");
        }
        setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
        discardRecoveryRoutingActivity(activity);
        if (messageUnderstanding.action === "continue") await continuePlanningMessage(original);
        else await inspectPlanningMessage(original);
        return;
      }
      needsContext = true;
      completedUnderstanding = messageUnderstanding;
    } catch (error) {
      const manualEarlyCancel =
        messageController.signal.aborted && cancelRequestedRef.current === messageController;
      const manualEarlyPause =
        messageController.signal.aborted && pauseRequestedRef.current === messageController;
      endActivity(
        activity,
        manualEarlyPause
          ? "awaiting_input"
          : manualEarlyCancel || (error instanceof DOMException && error.name === "AbortError")
            ? "cancelled"
            : "failed"
      );
      if (manualEarlyCancel) {
        setPrompt((current) => current.trim() === text ? "" : current);
        clearImages();
        rememberStoppedRetry();
        cancelRequestedRef.current = null;
      } else if (manualEarlyPause) {
        setPrompt((current) => current.trim() === text ? "" : current);
        clearImages();
        rememberEarlyPause();
        pauseRequestedRef.current = null;
      } else restorePromptUnlessEdited(text);
      if (!(error instanceof DOMException && error.name === "AbortError")) append({ role: "system", text: turnErrorMessage(error), taskOriginLabel: errorOrigin });
      return;
    } finally {
      if (!needsContext) {
        if (controllerRef.current === messageController) {
          controllerRef.current = null;
          setProgress(null);
        }
      }
    }
    const pauseBeforeContext = () => {
      if (controllerRef.current === messageController) controllerRef.current = null;
      setProgress(null);
    };
    // Only a new workbook task changes the live execution context. Ordinary replies
    // and recovery requests must not discard the original task before classification.
    if (options.showUser !== false && !options.targetConfirmedRetry) {
      pendingInspectionMessageRef.current = null;
      setPlanningPause(null);
      setPlanningPauseReload(null);
      streamCursorRef.current = null;
      planningTargetRef.current = null;
      pauseRequestedRef.current = null;
      cancelRequestedRef.current = null;
      localMappingResumeRef.current = null;
      taskIdRef.current = newTaskId();
      turnIdRefForStream.current = null;
      pauseCarryRef.current = null;
      resumeRequestRef.current = null;
      taskImagesRef.current.set(taskIdRef.current, sentImages);
    }
    // The message-only model call grants no data access. Recheck the live scope now,
    // before reading fields, including changes that happened while understanding.
    // A changing worksheet wrapper will require the stronger business-answer
    // check later. Ask for the existing scope consent before any field/data read.
    // This only strengthens the gate; it never grants authorization by reference.
    let requireFreshSheetConsent = true;
    try {
      const indexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
      const first = captureWpsObjectIdentity(getWpsApplication(), indexes);
      const repeated = captureWpsObjectIdentity(getWpsApplication(), indexes);
      requireFreshSheetConsent = first.sheets.length !== repeated.sheets.length ||
        first.sheets.some((sheet, index) => sheet.ref !== repeated.sheets[index]?.ref);
    } catch { /* Unknown metadata stays on the explicit confirmation path. */ }
    const capturedNativeQuery = Boolean(options.intentOverride?.turnId && options.intentOverride.planningGoal === 'read_only' && nativeReadonly.has(options.intentOverride.turnId));
    if (!capturedNativeQuery && !(await targetGuard.checkForAnalysis(() => retryTurnRef.current(text, {
      ...options, images: sentImages, targetConfirmedRetry: true, messageUnderstanding
    }), {requireExplicitConsent: requireFreshSheetConsent}))) {
      /*
       * 目标需要重新确认：这条需求**还没有被接受**，输入框里那句话说到底还是
       * 用户的草稿。清空过的草稿要放回去（不覆盖用户在此之后又写的内容），
       * 否则界面一边提示"检查数据范围后继续"，一边把待继续的需求藏了起来。
       */
      restorePromptUnlessEdited(text);
      endActivity(activity, "awaiting_input");
      pauseBeforeContext();
      return;
    }
    if (messageController.signal.aborted) {
      if (cancelRequestedRef.current === messageController) {
        cancelRequestedRef.current = null;
        rememberStoppedRetry();
        endActivity(activity, "cancelled");
      } else if (pauseRequestedRef.current === messageController) {
        pauseRequestedRef.current = null;
        rememberEarlyPause();
        endActivity(activity, "awaiting_input");
      } else {
        endActivity(activity, "cancelled");
      }
      pauseBeforeContext();
      return;
    }
    const turnSheetIndexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
    const sheetIdentity = currentWpsSheetIdentity();
    let headerFingerprint: string | undefined;
    if (!turnSheetIndexes.length) {
      endActivity(activity, "awaiting_input");
      append({ role: "system", text: "请先选择需要操作的工作表。" });
      pauseBeforeContext();
      return;
    }
    taskImagesRef.current.set(taskIdRef.current, sentImages);
    setPrompt((current) => current.trim() === (options.displayText ?? text).trim() ? "" : current);
    clearImages();
    if (clarification && options.showUser !== false) {
      updateMessages((current) => current.map((message) =>
        message.id === clarification.messageId && message.clarification
          ? { ...message, clarification: { ...message.clarification, status: "invalidated" } }
          : message
      ));
    }
    setClarification(null);
    const controller = messageController;
    setProgress({ stage: "reading", message: "消息需要工作簿上下文，正在读取授权表结构…" });
    lastTurnFailedRef.current = false;
    let preparedBridgeTurnId: string | null = null;
    errorOrigin = taskMessageOrigin(originalTarget?.name, taskIdRef.current, requestMessageId);
    try {
      planningTargetRef.current = captureWpsObjectIdentity(getWpsApplication(), turnSheetIndexes);
      errorOrigin = taskMessageOrigin(planningTargetRef.current.workbookName, errorOrigin.taskId, requestMessageId);
      if (checkpointCapabilities.wpsNativeSession.enabled && (!checkpointCapabilities.wpsNativeSession.developmentOnly || import.meta.env.DEV)) {
        nativeAuthorizationRef.current?.context.client.close();
        nativeAuthorizationRef.current=null;
        try {
          // 这本簿已经有冻结任务在等审阅：那条会话可能是另一个窗格持有的，
          // 再 authorize 一次会把它 revoke 掉。此时不建会话，入口是正在显示
          // 的那条「继续」——同一任务，不新开一份许可。
          const pendingRecovery = await pendingNativeRecovery(getWpsApplication());
          if (pendingRecovery) throw new Error("SESSION_RECOVERY_PENDING");
          const issuedRevision=authorizationRevision,issuedTask=taskIdRef.current;
          const context=await authorizeNativeSession(getWpsApplication(),turnSheetIndexes);
          if(nativeScopeRevisionRef.current!==issuedRevision || taskIdRef.current!==issuedTask || controller.signal.aborted) {
            context.client.close();
          } else {
            nativeAuthorizationRef.current = { taskId: issuedTask, context };
            errorOrigin = taskMessageOrigin(context.authorization.workbookName ?? errorOrigin.workbookName, issuedTask, requestMessageId);
          }
        } catch { /* Read-only/strong persistent paths remain available; no write fallback is created. */ }
      }
      if (!options.intentOverride) {
        const target = await inspectWpsAuthorizedTarget(turnSheetIndexes);
        sourceRequestCatalog.current = { prompt: text, conversationId: chatHistory.activeConversationId, target,
          objects: captureWpsObjectIdentity(getWpsApplication(), target.sheets.map(sheet => Number(sheet.id))) };
      }
      const result = await waitForPlanning(runWpsReadonlyTurn({
        application: getWpsApplication(),
        selectedSheetIndexes: turnSheetIndexes,
        prompt: text,
        images: sentImages,
        taskContext: options.taskContext ?? createAgentTaskContext(
          options.showUser === false ? resumeCarryRef.current?.originalPrompt ?? text : text,
          options.showUser === false ? resumeCarryRef.current?.confirmations ?? [] : []
        ),
        modelId: effectiveModelId || null,
        intentConfirmed: options.intentConfirmed,
        clarificationRound: options.clarificationRound,
        messageUnderstanding,
        intentOverride: options.intentOverride,
        conversation,
        signal: controller.signal,
        beforeRead: async () => {
          if (capturedNativeQuery) {
            if (!nativeReadonly.has(options.intentOverride!.turnId!)) throw new TargetConfirmationRequiredError();
            return;
          }
          if (!(await targetGuard.checkForAnalysis())) throw new TargetConfirmationRequiredError();
        },
        preparePlanningBridge: async (turnId) => {
          if (controller.signal.aborted || controllerRef.current !== controller) return false;
          const ready = await ensureWpsBridge(turnId, turnSheetIndexes, controller.signal, true, executionOwner);
          if (!ready || controller.signal.aborted || controllerRef.current !== controller) return false;
          preparedBridgeTurnId = turnId;
          return true;
        },
        onProgress: (update) => {
          if (controller.signal.aborted || controllerRef.current !== controller) return;
          // 意图阶段一旦拿到服务端 taskId 就记下：断线恢复要靠它查真实状态。
          recordPlanningProgress(update);
          setProgress(update);
          updateActivity(activity, readonlyActivityUpdate(update));
          recordPlanningResult(update);
          // The intent task id was bound before sending the planning request.
          // Progress must never resurrect an ended bridge.
          if (!update.bridgeTool) return;
          const turnId = update.turnId ?? turnIdRefForStream.current;
          if (!turnId || turnId !== preparedBridgeTurnId) return;
          if (sdkBridge.binding()?.sourceFingerprint === null && !sourceQueryFences.current.has(turnId)) {
            let pinned = false;
            try {
              pinned = sdkBridge.pinSourceFingerprint(turnId, wpsBridgeLiveContextRef.current());
            } catch { /* Do not expose host exception details. */ }
            if (!pinned) throw new Error("无法核对本轮来源，已停止规划；未执行工作簿写入。");
          }
          sdkBridge.handleProgressEvent(update);
        }
      }), controller.signal);
      controller.signal.throwIfAborted();
      if ("turnId" in result && result.turnId) errorOrigin = taskMessageOrigin(errorOrigin.workbookName, result.turnId, requestMessageId);
      headerFingerprint = await applyTurnResult(result, {
        activity,
        text,
        turnSheetIndexes,
        clarificationRound: options.clarificationRound ?? 0,
        images: sentImages
      });
    } catch (error) {
      if (controllerRef.current !== controller) return;
      const manualCancel =
        error instanceof DOMException &&
        error.name === "AbortError" &&
        cancelRequestedRef.current === controller;
      const manualPause =
        error instanceof DOMException &&
        error.name === "AbortError" &&
        pauseRequestedRef.current === controller;
      if (sentImages.length && !manualPause && !manualCancel) {
        setPendingImages(sentImages);
        restorePromptUnlessEdited(text);
      }
      if (error instanceof TargetConfirmationRequiredError) {
        endActivity(activity, "awaiting_input");
        restorePromptUnlessEdited(text);
      } else if (error instanceof DOMException && error.name === "AbortError") {
        endActivity(activity, manualPause ? "awaiting_input" : "cancelled");
        if (manualCancel) {
          setPrompt((current) => current.trim() === text ? "" : current);
          clearImages();
          cancelRequestedRef.current = null;
          rememberStoppedRetry();
        } else if (manualPause) {
          setPrompt((current) => current.trim() === text ? "" : current);
          clearImages();
          pauseRequestedRef.current = null;
          if (turnIdRefForStream.current) {
            const turnId = turnIdRefForStream.current;
            const cardId = rememberPlanningInterruption(turnId, text, turnSheetIndexes, options.clarificationRound ?? 0);
            await reconcileInterruptedTurn(turnId, text, turnSheetIndexes, cardId, false);
          } else {
            rememberEarlyPause();
          }
        } else append({ role: "system", text: "任务已停止；未确认的计划不会修改工作表。" });
      } else {
        endActivity(activity, "failed");
        lastTurnFailedRef.current = true;
        if (apiErrorCategory(error) === "local_service" && options.showUser !== false) restorePromptUnlessEdited(text);
        append({ role: "system", text: turnErrorMessage(error), taskOriginLabel: errorOrigin });
        /*
         * **断线恢复（CAP-02 第 4 条）。**
         *
         * 网络错误只说明"这条连接断了"，**不说明任务没跑**。此前这里直接提示
         * 用户重发需求 —— 而重发就是一次**全新的规划**：重复调用模型、重复读取，
         * 而服务端那条任务可能已经跑完、正在跑、或停在可续跑的检查点上。
         *
         * 正确顺序：拿着本轮已经用过的 `turnId` 去查真实状态，按状态给动作：
         *  - 已接收 / 运行中 / 已完成 / 有可续跑现场 → **明确不许重发**，
         *    把现状如实说给用户（已完成就把结果取回来，可续跑就给暂停卡）；
         *  - 只有服务端**明确说没有这条任务**（404）→ 才允许"重发需求"。
         */
        const interruptedTurnId = turnIdRefForStream.current;
        if (
          interruptedTurnId &&
          options.showUser !== false &&
          apiErrorCategory(error) === "local_service"
        ) {
          await reconcileInterruptedTurn(interruptedTurnId, text, turnSheetIndexes);
        }
      }
    } finally {
      /*
       * **只收自己的**。桥按"立桥那次执行"归属，controller 按对象归属。
       *
       * 旧写法把两者塞进同一个 `ownsTurn`：核对接管 controller 之后它就全假，
       * 于是本轮的桥永远不收 —— 迟到的读表进度又能把"可暂停"点亮，而这时本端
       * 已经没有可中止对象。活动在这里不参与（该函数每条出口都已经自己收过）。
       */
      settleExecution({
        owner: executionOwner,
        activity: null,
        activitySettled: true,
        outcome: "awaiting_input"
      });
    }
  };

  /**
   * 网络中断后核对原任务：**先查状态，再决定能不能重发**。
   *
   * 五态处理（与 `planningResumeDecision` 同一份判据，不另立一套）：
   *
   *  1. `completed` 且有结果 → 把结果接回处理链（`applyTurnResult`），
   *     **不重发**。用户要的东西其实已经算好了，只是回程断在半路。
   *  2. `running` → 明说仍在处理中，**不重发**（重发会与在跑的那一轮打架）。
   *  3. 可继续（`waiting_user` / 模型故障暂停）→ 落暂停卡，**不重发**。
   *  4. 有任务但不可继续 → 如实说明，**不重发**（重发也无济于事，且可能重复计费）。
   *  5. 服务端明确 404「没有这条任务」→ **这才允许**提示重新发送。
   *
   * 查询本身失败（后端仍未起）→ 保守处理：既不重发也不谎称任务不存在，
   * 只提示"稍后重试核对"。
   */
  // 中断只是客户端事实，不伪造服务端检查点。先留身份，再核对真实状态。
  const rememberPlanningInterruption = (
    turnId: string, text: string, indexes: readonly number[], round: number,
    sourceMessageId?: string
  ) => {
    pauseCarryRef.current = { turnId, originalPrompt: text, selectedSheetIndexes: [...indexes], clarificationRound: round };
    retainPlanningContext();
    const metadata: NonNullable<ChatMessage["planningPause"]> = {
      turnId, pauseType: "interrupted", reason: "已暂停接收进度，正在核对原任务；未写入工作表。",
      canContinue: false, action: "none", actionLabel: "核对任务状态", detail: "只查询原任务，不重发需求。",
      awaitingStatus: true, clientLastSequence: receivedSequence(turnId)
    };
    const id = sourceMessageId ?? append({ role: "assistant", text: "", planningPause: metadata,
      taskOriginLabel: taskMessageOrigin(planningTargetRef.current?.workbookName, turnId) });
    if (sourceMessageId) updateMessages((items) => items.map((item) => item.id === id ? { ...item, planningPause: metadata } : item));
    pendingInspectionMessageRef.current = id;
    setPlanningPause(null);
    setPlanningPauseReload({ turnId, checking: false, blockedReason: null, canRecheck: true });
    return id;
  };

  const checkOriginalPlanningTarget = async (indexes: readonly number[], analysisOnly = false) => {
    if (!(await targetGuard.check())) return false;
    const selected = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)].sort((a, b) => a - b);
    const original = [...indexes].sort((a, b) => a - b);
    let identityCheck: WpsIdentityCheck = "same";
    const recorded = planningTargetRef.current;
    if (recorded) {
      try { identityCheck = verifyWpsObjectIdentity(getWpsApplication(), recorded); }
      catch { identityCheck = "unknown"; }
    }
    if (JSON.stringify(selected) !== JSON.stringify(original) || identityCheck === "different") {
      append({ role: "system", text: "原任务的工作簿或授权范围已变化；不会继续旧任务或写入原表。请按当前范围重新生成预览。" });
      return false;
    }
    if (identityCheck === "unknown") {
      // Native proxies may be recreated on every host read. Explicit scope consent
      // permits analysis against the same evidence, never adoption of old writes.
      const recordedKey = recorded && wpsConfirmationTargetKey(recorded);
      if (analysisOnly && recordedKey && targetGuard.hasAnalysisConsent(recordedKey)) {
        try {
          if (await targetGuard.checkForAnalysis()) {
            const currentKey = wpsConfirmationTargetKey(captureWpsObjectIdentity(getWpsApplication(), indexes));
            if (currentKey === recordedKey && targetGuard.hasAnalysisConsent(recordedKey)) return true;
          }
        } catch { /* Unreadable evidence remains unverified. */ }
      }
      append({ role: "system", text: "暂时无法核实原任务的目标身份，不代表授权范围已变化。原任务已保留；请在数据范围中确认原工作簿与工作表后继续。" });
      return false;
    }
    return true;
  };

  const composerPausedMessage = [...messages].reverse().find((message) =>
    (message.planningPause && !message.planningPause.resolved &&
      (message.planningPause.awaitingStatus || message.planningPause.canContinue)) ||
    prePlanningPause.entries.some((entry) => entry.messageId === message.id &&
      entry.conversationId === chatHistory.activeConversationId));
  /*
   * 三种"继续"进**同一个恢复入口**，但入口不同层：
   *  - 独立 ▶ 按钮 → 直接走暂停卡（空提交不恢复任务）；
   *  - 在输入框里打「继续」「接着做」→ 仍交给意图理解（模型判语义）后落到
   *    同一条 `resumePlanningFromPause`，不在本地再写一套关键词分类。
   */
  const composerCanContinue = Boolean(composerPausedMessage);
  /*
   * 待回答问题的**当前身份**与它的选中状态。
   *
   * 选中只记在本地、按 `messageId` 绑定：换题/换对话后 `messageId` 变了，
   * 这份选中自动作废 —— 「旧问题不得重复提交」靠的是身份，不是清空时机。
   */
  const [resumeSelection, setResumeSelection] = useState<{ conversationId: string; messageId: string } | null>(null);
  const resumableMessages = messages.filter(message => message.clarification &&
    !resolvedOrCancelledOutcome(message) && resumableRecord(message) &&
    clarification?.messageId !== message.id);
  const interruptedClarificationMessage = resumableMessages.find(message =>
    resumeSelection?.conversationId === chatHistory.activeConversationId && resumeSelection.messageId === message.id)
    ?? resumableMessages[resumableMessages.length - 1] ?? null;
  const clarificationSelectedIndex =
    clarification && clarificationChoice?.messageId === clarification.messageId
      ? clarificationChoice.index
      : null;
  const answeringClarification =
    Boolean(clarification);
  /** 这道题的字段定义在消息上（`PendingClarification` 里只有选项）。 */
  const clarificationFields =
    (clarification
      ? messages.find((message) => message.id === clarification.messageId)?.clarification?.fields
      : undefined) ?? [];
  /**
   * 这道题"现在发送会提交什么"—— 也是"能不能发送"的**唯一**判据。
   * 与回答区里的预览行读同一个函数：不许一处算"还差几项"、另一处自己猜"够不够"。
   */
  const activeClarificationSubmission = clarificationSubmission({
    options: clarification?.options.map((option, index) => ({
      id: String(index), label: option.label, description: option.description,
      resolution: option.resolution
    })) ?? [],
    selected: clarificationSelectedIndex === null ? [] : [String(clarificationSelectedIndex)],
    freeText: prompt,
    fields: clarificationFields,
    fieldValues: clarificationFieldDrafts
  });
  /*
   * 按钮该长什么样，由**共享判据**决定（`pauseButtonState`，Excel 端读同一份）。
   *
   * 三件事在这里被显式分开，不再靠 `progress` 一个变量推断：
   *  - `taskRunning`：界面上确实有一条在执行（进度/写入）；
   *  - `controllerAlive`：真的存在一个没被 abort 的对象 —— **只有**它能让 ■ 成立；
   *  - `uninterruptible`：写入/回读期间不允许中断。
   *
   * 旧写法 `progress ? ■ : ↑` 的实际后果：`progress` 非空但没有可中止对象时，
   * 界面画出一个"能暂停"的按钮，点下去却静默返回。
   */
  /**
   * 主按钮该替**哪一条**规划暂停去核对。
   *
   * 与卡面读同一份事实（`messages[].planningPause`），不读"当前活跃暂停"就够 ——
   * 一次只读核对之后 `planningPause` 会被清空，卡却还在（那是历史记录），
   * 只看活跃态会让核对的入口凭空消失。
   *
   * 多条并存时取**最后一条**未收尾的：与恢复入口的选择规则（
   * `selectExecutionRecoveryEntry` 取最后一条）一致，绝不把多条合并成一个按钮。
   */
  const planningPauseTarget = (() => {
    if (planningPause) {
      const active = messages.find((message) => message.id === planningPause.sourceMessageId);
      if (active) return active;
    }
    return messages
      .filter((message) => message.planningPause && !message.planningPause.resolved &&
        (message.planningPause.awaitingStatus !== false || message.planningPause.canContinue))
      .at(-1);
  })();
  /**
   * **规划暂停**那一步（核对任务状态 / 继续分析）仍在右下角那颗主按钮上。
   *
   * 与写入恢复分开，是因为它们是两条不同的链路（`inspectPlanningMessage` /
   * `resumePlanningFromPause` vs `runWpsRecoveryAction`），而写入恢复的主操作
   * 已经搬进输入框 —— 同一颗按钮不能再替两条链路说话。
   *
   * `busy` 单独带出来，是为了**在飞行中禁用而不是让按钮消失**：消失会让用户以为
   * 点错了，再点一次就成了第二个请求。
   */
  const wpsPlanningPrimary = (() => {
    if (planningPause) {
      /*
       * 先看"当前这条暂停还能不能继续"：判据与卡面**同一条**（`view.canContinue`
       * 且 `action === continue_checkpoint`）。有的场景里主动态还在、对应消息却
       * 已经翻页/换会话了 —— 这时仍要以主动态为准，否则按钮会凭空消失。
       */
      const activeView = planningPause.view;
      const reloading =
        planningPauseReload?.checking === true && planningPauseReload.turnId === planningPause.turnId;
      if (activeView?.canContinue && activeView.action === "continue_checkpoint") {
        return { kind: "resume" as const, busy: reloading, label: activeView.actionLabel || "继续分析" };
      }
    }
    if (planningPauseTarget) {
      const meta = planningPauseTarget.planningPause!;
      const reloading =
        planningPauseReload?.checking === true && planningPauseReload.turnId === meta.turnId;
      const canRecheck = !(
        planningPauseReload?.turnId === meta.turnId &&
        planningPauseReload.checking === false &&
        planningPauseReload.canRecheck === false
      );
      if ((meta.awaitingStatus === true || meta.canContinue) && canRecheck) {
        return { kind: "reconcile" as const, busy: reloading, label: "核对任务状态" };
      }
    }
    return null;
  })();
  const composerPrimary = composerPrimaryAction({
    // 有图也算"有内容"：带图发送是常规操作，按钮不该还停在 ▶。
    hasInput: Boolean(prompt.trim() || pendingImages.length > 0),
    paused: composerCanContinue,
    taskRunning: progress !== null || writeProgress !== null,
    controllerAlive: Boolean(controllerRef.current && !controllerRef.current.signal.aborted),
    uninterruptible: hostStage !== null,
    pausing: pauseRequestState?.phase === "requesting",
    /*
     * 有待回答的问题时，"发送"发出去的是**回答**，不是新需求。
     * 判据在共享层（`composerPrimaryAction`），这里只把事实交过去。
     *
     * 写入恢复的「核对 / 继续执行」**不再喂这两个字段**（2026-11-02）：它们住在
     * 输入框里的恢复操作区（`RecoveryComposer`，判据 `recoveryComposerState`），
     * 一个动作只留一颗按钮。这里只留**规划暂停**那一步 —— 它是另一条链路
     * （`inspectPlanningMessage` / `resumePlanningFromPause`），没有搬。
     */
    needsReconcile: wpsPlanningPrimary?.kind === "reconcile",
    recoveryResume: wpsPlanningPrimary?.kind === "resume",
    /* 文案跟着**这一步属于什么**走：规划暂停有两种说法（核对任务状态 / 继续分析）。 */
    reconcileLabel: wpsPlanningPrimary?.kind === "reconcile" ? wpsPlanningPrimary.label : undefined,
    resumeLabel: wpsPlanningPrimary?.kind === "resume" ? wpsPlanningPrimary.label : undefined,
    answeringClarification: answeringClarification,
    /* "能不能提交"直接问共享判据，不在这里另算一遍（必填只填一半 ≠ 可以发送）。 */
    hasAnswerContent: activeClarificationSubmission.ok
  });
  /** 固定区域里用户**显式**切到了哪一件事（`ComposerActionDock` 的切换入口）。 */
  const [dockPinned, setDockPinned] = useState<Exclude<CurrentActionKind, "none"> | null>(null);
  /**
   * 这条恢复记录**是不是已经结束**（撤销确认 / 放弃 / 收尾）。
   *
   * 判据在共享层（`executionRecoveryTerminalReason`，Excel 读同一份）。终态不再占
   * 固定区域的主视图，也不进"还有 N 项" —— 它已经没有下一步可做。记录与材料都不删：
   * 归属的任务消息里留一条可展开的终态摘要。
   *
   * 边界（不许扩大）：待核对（在途未知）、可继续、需重新规划、普通 blocked（现场冲突 /
   * 执行权被占 / 来源变化）、证据不足都**不是**终态，照旧留在固定区域。
   */
  const wpsRecoveryTerminal = wpsRecovery
    ? executionRecoveryTerminalReason(wpsRecovery.verdict)
    : null;
  /**
   * 写入恢复待办**此刻住在哪**：输入框里的操作区，还是一行待办入口。
   *
   * 判据全在共享层（`recoveryComposerState`，Excel 读同一份），这里只交本端事实：
   *  - `choice`：用户显式选了哪一边（按「另提需求」，或从待办入口点回来），按
   *    `operationId` 记账 —— 换一次执行就自然失效；
   *  - `hasDraft`：输入框里有字或有图，**不抢**；
   *  - `composerBusyElsewhere`：在跑 / 审阅在等决定 / 一道澄清题在等回答。
   *
   * 目标（「继续后将写入「结果3!B2」」）来自 `descriptor.actions[nextActionIndex]`
   * 的真实 `sheet`/`range`；拿不到就 `null`，正文改说"还要执行剩余 N 步"。
   */
  const [recoveryComposerChoice, setRecoveryComposerChoice] = useState<{
    operationId: string;
    choice: "composer" | "recovery";
  } | null>(null);
  /**
   * 输入法**正在组合**（`compositionstart` → `compositionend` 之间）。
   *
   * 为什么它也算"有草稿"：组合期间浏览器可能还没把这段字提交到 `value`，于是
   * `prompt.trim()` 是空的、`pendingImages` 也是空的 —— 判据会认为"输入框是空的"，
   * 恢复待办就把 textarea 整块**卸载**掉，用户眼睁睁看着正在打的字没了。
   * 所以它和文字/附件同一档：只让恢复待办退成入口，不抢输入框。
   */
  const [composerComposing, setComposerComposing] = useState(false);
  /** 「查看详情」展开的是**哪一次**执行的折叠记录（换执行自动收起）。 */
  const [recoveryDetailsFor, setRecoveryDetailsFor] = useState<string | null>(null);
  const wpsRecoveryNextAction = (() => {
    const state = wpsRecovery?.state;
    const actions = state?.descriptor?.actions;
    if (!state || !Array.isArray(actions)) return null;
    const action = actions[state.nextActionIndex] as
      | { sheet?: unknown; range?: unknown }
      | undefined;
    const sheet = typeof action?.sheet === "string" ? action.sheet.trim() : "";
    if (!sheet) return null;
    const range = typeof action?.range === "string" ? action.range.trim() : "";
    return { sheet, range: range || null };
  })();
  /**
   * 这次计划的**全部动作位置**，按下标与账本游标对齐。
   *
   * 描述符里每条动作自带 `actionIndex`：按它落位，而不是按数组顺序 push ——
   * 顺序一旦与账本编号错开，「已写入第 1 步」就会指到隔壁那条动作上（指错表）。
   * 任何一条落不上（编号不是整数 / 空洞），整份退回 `null`：宁可只说步数，
   * 也不给一份错位的目标清单。
   */
  const wpsRecoveryTargets = (() => {
    const actions = wpsRecovery?.state?.descriptor?.actions;
    if (!Array.isArray(actions) || actions.length === 0) return null;
    const targets: { sheet: string; range: string | null; type: string }[] = [];
    for (const action of actions) {
      const index = Number.isInteger(action?.actionIndex) ? action!.actionIndex : -1;
      if (index < 0) return null;
      const sheet = typeof action?.sheet === "string" ? action.sheet.trim() : "";
      const range = typeof action?.range === "string" ? action.range.trim() : "";
      targets[index] = { sheet, range: range || null, type: typeof action?.type === "string" ? action.type : "" };
    }
    return targets.every(Boolean) ? targets : null;
  })();
  const wpsRecoveryFacts: RecoveryComposerFacts | null = wpsRecovery
    ? {
        verdict: wpsRecovery.verdict,
        nextActionIndex: wpsRecovery.state?.nextActionIndex ?? 0,
        totalActions: wpsRecovery.state?.totalActions ?? 0,
        nextTarget: wpsRecoveryNextAction,
        actions: wpsRecoveryTargets,
        busy: Boolean(wpsRecovery.checking || wpsRecovery.acting) || busy,
        choice:
          recoveryComposerChoice?.operationId === wpsRecovery.operationId
            ? recoveryComposerChoice.choice
            : null,
        hasDraft: Boolean(prompt.trim() || pendingImages.length > 0 || composerComposing),
        /*
         * 同 Excel：恢复动作**自己**这一下不算"输入框归别人"。WPS 的核对会置
         * `checking`，续跑会置 `acting` —— 那两种情况下操作区必须留在原地、按钮禁用，
         * 而不是把输入框换回普通 textarea。
         */
        composerBusyElsewhere:
          ((progress !== null || writeProgress !== null) &&
            !wpsRecovery?.checking &&
            !wpsRecovery?.acting) ||
          resultReviewNeedsDecision(resultReviewState) ||
          answeringClarification
      }
    : null;
  const wpsRecoveryComposer =
    wpsRecoveryFacts && wpsRecoveryTerminal === null
      ? recoveryComposerState(wpsRecoveryFacts)
      : null;
  const wpsRecoveryComposerMode = wpsRecoveryComposer?.mode === "recovery";
  const wpsRecoveryPendingEntry =
    wpsRecoveryComposer?.mode === "composer" ? wpsRecoveryComposer.entry : null;

  /**
   * 固定区域里"现在最该处理哪一件"—— 判据在共享层（`selectCurrentAction`，与 Excel 同一份）。
   *
   * 位置挪到操作区判据之后（2026-11-02）：`recovery` 这一档要能看见
   * `wpsRecoveryComposerMode` —— 输入区接管之后，同一件事**只画一处**，
   * 卡不再进固定区域，"待处理事项"里也不该多出一枚点了没内容的 chip。
   */
  const currentAction = selectCurrentAction(
    {
      /*
       * `review` = 审阅栏**在等你决定**（与组件读同一份判据）：纯状态行（未执行 /
       * 正在执行 / 需要核对）不参与主视图竞争，否则它会把要点的恢复卡挤成 chip。
       */
      review: !resultReviewState.conflict && !otherReviewBook && resultReviewNeedsDecision(resultReviewState),
      /*
       * 恢复：写入恢复卡 / 多候选 / 读不到 / 规划暂停卡 —— 都用**已经算好的事实**，
       * 不按"有没有某张卡"猜。终态（撤销/放弃/收尾）**一律不进固定区域**：摘要已经
       * 移到消息流的只读历史记录（有归属消息挂结果卡内、无归属消息单独一条），
       * 这里只剩非终态的恢复卡要占版面 —— 而操作区接管期间，那份版面也归操作区。
       */
      recovery:
        ((!wpsRecoveryComposerMode || Boolean(interruptedClarificationMessage)) &&
          Boolean(wpsRecovery) &&
          wpsRecoveryTerminal === null) ||
        Boolean(wpsRecoveryChoices) ||
        Boolean(wpsDiscoveryFailure) ||
        Boolean(planningPause),
      clarification: answeringClarification || Boolean(interruptedClarificationMessage),
      running: progress !== null || writeProgress !== null
    },
    dockPinned
  );
  const taskResumeComposerMode = Boolean(interruptedClarificationMessage) && currentAction.kind === "clarification" && !answeringClarification;
  const wpsRecoveryDetailsOpen = Boolean(
    wpsRecovery && recoveryDetailsFor === wpsRecovery.operationId
  );
  /** 主操作此刻的文案（卡面指路句要引用同一个名字，不另起一个叫法）。 */
  const wpsRecoveryPrimaryLabel = wpsRecoveryFacts
    ? recoveryComposerPrimaryLabel(wpsRecoveryFacts)
    : "";
  /** 过程卡/进度条上的「停止」：同一条判据，但不受输入影响。 */
  const cardPauseButton = executionPauseState({
    taskRunning: progress !== null || writeProgress !== null,
    controllerAlive: Boolean(controllerRef.current && !controllerRef.current.signal.aborted),
    uninterruptible: hostStage !== null
  });
  /** 写入/回读期间**禁止**中断：按钮据此置灰（其余"不可暂停"仍要给反馈，不置灰）。 */

  useEffect(() => {
    if (busy) return;
    const pending = pendingSupplementRef.current;
    if (!pending) return;
    pendingSupplementRef.current = null;
    if (pending.conversationId !== chatHistory.activeConversationId || pending.mode !== `${scopeSource}:${scopeMode}` ||
        !pending.target || checkAuthorizedTarget(pending.target, targetGuard.binding) !== "same") {
      append({ role: "system", text: "工作簿或授权范围已变化，补充要求未发送；请检查范围后重新发送。" });
      return;
    }
    void runTurn(pending.base && pending.base !== pending.text ? `${pending.base}；补充：${pending.text}` : pending.text,
      { displayText: pending.text, images: pending.images });
    // Dispatch is deliberately keyed to the old run's completion, never to draft edits.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [busy]);

  const submitComposer = async () => {
    /*
     * 有待回答的问题时，右下角那颗按钮发出去的是**回答**，不是新需求。
     * 取消本次任务后恢复普通输入，不按文字猜测用户是否换题。
     */
    if (answeringClarification) return submitClarificationAnswer();
    if (busy || preparingImages || (!prompt.trim() && pendingImages.length === 0)) return;
    return runTurn(prompt);
  };
  /**
   * 提交对**当前这道**澄清题的回答（唯一入口：右下角那颗主按钮 / 回车）。
   *
   * 三种内容按**同一份**共享判据的顺序取：字段 > 选项 > 自由输入
   * （`clarificationSubmission`）。这里只做分派，不自己重排顺序 ——
   * 两端读同一份，才不会出现"Excel 先看选项、WPS 先看文字"。
   */
  const submitClarificationAnswer = async () => {
    if (!clarification || busy) return;
    const fields = clarificationFields;
    const fieldValues = clarificationFieldDrafts;
    const freeText = prompt.trim();
    const submission = activeClarificationSubmission;
    if (!submission.ok) {
      // 必填没填完 / 什么都没选：一个字节都不发，原因说清楚。
      append({ role: "system", text: submission.reason });
      return;
    }
    if (clarification.messageOnly) {
      const card = messages.find((message) => message.id === clarification.messageId)?.clarification;
      if (card?.status !== "pending") return;
      const answer = submission.kind === "option"
        ? submission.options.map((option) => option.resolution).join("\n") : submission.answer;
      const nextPrompt = `${clarification.originalPrompt}\n已回答问题：${card.question}\n回答：${answer}`;
      updateMessages((items) => items.map((item) => item.id === clarification.messageId && item.clarification
        ? { ...item, clarification: { ...item.clarification, status: "resolved", answer: submission.answer } } : item));
      append({ role: "user", text: submission.answer });
      setClarification(null); setClarificationChoice(null); setPrompt(""); setClarificationFieldDrafts({});
      await runTurn(nextPrompt, { showUser: false, images: [], messageOnlyContinuation: true });
      return;
    }
    setClarificationFieldDrafts({});
    setPrompt("");
    setClarificationChoice(null);
    if (submission.kind === "fields") {
      // 字段答案的拼法只有一份：共享层 `clarificationSubmission`，不在这里另拼一遍。
      await resolveClarificationWithText(submission.answer);
      return;
    }
    if (submission.kind === "option") {
      const index = Number(submission.options[0]?.id);
      if (!Number.isInteger(index)) return;
      /*
       * 选了选项又写了补充：两句话都要留下。只走 `resolveClarification(index)`
       * 会把用户写的那句丢掉（它提交的是 `option.resolution`）。
       */
      if (freeText) {
        await resolveClarificationWithText(`${submission.options[0].resolution}\n补充：${freeText}`);
        return;
      }
      await resolveClarification(index);
      return;
    }
    await resolveClarificationWithText(submission.answer);
  };
  /** 选中/取消一个快捷选项。只改本地选中态 —— 提交发生在「发送」那一刻。 */
  const toggleClarificationChoice = (index: number) => {
    if (!clarification) return;
    const messageId = clarification.messageId;
    setClarificationChoice((current) =>
      current?.messageId === messageId && current.index === index ? null : { messageId, index }
    );
  };
  /**
   * 主按钮按下去之后**唯一**的分派点（按钮点击与回车都走这里）。
   * 点击和回车各写一套 if 就会重演"同一位置两种行为"，用户只能靠试。
   */
  const [queuedSupplement, setQueuedSupplement] = useState<QueuedSupplement | null>(null);
  const queuedSupplementTargetRef = useRef<typeof targetGuard.binding>(null);
  const manualStopFlagRef = useRef(false);

  const wpsScopeSignature = `${scopeSource}:${scopeMode}`;
  const wpsTaskRunning = progress !== null || writeProgress !== null;
  const queuedSupplementTargetSame =
    scopeSource === "folder"
      ? true
      : Boolean(
          queuedSupplementTargetRef.current &&
          targetGuard.binding &&
          checkAuthorizedTarget(queuedSupplementTargetRef.current, targetGuard.binding) === "same"
        );
  const queuedSupplementDecision = decideQueuedSupplementDispatch({
    queued: queuedSupplement,
    taskRunning: wpsTaskRunning || busy,
    currentConversationId: chatHistory.activeConversationId,
    currentScopeSignature: wpsScopeSignature,
    targetSame: queuedSupplementTargetSame,
    awaitingReview: resultReviewNeedsDecision(resultReviewState),
    awaitingClarification: answeringClarification,
    awaitingRecovery: Boolean(wpsRecoveryComposerMode || taskResumeComposerMode),
    lastTurnStoppedOrFailed: manualStopFlagRef.current
  });
  const queuedSupplementHoldHint =
    queuedSupplementDecision.action === "hold_for_review" ||
    queuedSupplementDecision.action === "hold_scope_changed" ||
    queuedSupplementDecision.action === "hold_blocked"
      ? queuedSupplementDecision.hint
      : null;

  const enqueueCurrentSupplement = () => {
    const clean = prompt.trim();
    if (!clean) return;
    queuedSupplementTargetRef.current = targetGuard.binding;
    manualStopFlagRef.current = false;
    setQueuedSupplement((prev) =>
      enqueueSupplement(prev, {
        text: clean,
        conversationId: chatHistory.activeConversationId,
        scopeSignature: wpsScopeSignature
      })
    );
    setPrompt("");
  };

  const editQueuedSupplement = () => {
    const pulled = pullSupplementIntoDraft(queuedSupplement, prompt);
    if (!pulled) return;
    setQueuedSupplement(null);
    manualStopFlagRef.current = false;
    setPrompt(pulled.nextDraft);
    window.requestAnimationFrame(() => composerInputRef.current?.focus());
  };

  const withdrawQueuedSupplement = () => {
    setQueuedSupplement(null);
  };

  useEffect(() => {
    if (queuedSupplementDecision.action !== "dispatch") return;
    const nextText = queuedSupplementDecision.text;
    setQueuedSupplement(null);
    manualStopFlagRef.current = false;
    void runTurn(nextText);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [queuedSupplementDecision.action]);

  const invokeComposerPrimary = async (invoke: NonNullable<PrimaryActionInvoke>) => {
    if (taskResumeComposerMode) return; // Recovery owns the input; stale send/Enter cannot create a new task.
    if (invoke === "answer") return submitClarificationAnswer();
    if (invoke === "pause") {
      manualStopFlagRef.current = true;
      return pauseCurrentTurn("composer");
    }
    if (invoke === "supplement") {
      enqueueCurrentSupplement();
      return;
    }
    if (invoke === "resume") {
      manualStopFlagRef.current = false;
      if (planningPause?.view?.canContinue && planningPause.view.action === "continue_checkpoint") {
        return resumePlanningFromPause(planningPause);
      }
      return resumeComposerTask();
    }
    if (invoke === "reconcile") {
      const paused = planningPauseTarget;
      if (paused) await inspectPlanningMessage(paused);
      return;
    }
    manualStopFlagRef.current = false;
    await submitComposer();
  };
  /** 输入框下方提示的**唯一**来源：只描述回车会发生什么，跟着同一份判据走。 */
  const composerHint =
    answeringClarification
      ? "选择一项或填写其他，发送后继续"
      : composerPrimary.kind === "pausing"
        ? "正在停止当前处理…"
        : composerPrimary.kind === "pause" && composerPrimary.disabled
          ? (composerPrimary.reason ?? "正在处理，请稍候")
          : composerPrimary.kind === "send-supplement"
            ? "按 Enter 收作待补充 · 点 ■ 停止当前任务"
            : queuedSupplement && wpsTaskRunning
              ? "按 ↑ 键可快速取回编辑上方待补充 · 按 Esc 停止当前任务"
              : resultReviewState.phase === "reviewing" && !resultReviewState.pending
                ? reviewMarkOnAnotherBook
                  ? "请返回原工作簿审阅结果"
                  : "等待审阅结果：可确认变更、放弃变更或打开双视图"
                : busy
                  ? ""
                  : "Enter 发送 · Shift + Enter 换行 · 可粘贴截图";
  /**
   * 宿主侧**额外**的禁用条件（判据本身不认为它该禁用），每条都带原因。
   *
   * 注意**不按 `busy` 置灰**：`busy` 的时候主按钮可能就是 ■（暂停），
   * 以前"忙碌就禁用整颗按钮"的结果是运行中根本没地方暂停。
   */
  const composerPrimaryBlocked =
    preparingImages
      ? "图片还在处理，稍候再发送"
      : pendingImages.length > 0 && !selectedModel?.supportsVision
        ? "当前模型不支持图片：先切换到支持视觉的模型再发送"
        : composerPrimary.invoke === "send" && selectedSheetIndexes.length === 0
          ? "先在数据范围里勾选工作表"
          : /*
             * 规划暂停那一步在飞：禁用并说明，而不是让用户连点出第二个请求。
             * （写入恢复的"正在核对…/正在继续…"由操作区自己的按钮表达。）
             */
            wpsPlanningPrimary?.busy
            ? "正在核对任务状态，稍候…"
            : null;
  const resumeComposerTask = async () => {
    if (busy || preparingImages || !composerPausedMessage || pauseRequestState?.phase === "requesting") return;
    const early = prePlanningPause.pendingEntries().find((entry) =>
      entry.messageId === composerPausedMessage.id && entry.conversationId === chatHistory.activeConversationId);
    if (early) await restartEarlyAnalysis(early.id);
    else await continuePlanningMessage(composerPausedMessage);
  };

  const restartEarlyAnalysis = async (id: string) => {
    const issued = controllerRef.current;
    const entry = prePlanningPause.pendingEntries().find((item) => item.id === id);
    if (busy || preparingImages) return;
    if (pendingPlan) {
      append({ role: "system", text: "请先确认或取消当前写入计划，再继续原需求。" });
      return;
    }
    if (entry?.data.images.length && !selectedModel?.supportsVision) {
      setImageError("原需求包含图片，请切换到支持视觉输入的模型后继续。");
      setModelMenuOpen(true);
      return;
    }
    await prePlanningPause.restart(id, chatHistory.activeConversationId, `${scopeSource}:${scopeMode}`,
      async () => {
        if (!(await targetGuard.check())) return null;
        return inspectWpsAuthorizedTarget(scopeMode === "auto" ? null : selectedSheetIndexes);
      },
      async (saved) => {
        await runTurn(saved.prompt, { images: saved.images, taskContext: saved.taskContext,
          messageUnderstanding: saved.messageUnderstanding, activityMessageId: saved.activityMessageId, restartingAnalysis: true });
      }, () => controllerRef.current === issued);
  };

  const retryStoppedTurn = async (message: ChatMessage) => {
    const promptToRetry = message.retryPrompt?.trim();
    if (!promptToRetry || busy || preparingImages) return;
    const savedImages = stoppedRetryImagesRef.current.get(message.id) ?? [];
    if (savedImages.length > 0 && !selectedModel?.supportsVision) {
      setImageError("原需求包含图片，请切换到支持视觉输入的模型后重试。");
      setModelMenuOpen(true);
      return;
    }
    stoppedRetryImagesRef.current.delete(message.id);
    manualStopFlagRef.current = false;
    const msgIndex = messages.findIndex((item) => item.id === message.id);
    const hasLaterUserMessage =
      msgIndex >= 0 && messages.slice(msgIndex + 1).some((item) => item.role === "user");
    updateMessages((items) =>
      items.map((item) => (item.id === message.id ? { ...item, retryPrompt: undefined } : item))
    );
    await runTurn(promptToRetry, {
      images: savedImages,
      retryingStoppedTurn: !hasLaterUserMessage
    });
  };

  const cancelPausedWpsTask = (targetMessage: ChatMessage) => {
    if (busy || preparingImages) return;
    pauseRequestGenerationRef.current += 1;
    setPauseRequestState(null);

    const earlyEntry = prePlanningPause.entries.find(
      (entry) =>
        entry.messageId === targetMessage.id &&
        entry.conversationId === chatHistory.activeConversationId
    );
    if (earlyEntry) {
      if (earlyEntry.data.images.length > 0) {
        stoppedRetryImagesRef.current.set(targetMessage.id, [...earlyEntry.data.images]);
      }
      prePlanningPause.discard(earlyEntry.id);
      updateMessages((items) =>
        items.map((item) =>
          item.id === targetMessage.id
            ? {
                ...item,
                retryPrompt: earlyEntry.data.prompt,
                activityLog: item.activityLog
                  ? {
                      ...item.activityLog,
                      outcome: "cancelled",
                      connectionState: undefined,
                      connectionMessage: undefined,
                      steps: item.activityLog.steps.map((step) =>
                        step.status === "completed"
                          ? step
                          : { ...step, status: "cancelled", note: "已取消" }
                      )
                    }
                  : item.activityLog
              }
            : item
        )
      );
      return;
    }

    const metadata = targetMessage.planningPause;
    if (metadata && !metadata.resolved) {
      const saved = planningContextsRef.current.get(metadata.turnId);
      const fallbackUserPrompt =
        [...messages]
          .slice(0, Math.max(0, messages.findIndex((item) => item.id === targetMessage.id)))
          .reverse()
          .find((item) => item.role === "user")
          ?.text?.trim() ?? "";
      const origPrompt =
        saved?.carry?.originalPrompt ||
        (pauseCarryRef.current?.turnId === metadata.turnId ? pauseCarryRef.current.originalPrompt : "") ||
        (planningPause?.turnId === metadata.turnId ? planningPause.originalPrompt : "") ||
        fallbackUserPrompt;
      void pausePlanningTask(metadata.turnId).catch(() => {});
      setPlanningPause(null);
      setPlanningPauseReload(null);
      const targetActivityMsg = [...messages]
        .slice(0, messages.findIndex((item) => item.id === targetMessage.id) + 1)
        .reverse()
        .find((item) => Boolean(item.activityLog));
      const retryHolderId = targetActivityMsg?.id ?? targetMessage.id;
      updateMessages((items) =>
        items.map((item) => {
          const isPauseCard = item.id === targetMessage.id && item.planningPause;
          const isActivityCard = item.id === retryHolderId;
          if (!isPauseCard && !isActivityCard) return item;
          return {
            ...item,
            ...(isPauseCard
              ? {
                  planningPause: {
                    ...item.planningPause!,
                    resolved: true,
                    canContinue: false,
                    awaitingStatus: false,
                    terminalReason: "已取消"
                  }
                }
              : {}),
            ...(isActivityCard && origPrompt ? { retryPrompt: origPrompt } : {}),
            ...(isActivityCard && item.activityLog
              ? {
                  activityLog: {
                    ...item.activityLog,
                    outcome: "cancelled",
                    connectionState: undefined,
                    connectionMessage: undefined,
                    steps: item.activityLog.steps.map((step) =>
                      step.status === "completed"
                        ? step
                        : { ...step, status: "cancelled", note: "已取消" }
                    )
                  }
                }
              : {})
          };
        })
      );
    }
  };

  const continuePlanningMessage = async (message: ChatMessage) => {
    const pause = await inspectPlanningMessage(message);
    if (pause) await resumePlanningFromPause(pause);
  };

  const inspectPlanningMessage = async (message: ChatMessage): Promise<NonNullable<typeof planningPause> | undefined> => {
    const metadata = message.planningPause;
    if (!metadata || metadata.resolved || invalidPlanningTurnsRef.current.has(metadata.turnId) || planningInspectionRef.current || resumingPauseRef.current) return;
    retainPlanningContext();
    const saved = planningContextsRef.current.get(metadata.turnId);
    if (saved && saved.conversationId === chatHistory.activeConversationId) {
      pauseCarryRef.current = saved.carry;
      planningTargetRef.current = saved.target;
      taskIdRef.current = saved.taskId;
      streamCursorRef.current = saved.cursor;
      resumeRequestRef.current = saved.resumeIdentity;
    }
    const carry = pauseCarryRef.current?.turnId === metadata.turnId ? pauseCarryRef.current : null;
    if (!carry) {
      // History without live ownership can still be queried, but never adopted
      // using the current workbook/sheet selection as if it belonged to the old task.
      const inspection = new AbortController();
      planningInspectionRef.current = inspection;
      controllerRef.current = inspection;
      setPlanningPause(null);
      setPlanningPauseReload({ turnId: metadata.turnId, checking: true, blockedReason: null });
      setProgress({ stage: "answering", message: "正在查询原任务状态…" });
      let continuation: NonNullable<typeof planningPause> | undefined;
      try {
        const status = await inspectWpsPlanningTask(metadata.turnId, inspection.signal);
        if (inspection.signal.aborted || planningInspectionRef.current !== inspection) return;
        const view = wpsPlanningResumeView(status);
        if (view.canContinue && view.action === "continue_checkpoint") {
          // Same admission as reopening the pane: the server has a checkpoint,
          // but the eventual POST must still verify freshly read identity/scope/source.
          pauseCarryRef.current = null;
          planningTargetRef.current = null;
          streamCursorRef.current = { turnId: metadata.turnId, sequence: metadata.clientLastSequence ?? 0 };
          continuation = { turnId: metadata.turnId, payload: planningPauseFromStatus(status, null),
            view, originalPrompt: "", sourceMessageId: message.id };
          setPlanningPause(continuation);
        }
        const reason = status.status === "running" ? "原任务仍在服务端处理中。"
          : status.status === "completed" ? "原任务已完成。"
          : "已查询原任务状态。";
        updateMessages((items) => items.map((item) => item.id === message.id && item.planningPause
          ? { ...item, planningPause: { ...item.planningPause,
              reason: `${reason}本机缺少原任务的目标上下文，未继续、未写入。` } } : item));
      } catch {
        if (!inspection.signal.aborted && planningInspectionRef.current === inspection) {
          updateMessages((items) => items.map((item) => item.id === message.id && item.planningPause
            ? { ...item, planningPause: { ...item.planningPause,
                reason: "暂时无法查询原任务状态；请稍后核对，不要重复发送原需求。" } } : item));
        }
      } finally {
        if (planningInspectionRef.current === inspection) {
          planningInspectionRef.current = null;
          if (controllerRef.current === inspection) controllerRef.current = null;
          setPlanningPauseReload({ turnId: metadata.turnId, checking: false, blockedReason: null, canRecheck: true });
          setProgress(null);
        }
      }
      return !inspection.signal.aborted ? continuation : undefined;
    }
    pendingInspectionMessageRef.current = message.id;
    return await reconcileInterruptedTurn(metadata.turnId, carry.originalPrompt, carry.selectedSheetIndexes, message.id);
  };

  // Check the original target before reconnecting either a running or checkpointed task.
  const preparePlanningBridge = async (
    turnId: string,
    status: WpsPlanningTaskStatus,
    sheetIndexes: readonly number[],
    signal: AbortSignal,
    /**
     * 立桥的那次执行。桥立起来之后**只由它关闭** —— 核对把 controller 接走时，
     * 这个身份不会跟着变。
     */
    owner: string
  ) => {
    if (!(await checkOriginalPlanningTarget(sheetIndexes, true))) {
      return null;
    }
    if (signal.aborted) throw new DOMException("Aborted", "AbortError");
    /*
     * **现场证据必须此刻现读**，而且要与交给桥的是同一份。
     *
     * 之前这里写的是"读不到就不声称核实过（字段省略）"，而服务端当时也确实
     * 允许省略 —— 两边合起来就是"读不到宿主也能继续"。现在证据是协议必填，
     * 读不到就**停下来**：
     *
     * - 工作簿身份用 `wpsWorkbookIdentity(fullName)`，不拿文件名兜底；
     * - 授权成员取"建卡时记下的授权表序号"过滤出的名字（与桥绑定的范围一致）；
     * - 来源指纹三态由共享层判定，"读取失败"不会退化成"尚未采集"。
     *
     * `createWpsBridgeLiveContext` 一次读齐这三项，正是桥在绑定/执行前复核时
     * 用的**同一个读取器** —— 证据与绑定不同源，迟早对不上。
     */
    let live: ReturnType<typeof createWpsBridgeLiveContext> | null = null;
    try {
      live = createWpsBridgeLiveContext(getWpsApplication(), sheetIndexes);
    } catch {
      live = null;
    }
    if (!live) {
      setPlanningPauseReload({ turnId, checking: false,
        blockedReason: "读取当前工作簿现场失败。", canRecheck: true });
      append({
        role: "system",
        text: "读取当前工作簿现场失败，无法确认是否仍是原任务那一份，已停止本次继续；原表未写入。"
      });
      return null;
    }
    const evidenceResult = await buildPlanningContinuationEvidence({
      workbookIdentity: live.workbookIdentity,
      authorizedSheetNames: live.authorizedSheetNames,
      // 服务端从检查点判定；缺省按"需要核实"处理。
      sourceRequired: status.continuation?.sourceVerificationRequired !== false,
      readSourceFingerprint: () => live!.sourceFingerprint
    });
    if (!evidenceResult.ok) {
      setPlanningPauseReload({ turnId, checking: false,
        blockedReason: PLANNING_EVIDENCE_FAILURE_MESSAGES[evidenceResult.failure], canRecheck: true });
      append({ role: "system", text: PLANNING_EVIDENCE_FAILURE_MESSAGES[evidenceResult.failure] });
      return null;
    }
    const evidence = evidenceResult.evidence;
    if (status.sourceFingerprintSheets?.length && JSON.stringify([...status.sourceFingerprintSheets].sort()) !==
        JSON.stringify([...evidence.authorizedSheetNames].sort())) {
      append({ role: "system", text: "原任务的授权工作表范围已变化，未接回读表工具。" });
      return null;
    }
    const expectedFingerprint = status.sourceFingerprint ??
      (sdkBridge.binding()?.taskId === turnId ? sdkBridge.binding()?.sourceFingerprint : null);
    if (
      evidence.sourceVerification === "verified" &&
      expectedFingerprint &&
      evidence.sourceFingerprint !== expectedFingerprint
    ) {
      let stopped = false;
      try {
        if (!status.sourceInvalidationKey) throw new Error("Missing checkpoint identity");
        const receipt = await notifyPlanningSourceInvalidated({
          turnId, hostId: "wps-et", expectedRevision: status.revision,
          workbookIdentity: evidence.workbookIdentity, authorizedSheetNames: evidence.authorizedSheetNames,
          checkpointSourceFingerprint: expectedFingerprint, checkpointKey: status.sourceInvalidationKey,
          sourceVerification: "verified", sourceFingerprint: evidence.sourceFingerprint ?? null,
        }, signal);
        stopped = receipt.invalidated;
      } catch { /* An unknown receipt does not make the paused task terminal. */ }
      if (signal.aborted || controllerRef.current?.signal !== signal) return null;
      if (invalidPlanningTurnsRef.current.has(turnId)) return null;
      if (stopped) {
        invalidPlanningTurnsRef.current.add(turnId);
        updateMessages((items) => items.map((item) => item.planningPause?.turnId === turnId
          ? { ...item, planningPause: { ...item.planningPause, resolved: true, terminalCode: "SOURCE_CHANGED",
              terminalReason: SOURCE_CHANGED_TASK_STOPPED, reason: SOURCE_CHANGED_TASK_STOPPED,
              canContinue: false, awaitingStatus: false, detail: SOURCE_CHANGED_TASK_STOPPED } } : item));
        setPlanningPause((current) => current?.turnId === turnId ? null : current);
        setPlanningPauseReload((current) => current?.turnId === turnId ? null : current);
      } else {
        setPlanningPauseReload({turnId, checking:false, canRecheck:true,
          blockedReason:"来源已变化，尚未确认服务端停止状态。请重新核对。"});
      }
      append({role:"system",text:stopped ? SOURCE_CHANGED_TASK_STOPPED : "来源已变化，原任务未继续；停止状态尚未确认，可重试核对。"});
      return null;
    }
    /*
     * **继续之前先把桥立起来。** 上一轮收尾时桥已 `end()`，绑定虽然还在（结果
     * 按引用取值要用），但已不能服务。少了这一步，续跑里模型发出的读表指针会被
     * 交给一条已收尾的桥，谁也不再轮询，最后只能等服务端超时。
     */
    const bridgeReady = await ensureWpsBridge(turnId, sheetIndexes, signal, false, owner);
    if (!bridgeReady) {
      /*
       * **桥没立起来就不发续跑请求。**
       *
       * 以前这里只把 `bridgeReady` 用在"进度事件要不要交给桥"上，请求照发：
       * 服务端一发出 `bridgeTool` 指针就没人接，模型干等到超时，而界面上看起来
       * 续跑是"成功"的 —— 因为 `resumeWpsPlanning` 真的返回了。
       *
       * `ensureLive` 返回 false 只有一种含义：这一次建立没有成立（初始化期间被
       * 取消、被收尾，或被另一轮取代）。不发送才是如实。
       */
      if (signal.aborted) throw new DOMException("Aborted", "AbortError");
      const notice = "本机读表桥没有为本次继续建立起来，没有发送继续请求；任务现场已保留，可以稍后再继续。";
      setPlanningPauseReload({
        turnId,
        checking: false,
        blockedReason: notice,
        canRecheck: true
      });
      append({ role: "system", text: notice });
      return null;
    }
    return evidence;
  };

  const completePlanningAttachment = (activity: ReturnType<typeof beginActivity>) => {
    updateActivity(activity, { id: "planning.attach", label: "已接回原任务进度", phase: "planning", status: "completed" });
  };

  // Replay only unseen committed events into the current reply segment.
  const tailRunningTurn = async (
    turnId: string,
    sourceMessageId: string | undefined,
    current: () => boolean,
    signal: AbortSignal
  ): Promise<"settled" | "timeout"> => {
    const activity = resumeTaskActivity(turnId, sourceMessageId);
    let cursor = receivedSequence(turnId);
    const deadline = Date.now() + RUNNING_TAIL_MAX_MS;
    let handedOff = false;
    try {
      await waitForPlanning(sdkBridge.pollPending(), signal);
      for (;;) {
        if (!current()) return "timeout";
        let page: WpsPlanningTaskEvents;
        try {
          page = await waitForPlanning(getWpsPlanningTaskEvents(turnId, cursor, signal), signal);
        } catch {
          // 读不到就停下：断线不等于可以重发需求，也不等于任务已经结束。
          return "timeout";
        }
        if (!current()) return "timeout";
        completePlanningAttachment(activity);
        for (const event of page.events) {
          if (!acceptsPlanningReplay(turnId, cursor, event)) continue;
          // 事件序号只前进不后退；重复/乱序帧由共享时间线层自己挡。
          cursor = Math.max(cursor, event.sequence);
          const progressEvent = wpsProgressFromTaskEvent(turnId, event);
          recordPlanningProgress(progressEvent);
          recordPlanningResult(progressEvent);
          updateActivity(activity, readonlyActivityUpdate(progressEvent));
          sdkBridge.handleProgressEvent(progressEvent);
        }
        if (!page.active) {
          // 任务已经不在跑了：成功就让下游的"取回结果"路径收尾（它会把结果接进
          // 同一条时间线）；失败/暂停则在这里如实收尾，不留一条"进行中"。
          if (page.status !== "completed") {
            endActivity(activity, page.status === "waiting_user" ? "awaiting_input" : "warning");
          }
          handedOff = page.status === "completed";
          return "settled";
        }
        if (Date.now() >= deadline) return "timeout";
        await waitForPlanning(new Promise((resolve) => setTimeout(resolve, RUNNING_TAIL_INTERVAL_MS)), signal);
      }
    } finally {
      if (!handedOff) endActivity(activity, "awaiting_input");
    }
  };

  const reconcileInterruptedTurn = async (
    turnId: string,
    text: string,
    turnSheetIndexes: readonly number[],
    sourceMessageId?: string,
    /**
     * 发现原任务**仍在服务端跑**时，是否把已落盘的进度接回那张过程卡。
     *
     * 默认接回（用户点了"继续分析 / 核对任务状态"，他就是要看原任务现在到哪了）。
     * 但**暂停之后那一次自动核对要传 false**：用户刚按下暂停，服务端任务还在跑，
     * 这时去轮询补发等于把"已暂停"悄悄变成"其实还在进行中"，还会把这次核对卡住
     * 最多一个补发上限。暂停只该留下一条简短的真实状态。
     */
    attachRunning = true
  ): Promise<NonNullable<typeof planningPause> | undefined> => {
    if (planningInspectionRef.current) return;
    const inspection = new AbortController();
    /*
     * 核对是**独立的一次执行**：它接管 `controllerRef`，但不接管别人开的活动。
     * 身份贴着 controller 走（`tagControllerOwner`），于是发起核对的那次续跑回来
     * 时能看清"controller 已经换人了"，而不是把所有收尾一起放弃。
     */
    const inspectionOwner = newExecutionId("inspect");
    tagControllerOwner(inspection, inspectionOwner);
    let attachedBridge = false;
    planningInspectionRef.current = inspection;
    controllerRef.current = inspection;
    if (!sourceMessageId) {
      rememberPlanningInterruption(turnId, text, turnSheetIndexes, 0);
      sourceMessageId = pendingInspectionMessageRef.current ?? undefined;
    }
    const current = () => !inspection.signal.aborted && planningInspectionRef.current === inspection;
    const settleInspection = (reason: string | null, canRecheck: boolean) => {
      setPlanningPauseReload({ turnId, checking: false, blockedReason: reason, canRecheck });
    };
    const replaceCard = (metadata: NonNullable<ChatMessage["planningPause"]>) => {
      updateMessages((items) => items.map((item) => item.id === sourceMessageId ? { ...item, planningPause: metadata } : item));
    };
    setPlanningPause(null);
    setPlanningPauseReload({ turnId, checking: true, blockedReason: null });
    setProgress({ stage: "answering", message: "正在核对原任务的真实进度…" });
    try {
      /*
       * 最多两轮：第一轮如果发现原任务**还在服务端跑**，就把已落盘的事件接回原来
       * 那张过程卡（`tailRunningTurn`），等它结束后再判一次状态，走"取回结果"或
       * "从检查点续跑"这两条既有分支 —— 不再只是回一句"稍后核对"。
       */
      let status: WpsPlanningTaskStatus | null = null;
      for (let attempt = 0; ; attempt += 1) {
        try {
          status = await waitForPlanning(inspectWpsPlanningTask(turnId, inspection.signal), inspection.signal);
          if (!current()) return;
        } catch (error) {
          if (!current()) return;
          /*
           * 区分两件事：**服务端说没有这条任务**（404，可以重发）与
           * **读不到服务端**（后端没起，禁止重发 —— 那只是把同样的失败再跑一遍）。
           * 只有前者才放行"重新发送"。
           */
          const notFound =
            error instanceof ApiRequestError &&
            (error.status === 404 || error.code === "PLANNING_TASK_NOT_FOUND");
          append({
            role: "system",
            text: notFound
              ? "服务端没有这条任务的记录，可以重新发送需求。本次未修改工作表。"
              : "连接中断，且暂时读不到该任务的真实进度。请先确认本地 AI 服务已启动，稍后重试核对；在核对清楚之前请不要重复发送同一需求，以免与原任务重复规划。"
          });
          if (notFound) replaceCard({ turnId, pauseType: "interrupted", reason: "服务端没有该任务记录，不能从检查点继续。",
            canContinue: false, action: "none", actionLabel: "", detail: "原需求保留在对话中；如需处理请重新开始任务。",
            awaitingStatus: false, clientLastSequence: receivedSequence(turnId) });
          settleInspection(notFound ? "服务端没有该任务记录，不能从检查点继续。" : "暂时读不到原任务状态，请稍后核对。", !notFound);
          return;
        }
        if (status.status !== "running" || attempt > 0 || !attachRunning) break;
        // 原任务仍在跑：先把进度接回来（不重发、不重新规划），再判一次。
        setProgress({ stage: "answering", message: "原任务仍在服务端处理中，正在接回进度…" });
        if (!(await preparePlanningBridge(turnId, status, turnSheetIndexes, inspection.signal, inspectionOwner)) || !current()) return;
        attachedBridge = true;
        const attached = await tailRunningTurn(turnId, sourceMessageId, current, inspection.signal);
        if (!current()) return;
        if (attached === "settled") continue;
        settleInspection("原任务仍在服务端处理中；稍后核对，不重复规划。", true);
        replaceCard({ turnId, pauseType: "interrupted", reason: "原任务仍在服务端处理中；进度已接回，稍后核对，不重复规划。",
          canContinue: false, action: "none", actionLabel: "核对任务状态", detail: "只查询原任务，不重发需求。",
          awaitingStatus: true, clientLastSequence: receivedSequence(turnId) });
        return;
      }
      if (!status) return;
      const view = wpsPlanningResumeView(status);
      if (status.status === "completed" && !attachRunning) {
        const reason = "原任务已完成，结果已保留；继续时取回结果。";
        replaceCard({ turnId, pauseType: "interrupted", reason, canContinue: false,
          action: "none", actionLabel: "核对任务状态", detail: reason, awaitingStatus: true,
          clientLastSequence: receivedSequence(turnId) });
        settleInspection(reason, true);
        return;
      }
      if (status.status === "completed" && status.result) {
        // Structural deletion normally enters the checkpoint writer immediately.
        // A status query is not permission to invoke that writer.
        if (status.result.kind === "plan" && isWorksheetDeletion(status.result.plan)) {
          const reason = "原任务已生成删除方案；本次仅查询状态，未执行删除。";
          replaceCard({ turnId, pauseType: "interrupted", reason, canContinue: false,
            action: "none", actionLabel: "", awaitingStatus: false,
            detail: "删除方案需重新进入授权与执行检查，不能通过状态查询直接执行。",
            clientLastSequence: receivedSequence(turnId) });
          settleInspection(reason, false);
          return;
        }
        if (!(await checkOriginalPlanningTarget(turnSheetIndexes)) || !current()) {
          if (current()) settleInspection("请先核对原任务的数据范围，再取回结果。", true);
          return;
        }
        // 任务其实跑完了，只是回程断线：把结果接回同一条处理链，不重发。
        const activity = resumeTaskActivity(turnId, sourceMessageId);
        completePlanningAttachment(activity);
        try {
          await applyTurnResult(status.result as WpsTurnResult, {
            activity,
            text,
            turnSheetIndexes: [...turnSheetIndexes],
            clarificationRound: pauseCarryRef.current?.clarificationRound ?? 0,
            images: []
          });
          updateMessages((items) => items.map((item) => item.planningPause?.turnId === turnId
            ? { ...item, planningPause: { ...item.planningPause, resolved: true, canContinue: false, awaitingStatus: false,
                clientLastSequence: receivedSequence(turnId) } } : item));
          settleInspection("任务已完成，结果已取回。", false);
          replaceCard({ turnId, pauseType: "interrupted", reason: "任务已完成，结果已取回。", canContinue: false,
            action: "none", actionLabel: "", detail: "未自动写入。", resolved: true, clientLastSequence: receivedSequence(turnId) });
          pendingInspectionMessageRef.current = null;
          pauseCarryRef.current = null;
        } catch (applyError) {
          if (inspection.signal.aborted) {
            endActivity(activity, "awaiting_input");
            return;
          }
          endActivity(activity, applyError instanceof TargetConfirmationRequiredError ? "awaiting_input" : "failed");
          const source = messages.find(item => item.id === sourceMessageId && item.planningPause?.turnId === turnId);
          append({ role: "system", text: turnErrorMessage(applyError),
            taskOriginLabel: taskMessageOrigin(source?.taskOriginLabel?.workbookName, turnId) });
          settleInspection("未能接回结果；请核对原任务的数据范围后重试。", true);
        }
        return;
      }
      if (status.status === "running") {
        settleInspection("原任务仍在服务端处理中；稍后核对，不重复规划。", true);
        replaceCard({ turnId, pauseType: "interrupted", reason: "原任务仍在服务端处理中；稍后核对，不重复规划。",
          canContinue: false, action: "none", actionLabel: "核对任务状态", detail: "只查询原任务，不重发需求。",
          awaitingStatus: true, clientLastSequence: receivedSequence(turnId) });
        return;
      }
      if (view.canContinue && view.action === "continue_checkpoint") {
        if (!(await checkOriginalPlanningTarget(turnSheetIndexes, true)) || !current()) {
          if (current()) settleInspection("请先核对原任务的数据范围。", true);
          return;
        }
        /*
         * 可续跑：落一张暂停卡，而不是让用户重发。
         *
         * 用**服务端刚返回的真实状态**建卡，并记下续跑上下文 —— 与正常暂停
         * 路径共用同一张卡与同一个处理链。
         */
        pauseCarryRef.current = {
          turnId,
          originalPrompt: text,
          selectedSheetIndexes: [...turnSheetIndexes],
          clarificationRound: pauseCarryRef.current?.clarificationRound ?? 0
        };
        const metadata: NonNullable<ChatMessage["planningPause"]> = {
          turnId, pauseType: status.pauseType ?? "interrupted", reason: status.reason ?? "已核实可续跑检查点。",
          canContinue: true, action: view.action, actionLabel: view.actionLabel, detail: view.detail,
          clientLastSequence: receivedSequence(turnId)
        };
        replaceCard(metadata);
        const continuation = {
          turnId,
          payload: planningPauseFromStatus(status, null),
          view,
          originalPrompt: text,
          sourceMessageId: sourceMessageId!
        };
        setPlanningPause(continuation);
        settleInspection(null, false);
        pendingInspectionMessageRef.current = null;
        return continuation;
      }
      append({
        role: "system",
        text: `该任务当前不能继续分析：${view.reason} 原需求仍保留；不会自动重新规划。`
      });
      replaceCard({ turnId, pauseType: status.pauseType ?? "interrupted", reason: view.reason,
        canContinue: false, action: "none", actionLabel: "", detail: view.detail, awaitingStatus: false,
        clientLastSequence: receivedSequence(turnId) });
      settleInspection(view.reason, false);
    } finally {
      if (planningInspectionRef.current === inspection) {
        /*
         * 桥按**立桥那次执行**收，不按"这一轮还归我吗"收：核对可能把
         * `controllerRef` 又交给了别人（用户在其间按了继续），那不代表它立的桥
         * 该留给下一轮。
         */
        if (attachedBridge) endBridgeOwnedBy(inspectionOwner);
        if (inspection.signal.aborted) settleInspection("已暂停状态核对；尚未继续原任务。", true);
        if (pauseRequestedRef.current === inspection) pauseRequestedRef.current = null;
        planningInspectionRef.current = null;
        if (controllerRef.current === inspection) controllerRef.current = null;
        setProgress(null);
      }
    }
  };

  /**
   * 把一次**结构化结果**接进正常的处理链。
   *
   * 抽出来的唯一理由：`continue_checkpoint` 续跑回来的结果与一次性轮次
   * 是**同一个联合类型**（`WpsTurnResult`）。此前续跑只处理了 `answer` 和
   * `planning_pause`，`plan` / `clarification` / 本地映射一律落到
   * "请重新发送需求" —— 那等于**让用户重做一遍已经做过的事**，而且把
   * "服务端其实已经算好了"这个事实说成"算不了"。
   *
   * 这条纪律必须只有一份实现：两条通道各写一份分支，迟早会漂移成
   * "一次性通道能出预览、续跑通道只能重发"。
   *
   * 返回值为**澄清这一轮读到的表头指纹**（无澄清时为 undefined）。
   * 调用方据此建卡；本函数不替它决定要不要落卡。
   */
  const applyTurnResult = async (
    result: WpsTurnResult,
    context: {
      activity: ReturnType<typeof beginActivity>;
      text: string;
      turnSheetIndexes: readonly number[];
      /** 本轮是第几轮澄清（续跑通道从原暂停载荷里带过来）。 */
      clarificationRound: number;
      /** 出错时要回填的待发送图片（续跑通道为空）。 */
      images: readonly PendingImage[];
    }
  ): Promise<string | undefined> => {
    const { activity, text, turnSheetIndexes } = context;
    const signal = controllerRef.current?.signal;
    const checkActive = () => { if (signal?.aborted) throw new DOMException("Aborted", "AbortError"); };
    checkActive();
    if (result.kind === 'source_authorization') {
      const saved = sourceRequestCatalog.current;
      const required = saved ? querySourceNames(result.intent.request.arguments, saved.target.sheets.map(sheet => sheet.name)) : [];
      const preflightReason = !saved ? 'missing_context'
        : saved.prompt !== text || saved.conversationId !== chatHistory.activeConversationId ? 'task_mismatch'
        : verifyWpsObjectIdentity(getWpsApplication(), { ...saved.objects, sheets: saved.objects.sheets.filter(sheet => required.includes(sheet.name)) });
      const freshNativeSelection = preflightReason === 'unknown' && isSdkPlanningModel(effectiveModelId) && nativeReadonly.supports(result.intent);
      if (preflightReason !== 'same' && !freshNativeSelection) {
        const messages = {
          missing_context: '缺少原查询选表前的会话记录，原需求保留，未读取来源。',
          task_mismatch: '原查询与当前对话或任务不对应，已停止，未读取来源。',
          unknown: '当前 WPS 无法证明工作簿或来源工作表仍是原对象；身份核验结果未知，原需求保留，未读取来源。',
          different: '已检测到原查询的工作簿或来源工作表身份不一致，已停止，未读取来源。'
        };
        throw new Error(messages[preflightReason]);
      }
      if (!saved) throw new Error('缺少原查询会话记录，未读取来源。');
      if (await sourceAuthorization.wait(result.intent, text, saved.target, freshNativeSelection)) {
        append({ role: 'assistant', sourceAuthorizationTaskId: result.intent.turnId ?? undefined, text: sourceAuthorizationStatus('waiting') });
        endActivity(activity, 'awaiting_input');
        return;
      }
      throw new Error('来源授权状态已变化，请核对原查询。');
    }
    const clarificationRound = context.clarificationRound;
    const sentImages = context.images;
    let headerFingerprint: string | undefined;
      /**
       * 结构扫描已经在这一轮里发生（`runWpsTurn` 的第一步），它**真的读到了
       * 表头单元格**。直接把那份表头拿来做指纹 —— 不要再回头去读工作表名
       * （那是身份判据的数据，混用会让两条判据互相遮蔽）。
       *
       * `headerRows` 缺失时留 `undefined`，该判据不参与比对（不误伤）。
       */
      if (result.kind === "clarification" && result.headerRows) {
        headerFingerprint = wpsHeaderFingerprint(result.headerRows);
      }
      if (result.kind === "clarification") {
        const sheetIdentity = currentWpsSheetIdentity();
        // 记下这次建卡针对的授权表序号，复核表头时要用同一批表。
        clarificationScopeIndexesRef.current = [...turnSheetIndexes];
        /**
         * 捕获**宿主对象身份**并留在内存里。
         *
         * 指纹证明不了"同索引、同名、同表头的另一张表"，也证明不了"不同目录的
         * 同名工作簿"—— 那两类只有对象引用（+ 路径 + 稳定 ID）能分辨。
         * 读不到宿主身份时置空：复核会据此 **fail-closed**，而不是放行。
         */
        try {
          clarificationObjectIdentityRef.current = captureWpsObjectIdentity(
            getWpsApplication(),
            turnSheetIndexes
          );
        } catch {
          clarificationObjectIdentityRef.current = null;
        }
        endActivity(activity, "awaiting_input");
        if (result.clarification.localMapping) {
          const localMapping = result.clarification.localMapping;
          const clarificationMessageId = append({
            role: "assistant",
            text: "",
            taskResume: buildTaskResumeRecord({
              taskId: carried().taskId,
              phase: "reading_source",
              blocker: "user_input",
              resumability: "reauthorize",
              writeState: "not_written",
              originalPrompt: resumeCarryRef.current?.originalPrompt ?? text,
              confirmations: carried().confirmations,
              authorizationRevision
            }),
            clarification: {
              summary: "本地映射需要你决定",
              question: localMapping.allowExactMapping
                ? `源区域有 ${localMapping.values.length} 个不同来源值未能按现有规则归类。请为每项明确填写整格的目标值。`
                : `源区域有 ${localMapping.values.length} 个拆分项未被规则覆盖。请说明新增项的映射及多项优先级。`,
              reason: !localMapping.allowExactMapping
                ? "现有规则会拆分来源格；请在卡片内补齐映射并明确优先顺序，再重新读取生成预览。"
                : localMapping.reason === "separator_or_mapping"
                ? "其中可能含有未声明的分隔形式；这里不自动拆分，也不猜测优先级。可在本卡片内确认拆分规则。"
                : "这些值未被规则覆盖；不会用空白标签代替。若一格代表多项，也可改为说明拆分与优先级规则。",
              authorizedSheetNames: turnSheetIndexes.map(index => { try { return String(getWpsApplication().ActiveWorkbook!.Worksheets.Item(index).Name); } catch { return ""; } }).filter(Boolean),
              scopeLabel: `${localMapping.rule.sourceSheet}!${localMapping.rule.sourceRange}`,
              options: [],
              status: "pending",
              sheetIdentityFingerprint: sheetIdentity ?? undefined,
              headerFingerprint
            }
          });
          setClarification({
            messageId: clarificationMessageId,
            originalPrompt: text,
            round: clarificationRound,
            options: [],
            // 本地映射的题面由"停在哪种缺口"决定，与消息 id 无关。
            questionId: `local-mapping:${localMapping.reason}`,
            sheetIdentityFingerprint: sheetIdentity ?? undefined,
            headerFingerprint,
            localMapping,
            localMappingRevision: 1,
            selectedSheetIndexes: [...turnSheetIndexes]
          });
          return;
        }
        if (result.clarification.columns) {
          // 列映射澄清：**不读源值、不算计划**，只把归因接进同一张澄清卡。
          // 卡片文案与选项都来自 `@excel-bro/core`（Excel/WPS 共用），本端不重复实现。
          const { columns } = result.clarification;
          const message = columnMappingClarificationMessage({
            clarification: columns.clarification,
              scopeLabel: columns.scopeLabel,
            originalPrompt: text,
            scopeFingerprint: sheetIdentity ?? "",
            round: (clarificationRound) + 1
          });
          const clarificationMessageId = append({
            role: "assistant",
            text: columns.summary,
            taskResume: buildTaskResumeRecord({
              taskId: carried().taskId,
              phase: "awaiting_clarification",
              blocker: "user_input",
              resumability: "reauthorize",
              writeState: "not_written",
              originalPrompt: resumeCarryRef.current?.originalPrompt ?? text,
              confirmations: carried().confirmations,
              authorizationRevision
            }),
            clarification: {
              summary: redactCredentials(message.summary),
              question: redactCredentials(message.question),
              reason: redactCredentials(message.reason),
              authorizedSheetNames: turnSheetIndexes.map(index => { try { return String(getWpsApplication().ActiveWorkbook!.Worksheets.Item(index).Name); } catch { return ""; } }).filter(Boolean),
              scopeLabel: redactCredentials(message.scopeLabel),
              options: message.options.map((option) => ({
                label: redactCredentials(option.label),
                description: redactCredentials(option.description)
              })),
              status: "pending",
              sheetIdentityFingerprint: sheetIdentity ?? undefined,
              headerFingerprint
            }
          });
          setClarification({
            messageId: clarificationMessageId,
            originalPrompt: resumeCarryRef.current?.originalPrompt ?? text,
            round: message.round,
            options: message.options,
            questionId: `column-mapping:${columns.clarification.reason}`,
            sheetIdentityFingerprint: sheetIdentity ?? undefined,
            headerFingerprint
          });
          return;
        }
        const response = result.clarification.response;
        if (!response) return;
        setClarificationChoice(null);
        setClarificationFieldDrafts({});
        const clarificationMessageId = append({
          role: "assistant",
          text: "",
          taskResume: buildTaskResumeRecord({
            taskId: carried().taskId,
            phase: "awaiting_clarification",
            blocker: "user_input",
            resumability: "reauthorize",
            writeState: "not_written",
            originalPrompt: resumeCarryRef.current?.originalPrompt ?? text,
            confirmations: carried().confirmations,
            authorizationRevision
          }),
          clarification: {
            summary: redactCredentials(response.clarification.summary),
            question: redactCredentials(response.clarification.question),
            reason: redactCredentials(response.clarification.reason),
            authorizedSheetNames: turnSheetIndexes.map(index => { try { return String(getWpsApplication().ActiveWorkbook!.Worksheets.Item(index).Name); } catch { return ""; } }).filter(Boolean),
              scopeLabel: redactCredentials(response.clarification.scopeLabel),
            questionId: response.clarification.id,
            options: response.clarification.options.map(
              (option: { label: string; description: string }) => ({
                label: redactCredentials(option.label),
                description: redactCredentials(option.description)
              })
            ),
            fields: response.clarification.fields?.map(
              (field: { id: string; label: string; placeholder?: string }) => ({
                id: field.id, label: redactCredentials(field.label),
                placeholder: redactCredentials(field.placeholder ?? "")
              })
            ),
            status: "pending",
            sheetIdentityFingerprint: sheetIdentity ?? undefined,
            headerFingerprint
          }
        });
        setClarification({
          messageId: clarificationMessageId,
          originalPrompt: text,
          round: clarificationRound,
          options: response.clarification.options,
          questionId: response.clarification.id,
          sheetIdentityFingerprint: sheetIdentity ?? undefined,
          headerFingerprint
        });
      } else if (result.kind === "plan") {
        if (sdkBridge.binding()?.taskId === result.turnId && sdkBridge.failure()) {
          throw new Error('本轮本地读取未通过现场核对，请重新读取后生成结果；原表未写入。');
        }
        setProgress({ stage: "answering", message: "正在校验写入计划和授权边界…" });
        updateActivity(activity, {
          id: "preflight-plan",
          label: "校验写入计划与授权",
          phase: "preflight",
          detail: "准备可供用户检查的计划预览；此时不写入工作簿。"
        });
        const application = getWpsApplication();
        const metadata = listWpsWorksheets(application);
        const selectedNames = metadata.sheets
          .filter((sheet) => turnSheetIndexes.includes(sheet.index))
          .map((sheet) => sheet.name);
        // 本端算出的计划不送服务端校验：验收条件里带着完整值矩阵，上传等于
        // 把刚才刻意留在本地的源值送出去。理由详见 WpsTurnResult.computedLocally。
        const normalizedPlan = result.computedLocally
          ? result.plan
          : await waitForPlanning(validatePlan(
              result.plan,
              selectedNames,
              metadata.sheets.map((sheet) => sheet.name), signal
            ), signal);
        checkActive();
        /*
         * 计划的**实际来源依赖**（与 Excel 端逐字同源）：
         * - 由本地结果编译出的计划（带 `localResultRef`）：来源由服务端按"实际
         *   交给执行器的输入句柄"认定，取它与本端记账的**交集**；
         * - 其余计划：只认本端这一轮桥上的确定性读取记录（`recordTrustedToolReads`
         *   在读取那一刻记账）。没有记录 = 依赖不确定 = 删掉该字段。
         * 缺失这条，WPS 端的恢复登记会恒判"依赖不确定"，与 Excel 端分叉。
         */
        const trustedReads = trustedToolReads(
          result.turnId ?? turnIdRefForStream.current ?? ""
        );
        const planWithDependency = attestCalculatedResult(normalizedPlan.localResultRef
          ? attestResultSourceDependency(normalizedPlan, trustedReads ? [trustedReads] : [])
          : attestSourceDependency(normalizedPlan, trustedReads), result.turnId ?? turnIdRefForStream.current ?? "");
        /*
         * **来源锚点 = 模型读到的那一版。**
         *
         * 服务端编译出来的计划里是**固定值**（隔离容器算完的矩阵）。它到达面板时
         * 再读一次"现在的指纹"是错的：只要用户在"模型读完数据"到"计划到达"之间
         * 改了源表，这次现读记的就是改后的现场，写前复核再读一次当然相等，
         * 一份按旧来源算出来的值就被静默写进单元格（2026-10-25 实测：新增写入 1 次）。
         *
         * 所以锚点取**本轮桥绑定**的指纹（`pinSourceFingerprint` 在第一个受控读取
         * 时固定下来的那一版），与 Excel 端同一个来源、同一份判据
         * （`@excel-bro/core/planSourceAnchor`）。
         *
         * 本地映射计划（`computedLocally`）不套这个锚点：它的值是**刚刚**从现场读出来
         * 算的，且执行器已经按 `prepared.sources` 的 `previewFingerprint` 逐区域复核。
         */
        const anchoredPlan = stampLiteralPlanOrigin(result.computedLocally
          ? planWithDependency
          : stampPlanSourceAnchor(
              planWithDependency,
              sourceAnchorFromBinding(
                sdkBridge.binding(),
                result.turnId ?? turnIdRefForStream.current ?? ""
              )
            ), result.planOrigin);
        if (result.computedLocally && !result.sourceSnapshots?.length) {
          throw new Error("本地映射计划缺少源区域快照，不能安全预览写入。");
        }
        if (!(await waitForPlanning(targetGuard.check(), signal))) throw new TargetConfirmationRequiredError();
        checkActive();
        if (isWorksheetDeletion(anchoredPlan)) {
          const outcome = await executeStructuralDeletion(anchoredPlan, turnSheetIndexes, activity.id);
          endActivity(activity, outcome);
          return;
        }
        const nativeAuthorization=nativeAuthorizationRef.current;
        const computedSingleCell = Boolean(
          anchoredPlan.localResultRef && anchoredPlan.calculatedResultEvidence &&
          anchoredPlan.calculatedResultEvidence.sources?.length === 1 &&
          anchoredPlan.actions.length === 1 &&
          anchoredPlan.actions[0].type === 'writeValues' &&
          anchoredPlan.actions[0].sheet !== anchoredPlan.calculatedResultEvidence.sources[0].sheetName
        );
        const prepared = nativeAuthorization && nativeAuthorization.taskId===taskIdRef.current &&
          isTrustedLiteralPlan(anchoredPlan) && anchoredPlan.actions.length>0 && anchoredPlan.actions.every(action=>action.type==='writeValues')
          ? await prepareNativeSessionPlan(nativeAuthorization.context,anchoredPlan)
          : nativeAuthorization && nativeAuthorization.taskId===taskIdRef.current && computedSingleCell
          ? await prepareNativeCalculatedPlan(nativeAuthorization.context, anchoredPlan, result.turnId ?? turnIdRefForStream.current ?? "")
          : prepareWpsPlan(application, turnSheetIndexes, anchoredPlan, result.sourceSnapshots, { requireSourceAnchor: !result.computedLocally });
        updateActivity(activity, { id: "preflight-plan", label: "写入计划与授权已校验", phase: "preflight", status: "completed" });
        endActivity(activity, "awaiting_input");
        setPendingPlan(prepared);
        setPendingPlanMessageId(append({
          role: "assistant",
          text: "",
          // 预览已生成、等用户确认：写前状态仍是"未写入"，但预览本体（含目标矩阵）
          // 不落盘，所以重开后只能重新生成预览，不能说成"从进度精确续跑"。
          taskResume: previewTaskResume(
            carried().taskId,
            resumeCarryRef.current?.originalPrompt ?? text,
            authorizationRevision,
            result.turnId,
            carried().confirmations
          ),
          planPreview: { title: prepared.plan.title, status: "pending" }
        }));
      } else if (result.kind === "planning_pause") {
        /*
         * 规划暂停（CAP-02）。
         *
         * 这不是失败：服务端的规划现场已经持久化，用户可以选择继续或换模型。
         * 关键纪律：**不在这里写任何单元格**，也不把暂停当"已完成"收尾 ——
         * 它是"等用户决定"的中间态。按钮与文案全部由 `pause` 的结构化字段决定
         * （`wpsPlanningResumeView`），不看助手文本、不猜业务关键词。
         */
        updateMessages((items) => items.map((item) => item.id === activity.id && item.activityLog
          ? { ...item, activityLog: { ...item.activityLog, operationId: result.pause.turnId } } : item));
        endActivity(activity, "awaiting_input");
        setPrompt((current) => current.trim() === text ? "" : current);
        if (sentImages.length) clearImages();
        const pauseView = wpsPlanningResumeView(result.pause);
        /*
         * 记下"这是哪一件事"的上下文，供续跑结果回接处理链时使用。
         * 与暂停卡生命同周期；续跑成功/失败后由 `resumePlanningFromPause` 清理。
         */
        pauseCarryRef.current = {
          turnId: result.pause.turnId,
          originalPrompt: resumeCarryRef.current?.originalPrompt ?? text,
          selectedSheetIndexes: [...turnSheetIndexes],
          clarificationRound: clarificationRound
        };
        retainPlanningContext();
        setPlanningPause({
          turnId: result.pause.turnId,
          payload: result.pause,
          view: pauseView,
          originalPrompt: text,
          sourceMessageId: append({
            role: "assistant",
            text: "",
            taskOriginLabel: taskMessageOrigin(planningTargetRef.current?.workbookName, result.pause.turnId),
            planningPause: {
              turnId: result.pause.turnId,
              pauseType: result.pause.pauseType,
              reason: result.pause.reason,
              canContinue: result.pause.canContinue,
              action: pauseView.action,
              actionLabel: pauseView.actionLabel,
              detail: pauseView.detail,
              clientLastSequence: receivedSequence(result.pause.turnId)
            }
          })
        });
      } else {
        endActivity(activity, result.outcome === "failed" ? "failed" : "completed");
        if (result.outcome === "failed") {
          lastTurnFailedRef.current = true;
          if (sentImages.length) {
            setPendingImages([...sentImages]);
            setPrompt(text);
          }
        }
        append({
          role: result.outcome === "failed" ? "system" : "assistant",
          text: result.message,
          resultContext: result.resultContext,
          // SDK 本地结果卡：只带引用与结构，值由本机回环按引用取回后渲染。
          localResult: result.localResult ?? undefined,
          // 会话关闭后服务端按授权归属校验，所以要带上**这一轮**的绑定。
          localResultBinding: localResultBindingOf(result.localResult)
        });
      }
    return headerFingerprint;
  };

  /**
   * 把"这一轮"的桥绑定固化到消息上。
   *
   * 结果卡的取值发生在**会话结束之后**，此时不能再问控制器"当前绑定是谁"——
   * 下一轮可能已经换了绑定。所以按消息快照一份：任务身份 + 工作簿身份 + 源指纹。
   */
  const localResultBindingOf = (card: unknown): BridgeResultLookup | undefined => {
    if (!card) return undefined;
    const binding = sdkBridge.binding();
    if (!binding) return undefined;
    return {
      taskId: binding.taskId,
      hostId: binding.hostId,
      workbookName: binding.workbookName,
      workbookIdentity: binding.workbookIdentity,
      sourceFingerprint: binding.sourceFingerprint
    };
  };

  retryTurnRef.current = (question, options) => { void runTurn(question, options); };

  /**
   * 处理"规划暂停卡"上的动作（CAP-02）。
   *
   * 与普通"重试"最本质的区别：**这不会重新发送需求**。它先查询服务端真实状态，
   * 再按检查点继续。因此不会重复调用模型、不会重复读取、不会重复规划。
   *
   * 顺序不可调换：
   *  1. 查状态 —— 界面上的 revision 是"当时那一刻"的，可能已经过期；
   *  2. 由状态推按钮 —— 不能继续就不硬续（服务端已完成/已停止时硬续会重复规划）；
   *  3. 按检查点继续 —— 只带身份与游标。
   *
   * 全程**不写任何单元格**：续跑只推进"规划"，写入仍要经过既有的预览与确认。
   */
  const resumePlanningFromPause = async (pause: NonNullable<typeof planningPause>) => {
    if (busy || invalidPlanningTurnsRef.current.has(pause.turnId) ||
        messages.some((message) => message.planningPause?.turnId === pause.turnId && message.planningPause.resolved)) return;
    activePromptRef.current = pause.originalPrompt;
    const source = messages.find(item => item.id === pause.sourceMessageId && item.planningPause?.turnId === pause.turnId);
    const resumeOrigin = taskMessageOrigin(source?.taskOriginLabel?.workbookName, pause.turnId);
    activeImagesRef.current = taskImagesRef.current.get(taskIdRef.current) ?? [];
    /*
     * 幂等键：**一次点击 = 一个 requestId**。
     *
     * 在函数入口生成并放进 `resumeRequestRef`，整个"查状态 → 继续 → 超时重试"
     * 期间固定不变；只有用户在这张卡上**重新点击**（上一次已经结束）才换新身份。
     * 服务端的判重是 `(turn_id, request_id)`：沿用同一个值 → 重复领取只追加一次
     * 预算；每次重试换新值 → 每重试一次就多扣一份预算、多跑一轮规划。
     *
     * 同一张暂停卡的重复点击由 `busy`/`progress` 与下面的自增代次一起挡住，
     * 不依赖 UI 的禁用状态做正确性保证。
     */
    const resumeIdentity = resumeRequestRef.current;
    const requestId =
      resumeIdentity && resumeIdentity.turnId === pause.turnId
        ? resumeIdentity.requestId
        : newPlanningRequestId();
    resumeRequestRef.current = { turnId: pause.turnId, requestId };
    /*
     * 并发闸：同一时刻只允许一个续跑在飞。用 ref 而不是 `busy`（后者是异步
     * 渲染出来的状态，连点两下时两帧都读到 false）。
     */
    if (resumingPauseRef.current) return;
    resumingPauseRef.current = true;
    setContinuingTurnId(pause.turnId);
    /*
     * **接管权：点"继续"意味着这一次核对以本次为准。**
     *
     * 按暂停时自动触发的那次状态核对可能还在飞（它自己也持着
     * `planningInspectionRef`）。下面 running 分支收尾会转进
     * `reconcileInterruptedTurn`，而它开头有"已有核对在飞就不再开一次"的守卫 ——
     * 不让位的话，用户在"原任务仍在运行"这张卡上点"继续"就会撞上守卫**直接返回**，
     * 界面上等于点了没反应。这里先中止并摘掉它：它的 `finally` 会看到 ref 已换人，
     * 因此不会反过来清掉本次的进度提示、也不会把暂停卡重置成"尚未继续"。
     *
     * 摘掉的只是**状态查询**，不是授权校验：真正会写表的那一道（
     * `checkOriginalPlanningTarget` / 续跑前证据）在下面照旧对当下宿主重核。
     */
    planningInspectionRef.current?.abort();
    planningInspectionRef.current = null;

    const controller = new AbortController();
    const executionOwner = newExecutionId("resume");
    tagControllerOwner(controller, executionOwner);
    controllerRef.current = controller;
    setPauseRequestState(null);
    let activity: ReturnType<typeof beginActivity> | null = null;
    let activitySettled = false;
    try {
      setProgress({ stage: "answering", message: "正在核对服务端的任务进度…" });
      // 第 1 步：查真实状态。界面上的快照只用来定位任务，不用来当续跑凭据。
      let status: WpsPlanningTaskStatus;
      try {
        status = await waitForPlanning(inspectWpsPlanningTask(pause.turnId, controller.signal), controller.signal);
      } catch (error) {
        if (controller.signal.aborted) throw new DOMException("Aborted", "AbortError");
        /*
         * **断线不等于可以重发需求。** 查不到状态只说明"现在读不到"，不说明
         * 服务端没有这条任务 —— 恰恰相反，我们手上有一个 turnId，说明它很可能
         * 还在（或已跑完）。这里保持暂停卡不动，让用户稍后重试；
         * **绝不**退回一次重新规划（那会重复调用模型与工具，且把"接着跑"
         * 谎报成"重新跑了一遍"）。
         */
        setPlanningPause((current) => (current ? { ...current, view: { ...current.view, detail: "暂时读不到服务端进度，尚未做任何继续操作。" } } : current));
        pendingInspectionMessageRef.current = pause.sourceMessageId;
        setPlanningPauseReload({ turnId: pause.turnId, checking: false, blockedReason: "暂时读不到原任务状态。", canRecheck: true });
        setProgress(null);
        append({
          role: "system",
          text: "无法读取该任务的真实进度，未做任何继续操作。请确认本地 AI 服务仍在运行后重试。"
        });
        return;
      }
      if (controller.signal.aborted || controllerRef.current !== controller) {
        throw new DOMException("Aborted", "AbortError");
      }
      if (status.status === "completed") {
        await reconcileInterruptedTurn(
          pause.turnId, pause.originalPrompt,
          pauseCarryRef.current?.selectedSheetIndexes ?? selectedSheetIndexes,
          pause.sourceMessageId
        );
        return;
      }
      // 第 2 步：按钮只由结构化状态推导，不看助手文本、不凭界面上的旧快照。
      const view = wpsPlanningResumeView(status);
      if (status.status === "running") {
        /*
         * 原任务仍在服务端跑：把**已落盘**的进度接回原来那张过程卡，等它结束后
         * 交给同一张卡的结果处理链（`reconcileInterruptedTurn` 的 completed 分支）。
         * 绝不再发一次需求：那会重复规划、重复读表，而原任务还在跑。
         */
        setProgress({ stage: "answering", message: "原任务仍在服务端处理中，正在接回进度…" });
        const indexes = pauseCarryRef.current?.selectedSheetIndexes ?? selectedSheetIndexes;
        if (!(await preparePlanningBridge(pause.turnId, status, indexes, controller.signal, executionOwner))) return;
        const attached = await tailRunningTurn(
          pause.turnId,
          pause.sourceMessageId,
          () => !controller.signal.aborted && controllerRef.current === controller,
          controller.signal
        );
        if (controller.signal.aborted) throw new DOMException("Aborted", "AbortError");
        if (attached === "settled") {
          endBridgeOwnedBy(executionOwner);
          await reconcileInterruptedTurn(
            pause.turnId,
            pause.originalPrompt,
            indexes,
            pause.sourceMessageId
          );
          return;
        }
        setPlanningPause((current) => (current
          ? { ...current, view: { ...current.view, detail: "原任务仍在运行；进度已接回，稍后再核对一次即可。" } }
          : current));
        setPlanningPauseReload({ turnId: pause.turnId, checking: false,
          blockedReason: "原任务仍在服务端处理中。", canRecheck: true });
        setProgress(null);
        append({ role: "system", text: "原任务仍在服务端处理中；进度已接回，稍后再核对一次即可，不要重复发送需求。" });
        return;
      }
      if (!view.canContinue || view.action !== "continue_checkpoint") {
        setPlanningPause((current) => (current ? { ...current, view } : current));
        pendingInspectionMessageRef.current = pause.sourceMessageId;
        setPlanningPauseReload({ turnId: pause.turnId, checking: false, blockedReason: view.reason,
          // Running and completed tasks have already entered their recovery paths.
          canRecheck: false });
        append({
          role: "system",
          text: `该任务当前不能精确续跑：${view.reason}`
        });
        return;
      }
      /*
       * 第 2.5 步：**授权复核**（续跑前）。
       *
       * 续跑会把"原任务的结果"落到**当前**工作簿上。等待网络响应的这段时间里，
       * 用户完全可能切了工作簿 / 改了勾选范围 —— 那种情况下把旧结果套到新文件
       * 上，等于用 A 表的意图去写 B 表。这里对着**当下**的宿主重新核对，
       * 与"重新预览"走同一个判据（`checkAuthorizedTarget`），不另立一套。
       */
      const evidence = await preparePlanningBridge(pause.turnId, status,
        pauseCarryRef.current?.selectedSheetIndexes ?? selectedSheetIndexes, controller.signal, executionOwner);
      if (!evidence) return;
      // 第 3 步：按检查点继续。`resumeWpsPlanning` 内部再查一次状态并取
      // revision/游标；这里不再自己拼请求体，避免"界面拿一份旧 revision 去 CAS"。
      activity = resumeTaskActivity(pause.turnId, pause.sourceMessageId);
      const continued = await waitForPlanning(resumeWpsPlanning({
        turnId: pause.turnId,
        requestId,
        evidence,
        // 不传 modelId = 保留原模型。换模型必须另行明确确认，不能跟随全局选择。
        afterSequence: Math.min(receivedSequence(pause.turnId), status.lastSequence),
        signal: controller.signal,
        onProgress: (event) => {
          if (controller.signal.aborted || controllerRef.current !== controller) return;
          completePlanningAttachment(activity!);
          recordPlanningProgress(event);
          recordPlanningResult(event);
          updateActivity(activity!, readonlyActivityUpdate(event));
          setProgress({
            stage: "answering",
            stepId: event.stepId || "planning-continue",
            title: event.title,
            message: event.title || "正在继续规划"
          });
          // 续跑的进度里同样会带 `bridgeTool`：交给同一座桥去轮询/复核/读取/回执。
          sdkBridge.handleProgressEvent(event);
        }
      }), controller.signal);
      /*
       * 续跑可能被服务端**当场拒绝**（`outcome` 为 null）：已完成 / 已停止 /
       * 没有可验证现场。这时**不能**假装续跑过，必须把真实状态落到卡上。
       */
      if (!continued.outcome) {
        const refusedView = wpsPlanningResumeView(continued.status);
        setPlanningPause((current) => (current ? { ...current, view: refusedView } : current));
        pendingInspectionMessageRef.current = pause.sourceMessageId;
        setPlanningPauseReload({ turnId: pause.turnId, checking: false, blockedReason: refusedView.reason,
          canRecheck: continued.status.status === "running" || continued.status.status === "completed" });
        append({ role: "system", text: `未能继续该任务：${refusedView.reason}` });
        return;
      }
      if (controller.signal.aborted) throw new DOMException("Aborted", "AbortError");
      completePlanningAttachment(activity);
      // 继续成功后这条暂停卡退役：任务已经重新动起来了。
      setPlanningPause(null);
      updateMessages((items) => items.map((item) => item.planningPause?.turnId === pause.turnId
        ? { ...item, planningPause: { ...item.planningPause, resolved: true, clientLastSequence: receivedSequence(pause.turnId) } } : item));
      resumeRequestRef.current = null;
      const outcome = continued.outcome;      if (outcome.kind === "planning_pause") {
        // 又暂停了（例如再次触发预算闸）：落一张新卡，而不是复用旧卡。
        const nextView = wpsPlanningResumeView({
          turnId: outcome.turnId,
          status: outcome.status,
          revision: outcome.revision,
          lastSequence: outcome.lastSequence,
          canContinue: outcome.canContinue,
          pauseType: outcome.pauseType,
          reason: outcome.reason,
          // 再次暂停时同样要带上服务端刚给的继续资格：丢了它，新卡就会用
          // "暂停过 = 有现场"的旧判据画出一个点不动的「继续分析」。
          continuation: outcome.continuation
        });
        setPlanningPause({
          turnId: outcome.turnId,
          payload: outcome,
          view: nextView,
          originalPrompt: pause.originalPrompt,
          sourceMessageId: append({
            role: "assistant",
            text: "",
            taskOriginLabel: resumeOrigin,
            planningPause: {
              turnId: outcome.turnId,
              pauseType: outcome.pauseType,
              reason: outcome.reason,
              canContinue: outcome.canContinue,
              action: nextView.action,
              actionLabel: nextView.actionLabel,
              detail: nextView.detail,
              clientLastSequence: receivedSequence(outcome.turnId)
            }
          })
        });
        // 再次暂停仍沿用原任务的授权与需求；不能在 finally 清掉。
        return;
      }
      /*
       * **续跑结果闭环**（CAP-02 第 1 条）。
       *
       * `plan` / `clarification` / `local_plan_rule` 与一次性轮次是同一个联合，
       * 必须走**同一条处理链**（`applyTurnResult`）：计划进预览、澄清进可填写
       * 卡片、本地规则按当前授权读取计算。
       *
       * 此前这三支一律报"请重新发送需求" —— 那不但让用户白做一遍，还把
       * "服务端已经算好了"说成"算不了"。更危险的是：如果哪天有人把"重发"
       * 实现成自动重跑，就会变成一次**未确认的重新规划**。
       *
       * 全程不写单元格：`applyTurnResult` 里没有任何宿主写动作，计划只到
       * "预览待确认"为止（与一次性通道完全一致）。
       */
      const carry = pauseCarryRef.current;
      const carryIndexes = carry?.selectedSheetIndexes ?? [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
      try {
        await applyTurnResult(outcome as WpsTurnResult, {
          activity,
          text: carry?.originalPrompt ?? pause.originalPrompt,
          turnSheetIndexes: carryIndexes,
          clarificationRound: carry?.clarificationRound ?? 0,
          images: []
        });
        activitySettled = true;
        pauseCarryRef.current = null;
      } catch (error) {
        endActivity(activity, error instanceof TargetConfirmationRequiredError ? "awaiting_input" : "failed");
        activitySettled = true;
        throw error;
      }
    } catch (error) {
      if (error instanceof TargetConfirmationRequiredError) {
        append({
          role: "system",
          text: "数据范围在继续过程中发生了变化，已暂停本次继续；原表未写入。请重新确认数据范围。"
        });
      } else if (error instanceof DOMException && error.name === "AbortError") {
        if (cancelRequestedRef.current === controller) {
          settleExecution({
            owner: executionOwner,
            activity,
            activitySettled,
            outcome: "cancelled"
          });
          activitySettled = true;
          const carry = pauseCarryRef.current;
          const text = carry?.originalPrompt ?? pause.originalPrompt;
          cancelRequestedRef.current = null;
          setPlanningPause(null);
          setPlanningPauseReload(null);
          updateMessages((items) =>
            items.map((item) => {
              if (pause.sourceMessageId && item.id === pause.sourceMessageId && item.planningPause) {
                return {
                  ...item,
                  planningPause: { ...item.planningPause, resolved: true, terminalReason: "已取消" },
                  ...(activity?.id === item.id ? { retryPrompt: text } : {})
                };
              }
              if (activity && item.id === activity.id) {
                return { ...item, retryPrompt: text };
              }
              return item;
            })
          );
        } else if (pauseRequestedRef.current === controller) {
          settleExecution({
            owner: executionOwner,
            activity,
            activitySettled,
            outcome: "awaiting_input"
          });
          activitySettled = true;
          const carry = pauseCarryRef.current;
          const text = carry?.originalPrompt ?? pause.originalPrompt;
          const indexes = carry?.selectedSheetIndexes ?? selectedSheetIndexes;
          const cardId = rememberPlanningInterruption(
            pause.turnId,
            text,
            carry?.selectedSheetIndexes ?? selectedSheetIndexes,
            carry?.clarificationRound ?? 0,
            pause.sourceMessageId
          );
          pauseRequestedRef.current = null;
          await reconcileInterruptedTurn(pause.turnId, text, indexes, cardId, false);
        } else append({ role: "system", text: "已停止继续；未确认的计划不会修改工作表。" });
      } else {
        append({ role: "system", text: turnErrorMessage(error), taskOriginLabel: resumeOrigin });
      }
    } finally {
      /*
       * 三样资源**分别**按归属清理（判据在 `planExecutionTeardown`，两端同一份）：
       *  - 活动：本次执行开的就由本次收，哪怕 controller 已被核对接管；
       *  - controller：只有仍指向自己那个对象时才清；
       *  - 桥：只有自己仍是桥主人才收（保留绑定给结果卡按引用取值）。
       *
       * 重复收尾是安全的：已收的活动、已换人的 controller、已收的桥都判 false。
       * **旧执行动不到新执行**：新一轮有自己的身份，三者都不匹配。
       */
      settleExecution({
        owner: executionOwner,
        activity,
        activitySettled,
        outcome: "awaiting_input"
      });
      resumingPauseRef.current = false;
      setContinuingTurnId((current) => current === pause.turnId ? null : current);
      updateMessages((items) => items.map((item) => item.id === pause.sourceMessageId && item.planningPause
        ? { ...item, planningPause: { ...item.planningPause, clientLastSequence: receivedSequence(pause.turnId) } } : item));
    }
  };

  // Re-read this target after the asynchronous authorization check.
  const liveWriteTarget = useRef<WpsWriteTarget | null>(null);
  liveWriteTarget.current = pendingPlan ? {
    plan: pendingPlan,
    workbookIdentity: String(pendingPlan.authorization.workbookFullName ?? "")
  } : null;

  /**
   * 一次写回正在跑。
   *
   * `busy` 是渲染期派生值：同一 tick 里的第二次调用读到的还是 false
   * （`setWriteProgress` 要等下一次渲染才生效）。这个 ref 同步置位，
   * 重复派发（双击、旧闭包连点）在这里就断掉，写不了两次。
   */
  const writeBackInFlight = useRef(false);

  /**
   * 本次写入尝试**在进入宿主写入之前**被中止的原因（一个单元格都没写）。
   *
   * 为什么要有它：`executePendingPlan` 的写前中止走的是 `return`（不抛错），而它外面
   * 那一层 `catch` 是"写入可能已经发生"的证据分类器。若把中止做成抛错，会被那个
   * `catch` 吞掉并分类成"写入状态未知，需要核对" —— 正是要纠正的过时状态。
   * 所以原因经这个 ref 传给主执行通道（审阅通道的 `execute`），由它决定抛
   * `ReviewNotStartedError`（结论：**未执行**）还是普通失败。
   */
  const zeroWriteAbortRef = useRef<string | null>(null);
  /**
   * 最近一次**审阅通道**执行留下的 WPS `operationId`（成功或写一半失败都有）。
   *
   * `resultReviewState.executionId` 只在执行成功时才有值；写到一半失败时它为空，
   * 而恢复操作区恰恰按这同一个 `operationId` 出现。展示层靠它把「本次执行需要核对」
   * 状态卡与恢复操作区对齐（见 `reviewStatusBarSuppressedByRecovery`），只用于归属，
   * 不参与任何执行 / 撤销 / 授权判据。
   */
  const wpsReviewExecutionOperationIdRef = useRef<{ key: string | null; operationId: string } | null>(null);

  const executePendingPlan = async (onReviewRegistration: (registered: boolean) => void): Promise<WpsUndoRecord | undefined> => {
    const issuedTarget = liveWriteTarget.current;
    // The outer review controller already marks its own operation pending.
    // Only the write lock blocks duplicate dispatches here.
    if (!issuedTarget || writeBackInFlight.current) return;
    if (!(await targetGuard.check())) return;
    if (!wpsDirectWriteBackStillCurrent(issuedTarget, liveWriteTarget.current)) return;
    if (writeBackInFlight.current) return;
    writeBackInFlight.current = true;
    const plan = issuedTarget.plan;
    const writeTaskId = taskIdRef.current;
    const activity = beginActivity({
      id: "preflight",
      label: "复核计划与授权范围",
      phase: "preflight",
      detail: `${plan.actions.length} 个动作，目标 ${plan.totalCells} 个单元格；执行前重新核对工作簿与授权。`
    });
    setHostStage("snapshot");
    setWriteProgress("正在保存执行前恢复点…");
    // 失败路径也要拿到 executionId 才能把明细挂到提示消息上，而那时 record 拿不到。
    let reviewExecutionId: string | null = null;
    // 服务端持久账本的执行身份与写入权。声明在 try 外，失败路径要据此挂起账本。
    let operationId: string | null = null;
    /*
     * **本次执行留下的恢复记录**，要在函数末尾返回给调用方（结果审阅通道）。
     *
     * 少了这个返回值，审阅通道拿到 `undefined` 就判"执行未完成"—— 而表已经写了、
     * 恢复点也在。用户看到的是"执行未完成"，实际状态却是"已写入且可撤销"，
     * 这是最糟的一种报告：它让人要么重复执行，要么不敢撤销。
     */
    let completedRecord: WpsUndoRecord | null = null;
    let wpsLedgerState: Awaited<ReturnType<typeof registerWpsWriteIntent>> | null = null;
    /*
     * 写前中止的原因：**一个单元格都没写**。非空 ⇒ 主执行通道据此报"未执行"。
     *
     * 与 `unknown` / `needs_review` 必须分开：那两种是"可能已经动过原表"，要留核对
     * 入口；这里是"一步都没进宿主写入 API"，留核对入口就是让人去核对一张没动过的表。
     */
    zeroWriteAbortRef.current = null;
    /*
     * 这次尝试有没有**进过宿主执行器**（`executeWpsPlan`）。
     *
     * 为什么单独记：探针绑定、登记、恢复标记、本地索引都在执行器**之前**，它们失败时
     * 一个单元格都不可能被写过 —— 这是本端亲眼看到的事实，不需要靠宿主恢复记录或
     * 账本游标反推。2026-11-01 真机（WPS 公式 B 首轮）恰恰相反：探针在首写前取消，
     * 却因为"找不到恢复记录"被归成未知，界面留下"待核对在途动作"。
     *
     * 它只回答"有没有进执行器"，不回答"执行器里写了没写"（后者仍由恢复记录证）。
     */
    let executorEntered = false;
    /*
     * 宿主观测（A1-E3）：执行器在每个动作窗口里数**真的进入宿主写 API 的调用**
     * （`wpsHostWriteCounter`），这里先收着，等账本 finish/suspend **之后**再补报。
     * 顺序是有意的：观测不能插在"写入 → 账本提交"之间，否则上报失败会变成新的
     * 中断窗口。失败也没关系 —— 少一条证据，不改执行结论。
     */
    const hostWriteAudits: HostWriteAudit[] = [];
    const flushHostWriteAudits = () => {
      if (!operationId || hostWriteAudits.length === 0) return;
      void reportWpsHostWrites(operationId, {
        ownerToken: wpsLedgerState?.ownerToken ?? null,
        entries: [...hostWriteAudits]
      }).catch(() => {
        // 观测失败只少一条证据：不重试、不打断、不改写任何执行结论。
      });
    };
    /*
     * **写前中止的唯一收尾** —— 一个单元格都还没写的那几条出口都读它。
     *
     * 三件事必须一起做，少一处就留下过时状态：
     *
     *  1. 恢复标记退回"原表未写入 / 保留需求后重新规划"。写入前那一步预置的是
     *     `executing + 写入状态未知 + 先核对原表` —— 那是对"已经进过写入"才成立的
     *     说法。中止时不退回，中断卡会一直说"写入结果无法确认，需要先核对"，并给
     *     一个核对入口（2026-11-01 真机：公式计划在登记处被拒，界面留下一条
     *     "待核对在途动作"）。
     *  2. 计划预览**不再是"待执行"**。审阅通道已经消费过这次尝试（`attempted` 按
     *     消息 id 记账，同一个 key 不会再跑），继续摆着"待执行"的形态等于把一个
     *     点了没反应的入口留在对话里。
     *  3. `zeroWriteAbortRef` 被记下来：主执行通道据此抛 `ReviewNotStartedError`，
     *     审阅条写"未执行"，而不是"本次执行需要核对"。
     *
     * **不新增任何"执行前确认"**：用户已经授权"先执行、后审阅、可选双视图"。
     * 这里只把**已经发生的事实**说对，下一步交回"重新读取并规划"。
     *
     * **不清理恢复材料，也不动授权**：中止发生在第一次宿主写入之前，本来就没有
     * 恢复材料，也没有已登记的执行需要撤回。
     */
    const abandonBeforeFirstWrite = (text: string, reason: string): void => {
      endActivity(activity, "failed");
      append({ role: "system", text });
      zeroWriteAbortRef.current = reason;
      /*
       * 同步落盘而不是 `advanceTaskResume`：后者经 `useEffect` 在 commit 之后才写，
       * 用户此刻重开窗格会读到还没改过来的 `unknown` —— 那正是这一步留下的假象。
       */
      persistTaskResumeNow(pendingPlanMessageId, WPS_NOT_EXECUTED_PATCH);
      markPlanPreview("not_written");
      setPendingPlan(null);
      setPendingPlanMessageId(null);
    };
    try {
      const currentSheetIndexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)].sort((a, b) => a - b);
      const previewSheetIndexes = plan.authorization.sheets.map((sheet) => sheet.index).sort((a, b) => a - b);
      if (JSON.stringify(currentSheetIndexes) !== JSON.stringify(previewSheetIndexes)) {
        throw new Error("授权工作表范围在预览后发生变化，请重新预览并确认。");
      }
      /*
       * **先同步落盘**"写入结果未知"，确认写进去了才动原表。
       *
       * 用同步路径而不是 `advanceTaskResume`（后者经 `useEffect` 异步落盘）：
       * 这里要的是顺序保证。落盘失败就**不写**——没有持久证据的写入一旦中断，
       * 用户看到的信息仍然是"原表未写入"。
       */
      const markerPersisted = persistTaskResumeNow(pendingPlanMessageId, {
        phase: "executing",
        blocker: "none",
        resumability: "reconcile",
        writeState: "unknown"
      });
      /*
       * 落盘失败就**当场放弃这次写入**。
       *
       * 这里不能"先写着再说"：一旦写到一半断线，本机既没有恢复标记也没有恢复点，
       * 卡片却还在说"原表未写入"。没有证据的写入比不写更糟 —— 用户会照着这句
       * 假话去手动改原表，把真正的现场彻底搞乱。
       */
      if (!markerPersisted) {
        abandonBeforeFirstWrite(
          "执行前恢复标记无法写入本机存储，已取消本次写入；原表未被修改。请清理加载项存储空间后重新预览并确认。",
          "执行前恢复标记无法写入本机存储，本次未写入原表。"
        );
        return;
      }
      /*
       * CAP-03 首写前持久登记：把执行身份、授权与**恢复描述**持久存到服务端账本，
       * 拿到有效写入权（ownerToken）才允许动原表。登记失败、身份缺失或服务端不可用
       * 一律中止 —— 没有持久证据的写入一旦中断，重开后无法判断"写没写"。
       *
       * 描述**不含目标值矩阵**（`writeValues.values` 等）：那些内容只停在本机内存，
       * 不随登记请求出站，也不落进服务端账本。
       *
       * 身份用 `wps-path:` 前缀（已保存工作簿的小写磁盘完整路径），不与 Office 的
       * `url:` 共享命名空间。同名异路径靠完整路径区分，表替换靠授权表名 + 索引。
       */
      operationId = `wps-execution-${newTaskId().slice("task-".length)}`;
      // 展示层归属：审阅失败后 `executionId` 为空，恢复操作区按同一 operationId 出现，
      // 靠它把「本次执行需要核对」状态卡与操作区对齐（不参与任何执行/撤销/授权判据）。
      wpsReviewExecutionOperationIdRef.current = { key: resultReview.getSnapshot().key, operationId };
      const workbookIdentity = wpsWorkbookIdentity(plan.authorization.workbookFullName);
      wpsLedgerState = null;
      if (workbookIdentity) {
        try {
          wpsLedgerState = await registerWpsWriteIntent({
            operationId,
            // 传**已确认的 WpsPreparedPlan**：描述投影在 `wpsExecutionLedger` 里
            // 一次性完成，登记请求不带任何单元格矩阵。
            prepared: plan,
            taskOrigin:{conversationId:chatHistory.activeConversationId,messageId:pendingPlanMessageId ?? `activity-${operationId}`},
            authorizedSheetNames: plan.authorization.sheets.map((sheet) => sheet.name),
            workbookIdentity,
            taskId: carried().taskId
          });
        } catch (error) {
          /*
           * 登记失败（服务端不可用 / 身份或计划不被接受）→ 中止写入，不静默继续。
           *
           * 这一条是 2026-11-01 真机的失败点：`turnErrorMessage(error)` 原样带上服务端
           * 的拒绝原因，所以**服务端必须一条原因一句话**（见
           * `main._validate_wps_recovery_descriptor`）。以前它把"来源越界 / 形状不符 /
           * 动作组合"合并成一句，用户与日志都分辨不出该改哪一处。
           */
          const detail = turnErrorMessage(error);
          abandonBeforeFirstWrite(
            `无法持久登记本次写入现场，已取消写入；原表未被修改。${detail}`,
            `无法持久登记这次写入现场，本次未写入原表。${detail}`
          );
          return;
        }
        if (!wpsLedgerState.ownerToken) {
          abandonBeforeFirstWrite(
            "服务端没有授予本次 WPS 写入权，已停止执行。",
            "服务端没有授予本次 WPS 写入权，本次未写入原表。"
          );
          return;
        }
        const pendingSaved = savePendingWpsExecution({
          schemaVersion: 1,
          operationId,
          conversationId: chatHistory.activeConversationId,
          activityMessageId: pendingPlanMessageId ?? `activity-${operationId}`,
          workbookIdentity,
          taskId: carried().taskId,
          createdAt: new Date().toISOString()
        });
        if (!pendingSaved) {
          // 本地发现索引写不进去：重开后无法自动定位这次执行。宁可中止，不留
          // "已经登记到服务端、却在本机找不到入口"的半截状态。
          abandonBeforeFirstWrite(
            "无法保存本次写入的本地恢复索引，已停止执行以避免丢失恢复入口。",
            "无法保存本次写入的本地恢复索引，本次未写入原表。"
          );
          return;
        }
      } else {
        /*
         * 拿不到稳定身份（未保存 / 非 `.xlsx`）就不写。
         *
         * 正常流程到不了这里 —— `prepareWpsPlan` 已经要求已保存的 `.xlsx` ——
         * 但守卫不能只靠上游：一旦上游放宽，这里若"没身份也照写"，就会变成
         * 一次**没有任何持久证据**的原表写入，中断后无法判断写没写。
         */
        abandonBeforeFirstWrite(
          "当前工作簿没有可用于跨关闭核对的稳定身份，已取消写入；原表未被修改。请先保存为 .xlsx 再提出任务。",
          "当前工作簿没有可用于跨关闭核对的稳定身份，本次未写入原表。"
        );
        return;
      }
      // The persisted discovery index now belongs to this replacement execution.
      setWpsRecovery(previous => previous && previous.operationId !== operationId &&
        previous.taskId === carried().taskId ? null : previous);
      /*
       * 从这里起，这份计划**属于** `operationId` 这一次执行。
       *
       * 必须在拿到写入权之后才记：登记失败会当场返回，那时并没有可恢复的执行身份，
       * 记下去只会留下一个"谁也收不了尾"的绑定。
       */
      pendingPlanExecutionRef.current = {
        plan,
        messageId: pendingPlanMessageId,
        operationId,
        revised: planRevised
      };
      /*
       * 探针的第四/第五个参数必须**同源**：`descriptor.resumeContext` 是
       * `wpsResumeContextOutcome(plan)` 的投影，原因也从同一个出口取。
       *
       * 2026-11-01 真机（WPS 公式 B 首轮）：这里只传了布尔值，没传原因，于是探针在
       * `recoverable=false` 时只能报兜底的"本次计划未登记可恢复的执行"；账本里更只剩
       * 一句"WPS 写入中断"。把原因带下来之后，验收失败会直接说清是哪一条判据没过。
       */
      const resumeOutcome = wpsResumeContextOutcome(plan);
      bindRecoveryProbe((import.meta.env.DEV || import.meta.env.VITE_ENABLE_RECOVERY_PROBE === "true"), workbookIdentity, operationId, plan.plan.actions, Boolean(wpsLedgerState?.ownerToken && wpsLedgerState.descriptor.resumeContext), resumeOutcome.reason ?? undefined);
      const registeredOperationId = operationId;
      // 从这里往下才可能碰到宿主写入；上面的每一步失败都必然是零写入。
      executorEntered = true;
      const record = await executeWpsPlan(getWpsApplication(), plan, (update) => {
        setHostStage(update.stage);
        setWriteProgress(update.message);
        updateActivity(activity, executionActivityUpdate(update));
      }, (reviews, executionId) => {
        // `executionId` 一定要记下来：撤销按钮与变更明细都按它归属，
        // 而**变化为空**的那次执行同样可能留下恢复点（例如整块写回原值），
        // 只按"有没有明细"记账会让那张卡拿不到自己的执行 id。
        reviewExecutionId = executionId;
        if (reviews.length === 0) return;
        changeReviewsRef.current.set(executionId, reviews);
      }, wpsLedgerState
        ? async (phase, checkpoint) => {
            if (!wpsLedgerState?.ownerToken) {
              throw new Error("WPS 写入权已经失效，已停止写入。");
            }
            if (phase === "before") {
              wpsLedgerState = await startWpsAction(registeredOperationId, {
                expectedRevision: wpsLedgerState.revision,
                ownerToken: wpsLedgerState.ownerToken,
                actionIndex: checkpoint.actionIndex,
                beforeSnapshot: {
                  sheetName: checkpoint.sheetName,
                  range: checkpoint.range,
                  type: checkpoint.type,
                  beforeFingerprint: checkpoint.beforeFingerprint
                }
              });
            } else {
              interruptRecoveryProbe((import.meta.env.DEV || import.meta.env.VITE_ENABLE_RECOVERY_PROBE === "true"), registeredOperationId, checkpoint.actionIndex);
              wpsLedgerState = await completeWpsAction(registeredOperationId, {
                expectedRevision: wpsLedgerState.revision,
                ownerToken: wpsLedgerState.ownerToken,
                actionIndex: checkpoint.actionIndex,
                checkpoint: {
                  sheetName: checkpoint.sheetName,
                  range: checkpoint.range,
                  type: checkpoint.type,
                  beforeFingerprint: checkpoint.beforeFingerprint,
                  afterFingerprint: checkpoint.afterFingerprint
                }
              });
            }
          }
        : undefined,
        operationId, {
          taskId: wpsLedgerState?.taskId,
          // 首写前落盘：恢复包失败会在这里抛出，执行器不会动原表一格。
          persistMaterial: persistWpsRecoveryPackage
        },
        (entry) => { hostWriteAudits.push(entry); });
      updateActivity(activity, {
        id: "verified-result",
        label: "写入与回读核对完成",
        phase: "verifying",
        note: "动作回读与恢复点已核对。",
        facts: [
          { label: "操作", value: `${record.actions.length} 步` },
          { label: "已核对", value: `${plan.totalCells} 个单元格` },
          { label: "恢复", value: SESSION_RECOVERY_LABEL }
        ]
      });
      endActivity(activity, "completed");
      setUndoRecord(record);
      completedRecord = record;
      // 写入与回读都完成：提交服务端完成回执，释放恢复索引。回执失败只提示，不推翻
      // 已经发生的写入 —— 服务端账本仍保留这次执行，重开后可核对或补记。
      if (operationId && wpsLedgerState?.ownerToken) {
        try {
          wpsLedgerState = await finishWpsExecution(operationId, {
            expectedRevision: wpsLedgerState.revision,
            ownerToken: wpsLedgerState.ownerToken,
            result: { actionCount: record.actions.length, cellCount: plan.totalCells, verified: record.state === "verified" }
          });
          clearPendingWpsExecution(operationId);
        } catch (error) {
          append({ role: "system", text: `写入已完成，但完成回执提交失败；重开面板后可核对本次执行。${turnErrorMessage(error)}` });
        }
        flushHostWriteAudits();
      }
      advanceTaskResume(pendingPlanMessageId, {
        phase: "executing",
        blocker: "none",
        resumability: "unavailable",
        writeState: "confirmed_result"
      });
      /*
       * 执行完成之后**保留这份计划的摘要**。
       *
       * 为什么不能直接丢掉：新流程里计划卡不再是"确认入口"，但它承载着用户事后
       * 复核所需的**事实**——采用了哪些口径、有哪些补充说明、格式动作具体改什么、
       * 行高列宽是"影响整行/整列"。执行一结束就把这些抹掉，用户看到的是
       * "已经改了"，却看不到"按什么口径改的、改的是格式还是值"。
       */
      if (pendingPlanMessageId) setExecutedPlan({ messageId: pendingPlanMessageId, plan, revised: planRevised });
      markPlanPreview("executed");
      setPendingPlan(null);
      setPendingPlanMessageId(null);
      updateMessages((current) => current.map((item) => item.id === activity.id ? {
        ...item,
        verification: {
          executionId: record.executionId,
          actionCount: plan.actions.length,
          cellCount: plan.totalCells,
          // `status` 只表达"这张卡记录的是哪次已执行写入 / 后来被撤销了"，
          // 写入本身好不好由 `outcome` 说，别拿它冒充"验证通过"。
          status: "recorded",
          actionTitle: redactCredentials(formatReadablePlanTitle(plan.plan).title),
          outcome: "readback_passed",
          targets: plan.actions.map((action) => ({
            type: action.type,
            sheetName: redactCredentials(action.sheetName),
            range: action.range
          }))
        }
      } : item));
      onReviewRegistration(wpsLedgerState !== null);
      return record;
    } catch (error) {
      // CAP-03：写失败时把服务端账本挂起（有在途动作则 needs_reconciliation）。
      // 挂起失败只提示，不掩盖已经发生的写入 —— 账本里 in_flight 状态仍可核对。
      if (operationId && wpsLedgerState?.ownerToken && wpsLedgerState.status === "running") {
        try {
          /*
           * 把**真实原因**落账，别再写死通用文案。
           *
           * 2026-11-01 真机（WPS 公式 B 首轮）：这次失败发生在 `bindRecoveryProbe`
           * 的可恢复性闸上（`descriptor.resumeContext` 为空 ⇒ 探针 fail-closed），
           * 但账本里只留下"WPS 写入中断，需要核对现场"，事后完全看不出最初失败点，
           * 也看不出这一轮其实一次宿主写都没发。`code` 按原因粗分两类，`message`
           * 用界面同一份 `turnErrorMessage` —— 用户看到什么，账本就记什么。
           */
          const detail = turnErrorMessage(error);
          wpsLedgerState = await suspendWpsExecution(operationId, {
            expectedRevision: wpsLedgerState.revision,
            ownerToken: wpsLedgerState.ownerToken,
            code: (error as { name?: string } | null)?.name === "RecoveryProbeCancelledError"
              ? "WPS_RECOVERY_PROBE_CANCELLED"
              : "WPS_EXECUTION_INTERRUPTED",
            message: detail.slice(0, 2000)
          });
        } catch {
          // 挂起失败：服务端账本保持 running + 在途动作，重开后核对路径仍能接手。
        }
        flushHostWriteAudits();
      }
      let latest: WpsUndoRecord | null = null;
      /** 读取宿主存储本身失败 —— 与"读到了但没有记录"是两件事，不能合并。 */
      let evidenceReadFailed = false;
      try {
        latest = latestWpsUndo(getWpsApplication());
        setUndoRecord(latest);
      } catch {
        setUndoRecord(null);
        evidenceReadFailed = true;
      }
      /*
       * 归属只认 `executionId`。曾经的 `planId` + 时间戳只是"像是这一次"的旁证：
       * 同一份计划执行第二次时，它也成立，会把恢复点算到上一次头上。
       */
      const reviewId = reviewExecutionId;
      /*
       * 证据读的是**按 executionId 查到的原始记录**，而不是 `latestWpsUndo`：
       * 后者只返回"当前还能撤销"的那一条，会把 `restored`（执行器已把区域放回写前）
       * 与 `ready`/`applying` 中间态一起过滤掉 —— 而 `restored` 恰恰是"未开始写入"
       * 唯一的正面证据。
       */
      let rawRecord: WpsUndoRecord | null = null;
      if (reviewId && !evidenceReadFailed) {
        try {
          rawRecord = wpsUndoRecordFor(getWpsApplication(), reviewId);
        } catch {
          evidenceReadFailed = true;
        }
      }
      /*
       * 失败之后**只有拿到正面证据**才敢断言原表的状态：
       * - `restored` → 未开始写入；
       * - `verified` → 写完并回读过；
       * - 部分写入 / 现场冲突 → 需要核对；
       * - 读失败、回执丢失、找不到记录、中间态 → **一律未知**。
       * 把任何一项折成"未写入"，就是对着可能已被改过的原表说假话。
       */
      const evidence: WpsWriteEvidence = classifyWpsWriteEvidence({
        executionId: reviewId,
        record: rawRecord,
        readFailed: evidenceReadFailed
      });
      /*
       * `ownerActive === false` 是"这次执行在账本侧确实没人还在跑"的唯一出口：
       * 服务端按 `status == "running"` 且租约未过期算 `ownerActive`（见 `_wps_state_payload`），
       * 所以**挂起失败**（`suspend` 被下面的 `catch` 吞掉、账本仍 running）时它是 `true`，
       * 本端仍握着执行权 —— 这时清掉本机待办与恢复入口，等于把一份服务端认为仍在进行的
       * 执行从本端抹掉。别再补一行 `status !== "running"`：它与这条判据是同一件事的两种
       * 写法，服务端保证二者同步，多写一层只会多一层抓不到变异的装饰。
       */
      const ledgerSaysNothingStarted = operationId != null &&
        wpsLedgerState?.operationId === operationId && wpsLedgerState.nextActionIndex === 0 &&
        wpsLedgerState.inFlightActionIndex == null && wpsLedgerState.ownerActive === false;
      /*
       * **零写入只有两种证明**，读的是两件**不同**的事实；除此之外一律按"可能写过"
       * 处理（保留核对入口与恢复材料），这不是保守，是唯一说得通的结论：
       *
       * 1. `neverEnteredExecutor`（`!executorEntered`）：`executeWpsPlan` 都没被调用。
       *    探针绑定、登记、恢复标记、本地索引都在执行器之前，任何一步失败都不可能
       *    有宿主写入 —— 这是本端**亲眼看到**的事实（2026-11-01 真机：探针在首写前
       *    取消，却因为"找不到恢复记录"被归成未知，界面留下"待核对在途动作"）。
       * 2. `restoredOnHost`：宿主恢复记录 `restored`（执行器自己的结论：没有任何动作
       *    报过写入，现场已放回写前）**且**账本零游标、无在途、执行权已释放。
       *    两件事必须同时成立：记录证明现场，账本证明没有第二个持有者还在写。
       *
       * **`unknown` + 账本零游标不算证明**（曾被我当成第三条，已删除）：
       * 账本游标记的是"服务端已开始第几个动作"，而宿主写入发生在动作回执之前 ——
       * 首格写成功、回执还没落盘时失败，账本同样是零游标、无在途、执行权已释放，
       * 但原表第一格已经被改过。拿它收尾等于对着可能已被改过的表说"没写过"。
       * 证据读失败（`evidenceReadFailed`）同理：读不到 ≠ 没写过。
       *
       * 两条都保留 `ownerActive === false`（在 `ledgerSaysNothingStarted` 里）：挂起
       * 失败时账本可能仍是 running，本端仍握着执行权 —— 那时清掉待办等于把一份
       * 服务端认为仍在进行的执行从本端抹掉。
       */
      const neverEnteredExecutor = !executorEntered;
      const restoredOnHost = evidence.kind === "not_started" && ledgerSaysNothingStarted;
      const zeroWriteProven = neverEnteredExecutor || restoredOnHost;
      /*
       * 两种证明的**说法不同**：一个是"根本没走到写入"，一个是"写前状态已被证实
       * 回到原样"。合并成一句会让用户以为每次都是同一种现场，尤其第二种将来若
       * 出现"执行器中止前已建立快照"，用户需要知道该看哪里。
       */
      const notExecutedNote = neverEnteredExecutor
        ? "（这次执行没有进入写入阶段，原表未被修改。）"
        : restoredOnHost
          ? "（恢复记录显示区域已回到写入前状态，原表未被修改。）"
          : "";
      if (zeroWriteProven) {
        if (operationId) {
          clearPendingWpsExecution(operationId);
          setWpsRecovery(current=>current?.operationId===operationId ? null : current);
        }
      } else if (operationId && wpsLedgerState) {
        // A write may have started: preserve the durable recovery entrance.
        await refreshWpsRecoveryVerdict(operationId, wpsLedgerState.taskId, wpsLedgerState);
      }
      const partiallyWritten = !zeroWriteProven && evidence.kind === "needs_review";
      if (pendingPlanMessageId) {
        // 这条不需要抢在某个动作之前，走常规的异步落盘即可。
        // 一并记下执行身份：会话内还能靠它做只读核对（CAP-03 的跨关闭账本还没实现）。
        advanceTaskResume(pendingPlanMessageId, {
          ...(zeroWriteProven ? WPS_NOT_EXECUTED_PATCH : taskResumePatchForEvidence(evidence)),
          ...(reviewId ? { operationId: reviewId } : {})
        });
      }
      endActivity(activity, zeroWriteProven ? "failed" : evidence.kind === "not_started" ? "failed" : "warning");
      // §6.5：先展示实际变更（哪些步写入了、哪些没写），由用户决定撤销还是重新生成计划。
      // 不自动重试，也不拿这份 after 当新计划的 before。
      append({
        role: "system",
        text: `${error instanceof Error ? error.message : "WPS 写入失败。"}${zeroWriteProven ? notExecutedNote : evidenceSuffix(evidence)}`,
        taskOriginLabel: taskMessageOrigin(plan.authorization.workbookName, operationId ?? writeTaskId),
        ...(reviewId && changeReviewsRef.current.has(reviewId)
          ? { changeReviewExecutionId: reviewId }
          : {}),
        /*
         * 写失败 ≠ 没有恢复点。只要这一次执行真的留下了恢复资料（`needs_review`），
         * 就必须给出结果卡（`outcome: "partial"`），并把撤销入口挂在**它**上面 ——
         * 否则用户只能从抽屉里看到一个不知道属于哪次执行的恢复点。
         * 拿不到执行 id、或宿主里查不到对应记录时**不画卡**：没有证据就不画。
         */
        ...(partiallyWritten && latest
          ? {
              verification: {
                executionId: latest.executionId,
                actionCount: plan.actions.length,
                cellCount: plan.totalCells,
                status: "recorded" as const,
                actionTitle: redactCredentials(formatReadablePlanTitle(plan.plan).title),
                outcome: "partial" as WpsExecutionOutcome,
                targets: plan.actions.map((action) => ({
                  type: action.type,
                  sheetName: redactCredentials(action.sheetName),
                  range: action.range
                }))
              }
            }
          : {})
      });
      if (zeroWriteProven)
        throw new ReviewNotStartedError(error instanceof Error ? error.message : "写前恢复准备失败；原表未被修改。");
    } finally {
      settleRecoveryProbe((import.meta.env.DEV || import.meta.env.VITE_ENABLE_RECOVERY_PROBE === "true"), operationId);
      writeBackInFlight.current = false;
      setHostStage(null);
      setWriteProgress(null);
    }
    return completedRecord ?? undefined;
  };

  /**
   * 撤销**某一次具体执行**。入口有两处（执行结果卡内 / 备份抽屉的快捷入口），
   * 但归属键只有一个：`executionId`。绝不按"最近一次"或消息位置猜。
   *
   * 只有当前会话里活跃的那个恢复点本人才可点，所以这里再核一次 id：
   * 卡片上的按钮万一因历史/重开而残留，也不会撤销到别的执行上去。
   */
  const undoExecution = async (
    executionId: string,
    fromResultReview = false,
    origin: "undo" | "discard" = "undo"
  ): Promise<boolean> => {
    if (fromResultReview ? baseBusy : busy) return false;
    const nativePrepared=nativeRecordPrepared(executionId);
    if(nativePrepared) {
      await discardNativePlan(nativePrepared);
      setUndoRecord(null);
      updateMessages(items=>items.map(message=>message.verification?.executionId===executionId
        ? {...message,verification:{...message.verification,status:'undone'}}:message));
      if(!fromResultReview) await resultReview.settleExternally(executionId);
      return true;
    }
    // 审阅重开会从持久恢复包水合宿主记录，React 的旧会话状态不代表当前栈顶。
    const record = latestWpsUndo(getWpsApplication());
    if (!record) throw new Error("本次执行缺少可用恢复材料，未撤销任何任务。");
    if (record.executionId !== executionId) {
      throw new Error("本次执行不是当前恢复栈顶，未撤销其他任务。");
    }
    if (!(await targetGuard.check())) return false;
    if (latestWpsUndo(getWpsApplication())?.executionId !== executionId) {
      throw new Error("核对期间恢复栈已变化，未撤销任何任务，请重新核对。");
    }
    /*
     * 撤销**不新增执行过程卡片**：逐步进度只进内部单行指示（`writeProgress`），
     * 不进对话。原入口靠 `undoingExecutionId` 改字、变灰，防重复点击。
     * 内部的身份校验、逐动作恢复与回读核对一步都没少（见 `undoWpsExecution`）。
     */
    setUndoingExecutionId(executionId);
    setHostStage("undoing");
    setWriteProgress("正在核对撤销条件…");
    try {
      if(record.resume?.context.calculatedResultEvidence?.cellCopy){
        const latest=await getWpsExecutionStatus(record.executionId);
        if(latest.successorOperationId)throw new Error("原执行已交接，不能撤回旧前缀；请处理后继更新。");
        await claimCellCopyRestore("wps",latest.operationId,latest.revision);
      }
      await undoWpsExecution(getWpsApplication(), record.executionId, (update) => {
        setWriteProgress(update.message);
      });
      /*
       * 原表已经回到执行前 ⇒ 这份本机恢复材料再没有任何用途（续跑、核对、放弃都失效了）。
       * 这里是**唯一**的终态回收点：执行成功时**不许**删，那时审阅还没做。
       * 回收失败不影响撤销结果（`retireWpsRecoveryPackage` 内部吞掉），材料随保留期到期。
       */
      retireWpsRecoveryPackage(record.executionId);
      /*
       * 服务端留痕：用户**确实**把这次执行撤回了（原表已回到执行前）。
       *
       * 两条入口在这里合流，区别只由 `origin` 给出 —— 它就是那个已经在用的区分：
       * `"discard"` = 审阅阶段点「放弃变更」⇒ `abandoned`；`"undo"` = 确认之后点
       * 「撤销本次执行」⇒ `undone`。两者**不许互相冒充**（服务端只有一个判据）。
       *
       * best-effort：`recordExecutionDisposition` 永不抛错。留痕只是观测，失败不该把
       * 一次已经成功的恢复改判成失败，也不该再弹一条错误。
       */
      const disposition: ExecutionDisposition = origin === "discard" ? "abandoned" : "undone";
      void recordExecutionDisposition(
        (id, kind) => sendExecutionDisposition("wps", id, kind),
        record.executionId,
        disposition
      );
      /*
       * 这张恢复卡属于刚刚被撤销的那次执行 ⇒ 必须收掉。
       *
       * 它的结论（「需重新规划」/「可以继续」/「已写完待审阅」）全部以"原表还留着这次
       * 写入"为前提，而现场已经回到执行前。以前这里只更新结果卡与撤销栈，卡面会一直
       * 挂着「需重新规划」，用户以为还有一件事没做完（2026-11-02 真机）。
       */
      if (wpsRecoveryRef.current?.operationId === record.executionId) {
        clearPendingWpsExecution(record.executionId);
        setWpsRecovery(null);
      }
      // 重新问宿主：撤销成功后那条记录已变成 `restored`，不再是活跃恢复点；
      // 若更早的执行还留着可撤销记录，`latestWpsUndo` 会把它交出来（真正的 LIFO 栈）。
      try {
        setUndoRecord(latestWpsUndo(getWpsApplication()));
      } catch {
        setUndoRecord(null);
      }
      // 区域已回到执行前，这份对照描述的现场不再存在：按 §7 生命周期一并释放，
      // 而不是留着一张写着"已写入并回读"的过期明细。
      // 但"改过又撤销"本身是操作记录，只摘掉单元格内容后留一句摘要。
      const released = changeReviewsRef.current.get(record.executionId);
      if (released && released.length > 0) {
        changeReviewSummariesRef.current.set(
          record.executionId,
          released.map((review) => ({ ...changeReviewSummary(review), sheet: redactCredentials(review.sheet) }))
        );
      }
      changeReviewsRef.current.delete(record.executionId);
      // 结果卡回标「已撤销并恢复」—— 这是撤销成功的唯一权威展示位。
      updateMessages((current) => current.map((message) =>
        message.verification?.executionId === record.executionId
          ? {
              ...message,
              verification: {
                ...message.verification,
                status: "undone",
                abandoned: origin === "discard"
              }
            }
          : message
      ));
      /*
       * 该执行已被撤销 ⇒ 它的「保存为工具」资格一并作废。
       * 不能拿"已经被撤销的写入"去固化工具：清掉已验证身份，让任何仍开着的保存
       * 对话框进入"资格已失效"（确认按钮禁用；`saveToolInvalidationReason` 在确认
       * 时再拦一道），并复位已勾选的风险确认项，不留任何已批准的状态。
       */
      /*
       * 从**结果卡**撤销之后，固定操作条与审阅状态必须同步收尾：
       * 否则它会继续显示"请查看主表中的执行结果"并提供「确认变更」，
       * 而那份结果已经被还原了。`settleExternally` 只同步状态、不再次恢复。
       *
       * 记下这一次，收尾消息效应据此**跳过**：用户点「撤销」时不该再听到一句
       * 「已放弃并恢复」—— 那是「放弃变更」的结果文案，两件事不能重复反馈。
       */
      if (origin === "undo") {
        undoSettledExecutionIdRef.current = record.executionId;
        await resultReview.settleExternally(record.executionId);
      }
      if (verifiedPlanForSaveRef.current?.executionId === record.executionId) {
        verifiedPlanForSaveRef.current = null;
      }
      if (saveToolContextRef.current?.executionId === record.executionId) {
        setApproveFixedContent(false);
        setApproveDestructive(false);
      }
      /*
       * 最多一条简短成功消息，且只属于「撤销」这条路径。
       * 「放弃变更」走的是 `resultReview.discard()` 自己的恢复，它的结果文案由
       * 收尾消息效应给（"已放弃并恢复：…"），这里再补一句就成了两条。
       */
      if (origin === "undo") {
        append({
          role: "assistant",
          text: `已撤销「${record.planTitle}」，并回读确认恢复成功。`,
          feedback: {
            executionId: record.executionId,
            kind: "undone",
            text: "已撤销本次执行：工作簿已回读确认恢复。"
          }
        });
      }
      return true;
    } catch (error) {
      if (origin === "discard" && error instanceof ReviewTargetConflictError) throw error;
      try {
        setUndoRecord(latestWpsUndo(getWpsApplication()));
      } catch {
        setUndoRecord(null);
      }
      /*
       * 失败/冲突**不静默、不误报成功**：结果卡保持原状（不会变成"已撤销"），
       * 这里只说真实状态。撤销是逐动作反序写的，中途失败时"已处理的区域保持
       * 恢复后、未处理的区域保持执行后"是可能的中途现场 —— 所以用只读核对
       * (`inspectWpsUndoRecord`) 看清现场再下结论，不猜。
       */
      const reason = error instanceof Error ? error.message : "WPS 撤销失败。";
      /*
       * 全目标回读失败（`WpsUndoResidualError`）不能再用 `inspectWpsUndoRecord` 的三态
       * 重新解释一遍：那个核对只读"报过写入"的动作 —— 正是把残留漏掉的那一侧。
       * 残留区域清单只认执行器交出来的那一份，界面照抄，不另算。
       */
      const residual = error instanceof WpsUndoResidualError ? error : null;
      const inspection = residual ? null : inspectWpsUndoRecord(getWpsApplication(), record.executionId);
      const state = residual
        ? [
            residual.regions.length ? `「${residual.regions.join("、")}」仍是执行后的内容` : "",
            residual.unreadable.length ? `「${residual.unreadable.join("、")}」无法回读核对` : ""
          ].filter(Boolean).join("；") + "。恢复资料已保留，现场没有被继续改动。"
        : inspection!.kind === "not_started"
          ? "目标区域已全部回到执行前状态，但恢复记录未能收尾，请重试一次。"
          : inspection!.kind === "conflict"
            ? "目标区域处于部分恢复状态：一部分已回到执行前，一部分仍是执行后。"
            : inspection!.kind === "unknown"
              ? `无法确认目标区域当前状态：${inspection!.detail}`
              : "目标区域未做任何修改，仍是执行后的状态。";
      append({
        role: "system",
        text: `撤销未完成：${reason} ${state}`,
        errorDetail: [
          `执行：${redactCredentials(record.planTitle)}`,
          `执行身份：${record.executionId}`,
          residual
            ? `全目标回读：${[...residual.regions, ...residual.unreadable].join("、")}`
            : `现场核对：${inspection!.kind === "conflict" ? inspection!.detail : inspection!.kind}`,
          `原因：${redactCredentials(reason)}`
        ].join("\n")
      });
      return false;
    } finally {
      setUndoingExecutionId(null);
      setHostStage(null);
      setWriteProgress(null);
    }
  };
  /*
   * `origin` 让恢复知道自己是**被谁触发**的：
   *  - `"discard"`：用户点了「放弃变更」，结果文案走放弃那一套（收尾消息效应），
   *    这里不再补一句"已撤销…"，避免同一件事出现两条成功消息；
   *  - `"undo"`：用户点了撤销入口，成功消息由 `undoExecution` 给。
   * 两条路径都复用同一个恢复实现（算法不变），只是**反馈分工**不同。
   */
  resultUndoRef.current = (id, origin) => undoExecution(id, true, origin ?? "undo");
  const resultFacts = useRef({ pendingPlan, pendingPlanMessageId, authorizationRevision });
  resultFacts.current = { pendingPlan, pendingPlanMessageId, authorizationRevision };
  useEffect(() => {
    const id=resultReviewState.executionId;
    if(scopeSource!=='workbook' || !id || resultReviewState.phase!=='reviewing' || resultReviewState.pending) return;
    const prepared=nativeRecordPrepared(id);
    try {
      if(!prepared || String(wpsReadWorkbook(getWpsApplication())?.FullName ?? '')!==prepared.authorization.workbookFullName) return;
    } catch {return;} // Closed/replaced host wrappers cannot acknowledge receipt.
    // This effect follows the rendered, usable original review, not send_json.
    // Failure keeps the original recovery grant; it never retries a write.
    void acknowledgeNativeReviewReceipt(id).catch(()=>undefined);
  }, [scopeSource,workbookIdentityKey,resultReviewState.executionId,resultReviewState.phase,resultReviewState.pending]);
  useEffect(() => {
    const snapshot = resultReview.getSnapshot();
    if (scopeSource!=='workbook' || !workbookIdentityKey || baseBusy || pendingPlan || snapshot.pending || snapshot.phase==='reviewing') return;
    let active=true;
    const isCurrent = () => {
      const liveSnapshot = resultReview.getSnapshot();
      return active && !resultFacts.current.pendingPlan && !liveSnapshot.pending && liveSnapshot.phase!=='reviewing' &&
        currentWpsWorkbookIdentity(getWpsApplication()) === workbookIdentityKey;
    };
    void recoverNativeReview(getWpsApplication(),isCurrent).then(recovered=>{
      if(!recovered || !isCurrent()) return;
      setPendingPlan(recovered.prepared);
      setPendingPlanMessageId(recovered.messageId);
    }).catch(()=>undefined);
    return ()=>{active=false;};
  }, [scopeSource,workbookIdentityKey,baseBusy,pendingPlan]);
  /*
   * 结果审阅通道：计划就绪即在**既有授权范围内**执行到主表，随后由固定操作条
   * 承担「双视图对比 / 放弃变更 / 确认变更」。
   *
   * 为什么不再有"写入前确认"这一步：用户已明确授权"先执行、后审阅、可选双视图"。
   * 执行仍受全部守卫约束（授权边界、计划校验、执行前复核、恢复点、回读），
   * 变化只在**确认时机**——确认的对象从"这份计划"变成"主表中的实际结果"。
   * 因此执行期不改写保存工具资格，
   * 那件事由 `accepted()` 在用户确认之后做。
   */
  useEffect(() => {
    if (!pendingPlan || !pendingPlanMessageId || baseBusy || resultReviewState.pending || resultReviewState.phase === 'reviewing') return;
    const prepared = pendingPlan, key = pendingPlanMessageId, revision = authorizationRevision;
    const reviewIdentity = wpsWorkbookIdentity(prepared.authorization.workbookFullName);
    const planKey = JSON.stringify(prepared.plan);
    // 本次审阅标记的**完整随机公式**：mark 阶段生成、showBefore 建副本时用来按完整公式
    // 清掉被 Copy() 带进副本的本次规则（不用前缀匹配，避免误删另一轮审阅的标记）。
    let currentMarkFormula: string | null = null;
    /*
     * 绑定属于"**本次**审阅"。开跑就先解掉上一轮可能留下的绑定：
     * 它若不清除，一次没有正常收尾的旧审阅会一直把某本工作簿认成"本次副本"，
     * 新的一次审阅反而被它带偏。
     */
    releaseWpsReviewTarget();
    const isCurrent = () => {
      const now = resultFacts.current;
      return now.authorizationRevision === revision && (!now.pendingPlan || now.pendingPlan === prepared) &&
        JSON.stringify(prepared.plan) === planKey &&
        /*
         * 原表身份：双视图打开后 WPS 会把**副本**激活成 `ActiveWorkbook`，直接读活动簿
         * 就会把副本判成"换了工作簿"，于是用户什么都没做却被拦下（真机症状）。
         * `wpsReadWorkbook` 只在"活动簿就是本次审阅那份副本、且原表仍在场"时解析回原表；
         * 切到无关工作簿、原表被关掉，它仍然返回活动簿 ⇒ 该拦的还是拦得住。
         */
        String(wpsReadWorkbook(getWpsApplication())?.FullName ?? '') === prepared.authorization.workbookFullName;
    };
    setResultTitle(prepared.plan.title);
    void resultReview.start(key, {
      isCurrent,
      /*
       * 执行前只留**内存快照**，不建副本。
       *
       * 旧实现（已删）在这里就直接建副本：于是"宿主支持工作表复制"变成了写入的前置条件，
       * 用户根本没点双视图也会被挡下（真机与替身都会）。
       * 副本改在 `showBefore` 里建 —— 那是用户真的要看执行前状态的时候。
       */
      prepare: async () => {
        if (!isCurrent()) throw new Error('当前计划或授权已变化，未执行。');
        if (nativeSessionContext(prepared)) return nativeBeforeResult(prepared);
        assertWpsPlanSourceCurrent(getWpsApplication(), prepared);
        return captureWpsBeforeResult(getWpsApplication(), prepared);
      },
      execute: async before => {
        if (nativeSessionContext(prepared)) {
          const record=await commitNativePlan(prepared,key);
          // A verified receipt belongs to its original book even when marking is skipped after a switch.
          if (reviewIdentity) reviewMarkerOwner.current = { identity: reviewIdentity, executionId: record.executionId };
          recordNativePlanPreview(key, record.executionId);
          setUndoRecord(record);
          setPendingPlan(null);
          append({role:'assistant',text:'已在当前原生会话执行一次并回读；放弃仅在本会话有效。',verification:{
            executionId:record.executionId,actionCount:prepared.actions.length,cellCount:prepared.totalCells,status:'recorded',outcome:'readback_passed',
            targets:prepared.actions.map(action=>({type:action.type,sheetName:action.sheetName,range:action.range}))}});
          return {record,executionId:record.executionId,persistence:'session',verified:true,undoable:true};
        }
        let persistence: 'session' | 'ledger' = 'ledger';
        const record = await executePendingPlan(registered => { persistence = registered ? 'ledger' : 'session'; });
        if (!record) {
          /*
           * **写前中止 = 未执行**（`not_started`），不是"需要核对"。
           *
           * 与 `executePendingPlan` 里那条 `noActionStarted` 的差别是证据来源：那里靠
           * 账本现场（动作序号仍是 0、没有在途动作、写入权已失效）证明"一个动作都没
           * 开始"；这里更早 —— 连登记都没成功，账本里根本没有这次执行
           * （`wpsLedgerState` 为 null），没有任何现场可读。结论相同，但**不能合并**：
           * 合并就得让"登记失败"也去读账本，而那时账本是空的，条件恒假 —— 那正是
           * 2026-11-01 真机上"未执行"被报成"本次执行需要核对"的原因。
           */
          const zeroWriteReason = zeroWriteAbortRef.current;
          throw zeroWriteReason
            ? new ReviewNotStartedError(zeroWriteReason)
            : new Error('执行未完成，请检查执行记录与恢复入口；不会自动重试。');
        }
        if (reviewIdentity) reviewMarkerOwner.current = { identity: reviewIdentity, executionId: record.executionId };
        if (!await saveReviewBefore('wps', reviewIdentity ?? '', record.executionId, prepared.authorization.sheets.map(sheet => sheet.name), before))
          append({ role: 'system', text: '执行前快照保留在当前窗格；本机持久存储不可用，刷新后可能无法重新打开完整比对。' });
        return { record, executionId: record.executionId, persistence, verified: true, undoable: true };
      },
      mark: receipt => {
        if (nativeSessionContext(prepared)) return markNativePlan(prepared);
        // 公式在**第一次 Add 之前**就交给这里：标记建到一半失败时双视图仍能按它
        // 精确清掉本次残留（`markWpsResult` 会先回调公式、再抛错）。
        const marks = markWpsResult(getWpsApplication(), prepared, formula => { currentMarkFormula = formula; }, receipt.executionId);
        return Promise.resolve(marks);
      },
      clearMarker: marks => nativeSessionContext(prepared) ? clearNativePlanMarks(prepared) : Promise.resolve(clearWpsResultMarks(getWpsApplication(), marks)),
      comparisonSheets: before => [...new Set(before.prepared.actions.map(action => action.sheetName))],
      showBefore: async (before, _receipt, sheet) => {
        /*
         * 只有用户**真的**点「双视图对比」时才建立副本，而且必须按**执行前快照**重建。
         *
         * 不能拿"复制当前表"当执行前副本：执行已经发生，复制到的是执行后状态，
         * 对比就失去意义；拿预览快照去比对已经变过的原表还会直接抛错。所以走
         * `stageWpsBeforeComparison`。
         */
        const staged = nativeSessionContext(prepared)
          ? await showNativeComparison(getWpsApplication(),before)
          : stageWpsBeforeComparison(getWpsApplication(), before, currentMarkFormula ?? undefined, sheet);
        const native=nativeComparisonContext(staged);
        if(native)native.onComparisonSheet=name=>{
          const current=resultReview.getSnapshot();
          if(resultReview.getComparisonCopy()===staged&&current.key&&current.comparing&&!current.pending&&current.comparisonSheet!==name)
            resultReview.acknowledgeComparisonSheet(current.key,staged,name);
        };
        /*
         * 副本一建立就登记"本次审阅的目标绑定"：之后 WPS 把副本激活成活动簿时，
         * 确认/放弃与范围核对仍按**原表**进行，而不是把副本当成新授权目标。
         * 只认本次创建时记下的身份，无关工作簿不受影响（见 `wpsResultReviewTarget`）。
         */
        bindWpsReviewTarget({
          original: staged.original,
          originalIdentity: identityOf(staged.original) ?? {
            name: staged.plan.authorization.workbookName,
            fullName: String(staged.plan.authorization.workbookFullName ?? ""),
            path: staged.plan.authorization.workbookPath ?? null
          },
          copyIdentity: {
            name: staged.copyIdentity.name,
            fullName: String(staged.copyIdentity.fullName ?? ""),
            path: staged.copyIdentity.path ?? null
          },
          writeSheet: { index: staged.writeSheet.index, name: staged.writeSheet.name },
          ...(native?{copySheets:prepared.actions.map(action=>({index:action.sheetIndex,name:action.sheetName}))}:{})
        });
        return staged;
      },
      /*
       * 副本侧"本次标记没清干净"**必须说出来**：那种情况下两张表可能显示同样的
       * 高亮，用户会把执行前状态看成执行后状态。清掉了就返回 null，保留原有提示。
       */
      suspendComparison: async copy => {
        if(nativeComparisonContext(copy)) {await suspendNativeComparison(copy);return null;}
        return suspendWpsComparison(getWpsApplication(),copy);
      },
      switchComparison: async (copy, sheet) => {
        if (nativeComparisonContext(copy)) {
          if (!copy.plan.actions.some(action=>action.sheetName===sheet)) throw new Error('工作表不属于本次待审阅任务。');
          await activateNativeComparison(copy,sheet);
          return true;
        }
        return switchWpsBeforeComparison(getWpsApplication(), copy, sheet);
      },
      saveComparisons: (receipt, copies) => nativeSessionContext(prepared) ? Promise.resolve() : saveWpsComparisonCopies(currentWpsWorkbookIdentity(getWpsApplication()) ?? '', receipt.executionId, copies),
      activateComparison: async copy => {
        if (nativeComparisonContext(copy)) {await activateNativeComparison(copy);return;}
        activateWpsBeforeComparison(getWpsApplication(), copy);
      },
      comparisonHelp: copy => ({ scope: copy.snapshotScope, layout: copy.comparisonLayoutHelp }),
      comparisonNotice: copy => {
        const marks = copy.reviewMarks;
        if (!marks || marks.unconfirmed === 0) return copy.snapshotNotice ?? null;
        return [copy.snapshotNotice, `执行前副本的审阅标记未能核实清理（${marks.unconfirmed} 处区域，可能读不到或删不掉）；两张表可能显示相同底色，请以原表与回读结果为准。`].filter(Boolean).join(' ');
      },
      copyIdentity: copy => `${copy.copyIdentity.fullName ?? ""}:${copy.copyIdentity.name}`,
      closeBefore: async before => {
        if (nativeComparisonContext(before)) {
          await suspendNativeComparison(before);
          releaseWpsReviewTarget();
          return null;
        }
        const outcome = discardWpsNativeComparison(before);
        const settled = outcome === 'closed' || outcome === 'already_closed';
        // 副本确实收尾了才解除绑定；没关掉就继续认它，否则它会被当成"另一本工作簿"。
        if (settled) releaseWpsReviewTarget();
        return settled ? null : `执行前副本仍保留（${outcome}），可重试清理。`;
      },
      restore: async receipt => {
        if (nativeSessionContext(prepared)) {
          await discardNativePlan(prepared);
          setUndoRecord(null);
          updateMessages(items=>items.map(message=>message.verification?.executionId===receipt.executionId
            ? {...message,verification:{...message.verification,status:'undone'}}:message));
          return;
        }
        if (!(await resultUndoRef.current(receipt.executionId, "discard"))) throw new Error('本次结果未恢复，未声明已放弃。');
      },
      validateResult: async receipt => {
        const native=nativeSessionContext(prepared);
        if (native) {
          const result=await native.client.call('inspect');
          if (result.state!=='verified') throw new Error('原生会话结果未核实，未接受。');
          return;
        }
        const inspection = inspectWpsConfirmedResult(getWpsApplication(), receipt.executionId);
        if (inspection.kind !== 'completed') throw new Error(inspection.kind === 'not_started'
          ? '核对到目标区域仍是执行前状态，未接受本次结果。'
          : inspection.detail);
      },
      /*
       * 把"这次审阅处理过了"写进执行账本。没有它，刷新窗格后待审阅整段消失。
       * 写失败只记成 `decisionPending`（可只重试这一条），不回滚已经成立的宿主结论。
       */
      retain: receipt => retainExecutionReview('wps', receipt.executionId, currentWpsWorkbookIdentity(getWpsApplication()) ?? ''),
      settle: async (receipt, decision) => {
        await sendExecutionReview("wps", receipt.executionId, decision);
        await deleteReviewBefore('wps', `wps-path:${String(prepared.authorization.workbookFullName).trim().toLowerCase()}`, receipt.executionId).catch(() => undefined);
      },
      accepted: receipt => {
        verifiedPlanForSaveRef.current = { plan: prepared.originalPlan ?? prepared.plan,
          sourceSheetNames: prepared.authorization.sheets.map(sheet => sheet.name), executionId: receipt.executionId };
      }
    });
  }, [pendingPlan, pendingPlanMessageId, baseBusy, resultReviewState.pending, resultReviewState.phase]);

  /**
   * 某张执行结果卡此刻该显示的恢复点状态。
   *
   * 活跃恢复点就是 `undoRecord`（`latestWpsUndo` 的产物 = 当前会话里最新的那条），
   * 所以"新执行取代旧恢复点"天然成立：旧卡拿到的 `live.executionId` 对不上，
   * 只会显示"恢复点已不可用"，而不是一个点了就报错的假按钮。
   */
  const wpsRecoveryCardStateFor = (verification: NonNullable<ChatMessage["verification"]>) =>
    wpsRecoveryCardState({
      executionId: verification.executionId,
      undone: verification.status === "undone",
      live: undoRecord ? { executionId: undoRecord.executionId, state: undoRecord.state } : null
    });

  const prepareSavedWorkflow = async (tool: SavedTool) => {
    if (!(await targetGuard.check())) return;
    if (busy) return;
    try {
      const toolSheetIndexes = [
        ...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)
      ];
      if (toolSheetIndexes.length === 0) {
        throw new Error("请先选择这个工具可以使用的工作表");
      }
      const application = getWpsApplication();
      const metadata = listWpsWorksheets(application);
      const selectedNames = metadata.sheets
        .filter((sheet) => toolSheetIndexes.includes(sheet.index))
        .map((sheet) => sheet.name);
      const values = Object.fromEntries(
        tool.parameters.map((parameter) => [parameter.id, parameter.defaultValue])
      );
      const plan = instantiateTool(tool, values);
      const normalizedPlan = await validatePlan(
        plan,
        selectedNames,
        metadata.sheets.map((sheet) => sheet.name)
      );
      if (isWorksheetDeletion(normalizedPlan)) {
        setToolsOpen(false);
        const requestMessageId = append({ role: "assistant", text: "" });
        const outcome = await executeStructuralDeletion(normalizedPlan, toolSheetIndexes, requestMessageId);
        if (outcome === "failed") {
          updateMessages(current => current.map(message => message.id === requestMessageId && !message.text
            ? { ...message, text: "工作表删除未完成；可在下方结果卡查询状态或打开执行前副本。" }
            : message));
        }
        return;
      }
      const prepared = prepareWpsPlan(application, toolSheetIndexes, normalizedPlan);
      setPendingPlan(prepared);
      setPendingPlanMessageId(append({
        role: "assistant",
        text: "",
        // 固化工具没有自由文本需求，原需求就是"运行哪个工具"本身。
        taskResume: previewTaskResume(
          carried().taskId,
          `运行固化工具：${tool.name}`,
          authorizationRevision
        ),
        planPreview: { title: prepared.plan.title, status: "pending" }
      }));
      setToolsOpen(false);
    } catch (error) {
      append({
        role: "system",
        text:
          error instanceof Error
            ? `这个工具暂时不能在 WPS 中运行：${error.message}`
            : "这个工具暂时不能在 WPS 中运行。"
      });
      setToolsOpen(false);
    }
  };

  // —— 个人工具管理（保存 / 编辑模板 / 删除），对齐 Excel 的既有任务 ——

  /**
   * 打开「保存为工具」确认对话框。
   *
   * 保存资格绑定**实际已验证的计划版本与执行身份**（`verifiedPlanForSaveRef`）：
   * 只有完全通过（`readback_passed`）的写入才会被记进来；失败、部分完成、
   * 未验证的计划根本拿不到入口。打开时把当前计划设为候选并**重置确认项**
   * （`beginSaveCandidate` 会把固定内容/破坏性勾选复位为未勾选）。
   */
  const openSaveToolDialog = (executionId: string) => {
    const verified = verifiedPlanForSaveRef.current;
    if (!verified || verified.executionId !== executionId) {
      append({ role: "system", text: "这份计划当前没有可保存为工具的已验证版本。" });
      return;
    }
    saveToolContextRef.current = {
      executionId,
      sourceSheetNames: verified.sourceSheetNames
    };
    setToolName(verified.plan.title);
    setToolDescription(verified.plan.summary);
    beginSaveCandidate(verified.plan);
  };

  /** 取消保存：清空候选与上下文，不留任何批准状态。 */
  const cancelSaveTool = () => {
    saveToolContextRef.current = null;
    closeSaveCandidate();
  };

  /**
   * 候选在打开对话框后是否已失效。确认为**必检项**，不只是界面禁用：
   * 计划被替换（新执行）、或该执行已被撤销，都会让旧候选失去保存资格。
   */
  const saveToolInvalidationReason = (): string | null => {
    const candidate = saveToolCandidate;
    const context = saveToolContextRef.current;
    const verified = verifiedPlanForSaveRef.current;
    if (!candidate || !context) return "没有可保存的候选计划。";
    if (!verified || verified.executionId !== context.executionId || verified.plan !== candidate) {
      return "这份计划的可保存资格已失效（执行已被新的执行替换，或本次执行已撤销）。请重新执行并通过验证后再保存。";
    }
    return null;
  };

  /** 确认保存：确认时**重新检查**资格，再调用 createTool（其固化的审批门不放宽）。 */
  const confirmSaveToolForWps = () => {
    const candidate = saveToolCandidate;
    const context = saveToolContextRef.current;
    if (!candidate || !context) {
      cancelSaveTool();
      return;
    }
    const invalidReason = saveToolInvalidationReason();
    if (invalidReason) {
      append({ role: "system", text: invalidReason });
      return;
    }
    try {
      // createTool 内部会重新跑 analyzeToolEligibility 并校验审批是否齐全；
      // 这里绝不把确认项预先置真、也不放宽它的守卫。
      const tool = createTool(candidate, toolName, toolDescription, context.sourceSheetNames, {
        fixedContent: approveFixedContent,
        destructive: approveDestructive
      });
      setTools(saveTool(tool));
      cancelSaveTool();
      append({ role: "system", text: `已把「${tool.name}」保存为个人工具。` });
    } catch (reason) {
      append({
        role: "system",
        text: reason instanceof Error ? reason.message : "无法保存工具"
      });
    }
  };

  /** 打开固化工具的「编辑计划模板」JSON 抽屉。 */
  const openToolPlanEditor = (tool: SavedTool) => {
    setToolPlanEdit({
      toolId: tool.id,
      draft: JSON.stringify(tool.planTemplate, null, 2),
      error: null
    });
  };

  const scriptAuthorizedSheets = (): string[] => {
    if (folderScope) throw new Error("WPS 受控 JS 当前仅支持已勾选的工作簿工作表");
    const indexes = resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes;
    return listWpsWorksheets(getWpsApplication()).sheets
      .filter(sheet => indexes.includes(sheet.index)).map(sheet => sheet.name);
  };

  /**
   * 应用编辑后的工具模板：本地 JSON + 白名单校验，写回后按当前能力/授权重新校验才可运行。
   *
   * 编辑会重算**保存资格**（`updateToolPlanTemplate` 内部重新跑 `analyzeToolEligibility`），
   * 不会沿用旧版本不再适用的批准；若所需审批项发生变化，如实告知用户。
   */
  const applyEditedToolTemplate = () => {
    if (!toolPlanEdit) return;
    let parsed: unknown;
    try {
      parsed = JSON.parse(toolPlanEdit.draft);
    } catch {
      setToolPlanEdit({ ...toolPlanEdit, error: "JSON 格式有误，请检查括号和引号是否匹配" });
      return;
    }
    try {
      assertEditablePlan(parsed);
    } catch (reason) {
      setToolPlanEdit({
        ...toolPlanEdit,
        error: reason instanceof Error ? reason.message : "计划结构不合法"
      });
      return;
    }
    const previous = tools.find((tool) => tool.id === toolPlanEdit.toolId);
    const before = new Set<ToolRiskApproval>(previous?.approvals ?? []);
    try {
      const updated = updateToolPlanTemplate(toolPlanEdit.toolId, parsed as AnalysisPlan);
      const after = new Set<ToolRiskApproval>(
        analyzeToolEligibility(parsed as AnalysisPlan).requiredApprovals
      );
      const changed =
        before.size !== after.size || [...after].some((approval) => !before.has(approval));
      setTools(updated);
      setToolPlanEdit(null);
      append({
        role: "system",
        text: changed
          ? "已更新工具计划，并重新分析了保存资格：所需风险确认项有变化，运行前仍会按当前工作簿与授权重新校验、预览并让你确认。"
          : "已更新工具计划。运行前仍会按当前授权重新校验并预览。"
      });
    } catch (reason) {
      setToolPlanEdit({
        ...toolPlanEdit,
        error: reason instanceof Error ? reason.message : "写回工具失败"
      });
    }
  };

  /** 删除个人工具（对齐 Excel 的工具管理）。 */
  const deleteSavedTool = (tool: SavedTool) => {
    setTools(deleteTool(tool.id));
    append({ role: "system", text: `已删除工具「${tool.name}」。` });
  };

  const runSavedQuery = async (tool: SavedQueryTool) => {
    if (!(await targetGuard.check())) return;
    if (busy) return;
    const querySheetIndexes = [
      ...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)
    ];
    if (querySheetIndexes.length === 0) {
      append({ role: "system", text: "请先选择这个固化查询可以使用的工作表。" });
      return;
    }
    const controller = new AbortController();
    controllerRef.current?.abort();
    controllerRef.current = controller;
    const activity = beginActivity({
      id: "saved-query-preflight",
      label: "检查固化查询的数据范围",
      phase: "preflight",
      detail: "只使用本次明确授权的工作表。"
    });
    try {
      if (tool.sourceMode !== "workbook") {
        throw new Error("这个固化查询来自工作目录；WPS 当前只支持已打开的工作簿");
      }
      const application = getWpsApplication();
      const metadata = listWpsWorksheets(application);
      const authorizedSheets = metadata.sheets.filter((sheet) =>
        querySheetIndexes.includes(sheet.index)
      );
      const requiredNames = new Set(tool.sourceSheetNames);
      const missingNames = tool.sourceSheetNames.filter(
        (name) => !authorizedSheets.some((sheet) => sheet.name === name)
      );
      if (missingNames.length > 0) {
        throw new Error(
          `当前授权范围缺少：${missingNames.join("、")}。请在数据范围中明确选择后再运行`
        );
      }
      const targetIndexes = (requiredNames.size > 0
        ? authorizedSheets.filter((sheet) => requiredNames.has(sheet.name))
        : authorizedSheets
      ).map((sheet) => sheet.index);
      setProgress({ stage: "reading", message: "正在读取固化查询已授权的数据源…" });
      updateActivity(activity, {
        id: "saved-query-read",
        label: "读取授权数据",
        phase: "preflight",
        detail: "读取固化查询实际需要的工作表。"
      });
      const authorization = authorizeWpsSheets(application, targetIndexes);
      const results = await readAuthorizedWpsSheets(application, authorization, {
        signal: controller.signal,
        onProgress: ({ sheet, rowsRead, totalRows }) => {
          setProgress({
            stage: "reading",
            message: `正在读取「${sheet.name}」：${rowsRead} / ${totalRows} 行`
          });
          updateActivity(activity, {
            id: `saved-query-read:${sheet.name}`,
            label: `读取「${sheet.name}」`,
            phase: "preflight",
            target: { sheet: sheet.name },
            current: rowsRead,
            total: totalRows,
            unit: "rows"
          });
        }
      });
      setProgress({ stage: "calculating", message: "正在本地确定性执行固化查询…" });
      updateActivity(activity, {
        id: "saved-query-calculate",
        label: "执行固化查询",
        phase: "executing",
        toolName: "query_table",
        detail: "在本机对完整授权数据执行确定性计算。"
      });
      const result = executeQueryTableData(
        instantiateQueryTool(tool),
        results.map((item) => ({ name: item.sheet.name, values: item.values }))
      );
      endActivity(activity, "completed");
      append({
        role: "assistant",
        text: `固化查询「${tool.name}」已完成：扫描 ${result.scannedRows.toLocaleString()} 行，返回 ${result.rows.length} 行；模型调用 0 次。`,
        resultContext: {
          kind: "table",
          title: result.title,
          headers: result.headers.map(String),
          rows: result.rows,
          sourceSheets: result.sourceSheets,
          warnings: result.warnings
        }
      });
      setToolsOpen(false);
    } catch (error) {
      if (error instanceof DOMException && error.name === "AbortError") {
        endActivity(activity, "cancelled");
        append({ role: "system", text: "固化查询已停止，没有修改任何工作表。" });
      } else {
        endActivity(activity, "failed");
        append({
          role: "system",
          text: error instanceof Error ? error.message : "固化查询运行失败。"
        });
      }
    } finally {
      if (controllerRef.current === controller) controllerRef.current = null;
      setProgress(null);
    }
  };

  /**
   * 待答澄清的**授权范围复核**：三条**独立**判据。
   *
   * 返回 `true` 表示可以继续作答；`false` 表示范围/身份已经变化，卡片被作废、
   * 原需求退回输入框，要求用户重新授权、重新读取、重新预览。
   *
   * 1. **指纹判据**（可序列化，进对话历史）：工作簿名 + 每张授权表的
   *    `[index, name]`（含顺序）。它负责跨会话能证明的那部分。
   * 2. **表头判据**（真实第 1 行单元格值）：与指纹读**不同数据源**，
   *    否则它会退化成指纹的副本、让指纹看起来"没必要"。
   * 3. **宿主对象身份**（只在内存）：指纹**结构性看不见**的两类替换 ——
   *    不同目录的同名工作簿、同索引同名同表头的重建工作表 —— 只能靠对象引用
   *    （+ 完整路径 + 稳定 ID + 结构信号）分辨。
   *
   * **第 3 条采用 fail-closed**：身份未被捕获（面板重开、宿主读不到、未保存
   * 工作簿且引用已换）时一律作废，而不是"读不到就放行"。仅凭相同名称与表头
   * **不得**放行 —— 那正是本模块要堵的缺口。
   *
   * 三条判据读不同数据源、各自独立必要，不得互相替代，也不得只留其一。
   */
  const clarificationScopeVerdict = async (
    clarification: { sheetIdentityFingerprint?: string; headerFingerprint?: string }
  ): Promise<WpsClarificationVerdict> => {
    const scopeIndexes = clarificationScopeIndexesRef.current;
    const currentIdentity = currentWpsSheetIdentity();
    const currentHeader = await currentWpsHeaderFingerprint(scopeIndexes);
    const objectIdentity = clarificationObjectIdentityRef.current;
    let check: WpsIdentityCheck | null = null;
    if (objectIdentity) {
      try {
        check = verifyWpsObjectIdentity(getWpsApplication(), objectIdentity);
      } catch {
        check = "unknown";
      }
    }
    const verdict = wpsClarificationVerdict({
      identity: { recorded: clarification.sheetIdentityFingerprint, current: currentIdentity },
      header: { recorded: clarification.headerFingerprint, current: currentHeader },
      objectIdentity: check
    });
    if (verdict === "unknown" && check === "unknown" && objectIdentity &&
        clarification.sheetIdentityFingerprint && clarification.sheetIdentityFingerprint === currentIdentity &&
        clarification.headerFingerprint && clarification.headerFingerprint === currentHeader) {
      const recordedKey = wpsConfirmationTargetKey(objectIdentity);
      const currentKey = wpsConfirmationTargetKey(captureWpsObjectIdentity(getWpsApplication(), scopeIndexes));
      // Explicit PRE-ANALYSIS scope consent permits fresh reads/replanning within this task.
      // It does not prove native object identity and is never consumed by the write executor.
      if (recordedKey && recordedKey === currentKey && targetGuard.hasAnalysisConsent(recordedKey)) return "same";
    }
    return verdict;
  };

  /**
   * 作答前的范围复核。只有 `"same"` 才放行。
   *
   * `"changed"` 与 `"unknown"` **都不放行**，但说法与善后**必须不同**：
   * 前者有证据证明范围变了；后者只是证明不了（宿主换了包装对象、读表失败、
   * 面板刚重开）。把后者也说成"数据范围已经变化"是对用户的假话 ——
   * 他只改了一格又撤回，范围根本没变。所以 `"unknown"` 时保留他的原需求与
   * 刚填的回答，请他重新确认授权，再作为**新一轮**重新读取、规划与预览。
   */
  const reviewClarificationScope = async (
    clarification: {
      messageId: string;
      originalPrompt: string;
      sheetIdentityFingerprint?: string;
      headerFingerprint?: string;
    },
    preservedAnswer: string | null
  ): Promise<WpsClarificationVerdict> => {
    const verdict = await clarificationScopeVerdict(clarification);
    if (verdict === "same") return verdict;

    updateMessages((current) => current.map((item) =>
      item.id === clarification.messageId && item.clarification
        ? {
            ...item,
            clarification: {
              ...item.clarification,
              status: verdict === "changed" ? "invalidated" : "unconfirmed",
              answer: preservedAnswer ?? item.clarification.answer
            },
            taskResume: item.taskResume ? withTaskResumeState(item.taskResume, {
              blocker: "authorization", resumability: "reauthorize"
            }) : undefined
          }
        : item
    ));
    const hasResume = Boolean(messages.find(message => message.id === clarification.messageId)?.taskResume);
    append({ role: "system", text: hasResume
      ? verdict === "changed" ? "数据范围已经变化。原任务与回答已保留，请在输入区核实范围后继续。"
        : "暂时无法确认仍是原授权对象。原任务与回答已保留，请在输入区核实范围后继续。"
      : wpsClarificationScopeNotice(verdict) });
    if (verdict === "changed") {
      // 范围确实变了：原需求还回去，让用户按新范围重发。
      setPrompt(clarification.originalPrompt);
      setClarificationChoice(null);
    } else {
      // 证明不了：把原需求连同他刚写的回答一起放回输入框，
      // 他确认范围后直接发送即为一轮**全新**请求（重新读取、规划、预览），
      // 不复用旧卡的授权，也不会绕过写入前的确认。
      setPrompt(
        preservedAnswer
          ? `${clarification.originalPrompt}\n补充确认：${preservedAnswer}`
          : clarification.originalPrompt
      );
          }
    return verdict;
  };

  // Business forms only verify the pre-analysis authorization; they never grant new consent.
  const checkLocalMappingScope = async (pending: PendingClarification) => {
    if (!(await targetGuard.check())) throw new TargetConfirmationRequiredError();
    const indexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
    if (JSON.stringify(indexes) !== JSON.stringify(pending.selectedSheetIndexes ?? [])) {
      await targetGuard.requestConfirmation();
      throw new TargetConfirmationRequiredError();
    }
    const verdict = await clarificationScopeVerdict(pending);
    if (verdict === "changed") {
      await targetGuard.requestConfirmation();
      throw new TargetConfirmationRequiredError();
    }
    if (verdict === "same") return;
    const original = clarificationObjectIdentityRef.current;
    const current = captureWpsObjectIdentity(getWpsApplication(), indexes);
    const originalKey = original && wpsConfirmationTargetKey(original);
    const targetKey = wpsConfirmationTargetKey(current);
    const identity = currentWpsSheetIdentity();
    const header = await currentWpsHeaderFingerprint(indexes);
    // Read failures and positive changes cannot be fixed by prior scope consent.
    if (!originalKey || originalKey !== targetKey || !identity || !header ||
        identity !== pending.sheetIdentityFingerprint || header !== pending.headerFingerprint ||
        wpsConfirmationTargetKey(captureWpsObjectIdentity(getWpsApplication(), indexes)) !== targetKey) {
      await targetGuard.requestConfirmation();
      throw new TargetConfirmationRequiredError();
    }
    if (!targetKey || !targetGuard.hasAnalysisConsent(targetKey)) {
      await targetGuard.requestConfirmation();
      throw new TargetConfirmationRequiredError();
    }
  };

  const resolveLocalMapping = async (
    resolvedRule: NonNullable<WpsTurnClarification["localMapping"]>["rule"],
    reauthorized?: { pending: PendingClarification; revision: number }
  ) => {
    const pending = reauthorized?.pending ?? clarification;
    if (!pending?.localMapping || busy || pendingPlan) return;
    if (!(await targetGuard.check())) return;
    const localMapping = pending.localMapping;
    const currentIndexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
    const recordedIndexes = [...(pending.selectedSheetIndexes ?? [])];
    const sameAuthorization = JSON.stringify(currentIndexes) === JSON.stringify(recordedIndexes);
    if (!reauthorized) await checkLocalMappingScope(pending);
    const verdict = sameAuthorization
      ? reauthorized ? "same" : await clarificationScopeVerdict(pending)
      : "changed";
    if (verdict !== "same") {
      localMappingResumeRef.current = verdict === "unknown"
        ? { pending, rule: resolvedRule, identity: clarificationObjectIdentityRef.current }
        : null;
      updateMessages((current) => current.map((message) =>
        message.id === pending.messageId && message.clarification
          ? { ...message,
              clarification: { ...message.clarification, status: verdict === "changed" ? "invalidated" : "unconfirmed",
                answer: verdict === "unknown" ? "本地规则已提交，等待重新确认范围" : undefined },
              taskResume: message.taskResume ? withTaskResumeState(message.taskResume, {
                phase: "answer_submitted", blocker: "authorization", resumability: "reauthorize"
              }) : undefined }
          : message
      ));
      append({ role: "system", text: wpsClarificationScopeNotice(verdict) });
      setPrompt(pending.originalPrompt);
      setClarification(null);
      return;
    }
    localMappingResumeRef.current = null;
    const localTask = messages.find((item) => item.id === pending.messageId)?.taskResume;
    if (reauthorized) {
      setClarification(pending);
      updateMessages((current) => current.map((item) => item.id === pending.messageId && item.clarification
        ? { ...item, clarification: { ...item.clarification, status: "pending", answer: undefined } } : item));
    }
    const activity = beginActivity({
      id: "read-mapping-source",
      label: "重新读取授权源列",
      phase: "preflight",
      detail: "按用户补充的映射、分隔符和优先顺序在本机重新计算；源值不出站。"
    });
    const controller = new AbortController();
    controllerRef.current?.abort();
    controllerRef.current = controller;
    setProgress({ stage: "reading", message: "正在重新读取授权源列并计算预览…" });
    try {
      const previewTarget = captureWpsObjectIdentity(getWpsApplication(), recordedIndexes);
      const result = await resumeWpsLocalMapping({
        application: getWpsApplication(),
        selectedSheetIndexes: recordedIndexes,
        rule: resolvedRule,
        context: localMapping.context,
        additions: [],
        signal: controller.signal,
        beforeRead: async () => {
          if (!(await targetGuard.check())) throw new TargetConfirmationRequiredError();
          const header = await currentWpsHeaderFingerprint(recordedIndexes);
          const current = captureWpsObjectIdentity(getWpsApplication(), recordedIndexes);
          const key = wpsConfirmationTargetKey(previewTarget);
          if (!header || header !== pending.headerFingerprint ||
              (key ? key !== wpsConfirmationTargetKey(current)
                : verifyWpsObjectIdentity(getWpsApplication(), previewTarget) !== "same")) {
            await targetGuard.requestConfirmation();
            throw new TargetConfirmationRequiredError();
          }
        },
        onProgress: (update) => {
          setProgress(update);
          updateActivity(activity, readonlyActivityUpdate(update));
        }
      });
      if (result.kind === "clarification" && result.clarification.localMapping) {
        // 用户补充期间数据可能改变。新缺口仍停在本地问，不复用旧源快照。
        setClarification({
          ...pending,
          localMapping: result.clarification.localMapping,
          localMappingRevision: (pending.localMappingRevision ?? 0) + 1
        });
        updateMessages((current) => current.map((message) =>
          message.id === pending.messageId && message.clarification
            ? { ...message, clarification: {
                ...message.clarification,
                status: "pending", answer: undefined,
                question: result.clarification.localMapping!.reason === "blank"
                  ? `源区域重新读取后有 ${result.clarification.localMapping!.blankCount ?? 0} 个空白格，请确认这些位置如何处理。`
                  : `源区域重新读取后仍有 ${result.clarification.localMapping!.values.length} 个来源值未覆盖。请在卡片内补全规则。`
              } }
            : message
        ));
        endActivity(activity, "awaiting_input");
        return;
      }
      if (result.kind !== "plan" || !result.sourceSnapshots?.length) {
        throw new Error("本地映射没有生成可复核的写入计划。请重新发送需求。");
      }
      const prepared = prepareWpsPlan(getWpsApplication(), recordedIndexes, result.plan, result.sourceSnapshots);
      updateMessages((current) => current.map((message) =>
        message.id === pending.messageId && message.clarification
          ? { ...message, clarification: { ...message.clarification, status: "resolved", answer: "已补全本地映射并重新预览" } }
          : message
      ));
      setClarification(null);
      setPendingPlan(prepared);
      setPendingPlanMessageId(append({
        role: "assistant",
        text: "",
        // 同一件任务推进到"预览已生成"：沿用原需求与 taskId，不新开一件任务。
        taskResume: previewTaskResume(
          localTask?.taskId ?? carried().taskId,
          localTask?.originalPrompt ?? resumeCarryRef.current?.originalPrompt ?? pending.originalPrompt,
          reauthorized?.revision ?? authorizationRevision,
          result.turnId,
          localTask?.confirmations ?? carried().confirmations
        ),
        planPreview: { title: prepared.plan.title, status: "pending" }
      }));
      endActivity(activity, "awaiting_input");
    } catch (error) {
      if (error instanceof TargetConfirmationRequiredError) {
        // Keep the editable form and private answer; scope confirmation is not a failed task.
        endActivity(activity, "awaiting_input");
        throw error;
      }
      endActivity(activity, "failed");
      localMappingResumeRef.current = { pending, rule: resolvedRule, identity: clarificationObjectIdentityRef.current };
      setClarification(null);
      updateMessages((current) => current.map((item) => item.id === pending.messageId && item.clarification
        ? { ...item, clarification: { ...item.clarification, status: "unconfirmed",
            answer: "本地规则已提交，等待重新确认范围" },
          taskResume: item.taskResume ? withTaskResumeState(item.taskResume, {
            phase: "answer_submitted", blocker: "network", resumability: "reauthorize"
          }) : undefined } : item));
      // 宿主错误可能把正在处理的单元格原文串进 message；本地澄清路径
      // 不把这种异常原文写入会持久化的消息历史。卡片仍留着，用户可重试。
      append({ role: "system", text: "重新读取或生成预览失败，原表未写入。请核对授权范围后重试；若仍失败，请重新发送需求。" });
    } finally {
      if (controllerRef.current === controller) controllerRef.current = null;
      setProgress(null);
    }
  };

  const resolveClarification = async (optionIndex: number) => {
    if (!clarification || busy) return;
    if (!(await targetGuard.check())) return;
    const option = clarification.options[optionIndex];
    if (!option) return;
    let answeredRecord: TaskResumeRecord | null;
    try {
      answeredRecord = settleTaskAnswer(clarification.messageId, {
        label: option.label, value: option.resolution, questionId: clarification.questionId
      }, option.resolutionMode);
    } catch {
      append({ role: "system", text: "任务确认内容为空或过长，请缩短说明后继续；原表未写入。" });
      return;
    }
    if ((await reviewClarificationScope(clarification, option.label)) !== "same") {
      setClarification(null);
      return;
    }
    updateMessages((current) => current.map((message) =>
      message.id === clarification.messageId && message.clarification
        ? { ...message, clarification: { ...message.clarification, status: "resolved", answer: redactCredentials(option.label) } }
        : message
    ));
    append({ role: "user", text: option.label });
    const resolvedPrompt =
      option.resolutionMode === "replace"
        ? option.resolution
        : `${clarification.originalPrompt}\n补充确认：${option.resolution}`;
    // 先把"用户已确认什么"写进任务记录：即使这一轮立刻断线，重开后
    // 也不必让他重新回答同一个问题。
    const targetMessageId = clarification.messageId;
    resumeCarryRef.current = answeredRecord;
    try {
      await runTurn(option.resolutionMode === "replace" || !answeredRecord
        ? resolvedPrompt : resumePrompt(answeredRecord), {
        intentConfirmed: true, clarificationRound: clarification.round + 1, showUser: false,
        ...(option.resolutionMode === "replace" ? { taskContext: createAgentTaskContext(resolvedPrompt) } : {})
      });
    } finally { resumeCarryRef.current = null; }
    if (lastTurnFailedRef.current) markTaskInterrupted(targetMessageId);
  };

  const resolveClarificationWithText = async (submittedAnswer = prompt) => {
    if (!clarification || !submittedAnswer.trim() || busy) return;
    if (!(await targetGuard.check())) return;
    const answer = submittedAnswer.trim();
    let answeredRecord: TaskResumeRecord | null;
    try {
      answeredRecord = settleTaskAnswer(clarification.messageId, {
        label: "补充说明", value: answer, questionId: clarification.questionId
      });
    } catch {
      append({ role: "system", text: "任务确认内容为空或过长，请缩短说明后继续；原表未写入。" });
      return;
    }
    if ((await reviewClarificationScope(clarification, answer)) !== "same") {
      setClarification(null);
      return;
    }
    updateMessages((current) => current.map((message) =>
      message.id === clarification.messageId && message.clarification
        ? { ...message, clarification: { ...message.clarification, status: "resolved", answer: redactCredentials(answer) } }
        : message
    ));
    append({ role: "user", text: answer });
    const targetMessageId = clarification.messageId;
    resumeCarryRef.current = answeredRecord;
    try {
      await runTurn(answeredRecord ? resumePrompt(answeredRecord)
        : `${clarification.originalPrompt}\n补充确认：${answer}`, {
        intentConfirmed: true, clarificationRound: clarification.round + 1, showUser: false
      });
    } finally { resumeCarryRef.current = null; }
    if (lastTurnFailedRef.current) markTaskInterrupted(targetMessageId);
  };

  /**
   * 从**原任务卡**继续一件被中断的任务。
   *
   * 这不是"直接重做"，也不等于授权写入：它做的是**显式重新授权** ——
   * 重新读取当前真实宿主元数据（工作簿、工作表、表头），捕获新的对象身份，
   * 把授权版本推进一版，然后用"原需求 + 用户已确认的信息"作为一轮**全新**
   * 请求重新读取与规划。旧的读取快照、旧计划与旧确认资格就此废弃。
   *
   * 重新授权后**不会再**被同一个旧对象引用检查卡住：检查的基准已经是这次
   * 新建的那一版，而不是面板重开前那一版。
   */
  const resumeInterruptedTask = async (message: ChatMessage) => {
    const conversationId = chatHistory.activeConversationId;
    if (!(await targetGuard.check()) || resumeConversationRef.current !== conversationId) return;
    const record = message.taskResume
      ? sanitizeTaskResumeRecord(message.taskResume)
      : null;
    if (!record || busy || pendingPlan || resumingTaskMessageId !== null) return;
    const decision = taskResumeDecision(record);
    if (message.hasImageAttachments && decision.action !== "reconcile" &&
      !taskImagesRef.current.get(record.taskId)?.length && !pendingImages.length) {
      setImageError("原任务包含图片，图片内容不保存在聊天历史中。请重新添加图片后再继续。");
      composerInputRef.current?.focus();
      return;
    }
    const resumeImages = pendingImages.length ? pendingImages : taskImagesRef.current.get(record.taskId) ?? [];
    if (resumeImages.length && decision.action !== "reconcile" && !selectedModel?.supportsVision) {
      setImageError("当前模型不支持图片，请切换到支持视觉输入的模型后继续。");
      setModelMenuOpen(true);
      return;
    }

    /*
     * `continue_checkpoint` 需要服务端检查点续跑通路（CAP-02），本项目尚未接线。
     * 明确告知，**不**降级成一次重新规划来冒充"从进度续跑成功"。
     */
    if (decision.action === "continue_checkpoint") {
      append({
        role: "system",
        text:
          "这个任务本来可以从服务端保存的进度继续，但当前版本还没有接通检查点续跑通路，" +
          "所以无法从上次进度接着跑。原需求与你已确认的信息都还在 —— " +
          "请重新发送需求或重新生成预览；那是重新读取、重新规划，不是精确续跑。"
      });
      return;
    }

    /*
     * `reconcile` **绝不重新规划**。上一次写入的结果无法确认时，跑一遍普通轮次
     * 会读取数据、生成一份新计划，用户很可能顺手确认 —— 那等于在原表**可能已被
     * 改过**的情况下再写一遍。这里只做只读核对；拿不到证据就保持挂起。
     */
    if (decision.action === "reconcile") {
      reconcileSuspendedTask(message, record);
      return;
    }

    // A restored card is not strong host evidence. Confirm before fresh reads/planning.
    // 恢复卡**自己**已经判定"旧授权不再适用"，所以这里要求一次显式确认 ——
    // 不因为文档级身份证据仍成立就替用户跳过这一步。
    if (!(await targetGuard.checkForAnalysis(() => resumeTaskRef.current(message),
      { requireExplicitConsent: true }))) return;
    if (resumeConversationRef.current !== conversationId) return;

    const indexes = [...(resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes)];
    if (indexes.length === 0) {
      append({
        role: "system",
        text: "尚未选择工作表，不会读取或修改任何数据。请先在数据范围里确认要使用的工作表，再继续这个任务。"
      });
      return;
    }
    setResumingTaskMessageId(message.id);
    /*
     * 从历史继续：**沿用原 taskId 与已确认信息**。
     * `taskIdRef` 的初值是面板挂载时随机生成的，重开之后就是另一个身份 ——
     * 不带过去，"同一件事"当场断掉，用户还要重答一遍。
     */
    resumeCarryRef.current = {
      taskId: record.taskId,
      confirmations: record.confirmations,
      originalPrompt: record.originalPrompt
    };
    try {
      const currentIdentity = currentWpsSheetIdentity();
      /*
       * 范围变了就**明说**，不悄悄转移授权。只在双方都读到了身份、且确实不同时
       * 才说 —— 任一侧读不到就没有证据，不能替用户下"你换了工作簿"这个结论。
       */
      const recordedIdentity = message.clarification?.sheetIdentityFingerprint;
      if (
        recordedIdentity &&
        currentIdentity &&
        recordedIdentity !== currentIdentity
      ) {
        append({
          role: "system",
          text: `这个任务将应用于新的数据范围：${currentScopeLabel}。原范围不再作为授权依据。`
        });
      }
      const localResume = localMappingResumeRef.current;
      // 只复用这道题已提交的规则；不同文件/表/表头/授权集合不得挪用本地答案。
      const canResumeLocal = localResume?.pending.messageId === message.id &&
        JSON.stringify(indexes) === JSON.stringify(localResume.pending.selectedSheetIndexes) &&
        currentIdentity === localResume.pending.sheetIdentityFingerprint &&
        await currentWpsHeaderFingerprint(indexes) === localResume.pending.headerFingerprint &&
        localResume.identity !== null &&
        verifyWpsObjectIdentity(getWpsApplication(), localResume.identity) !== "different";
      if (resumeConversationRef.current !== conversationId) return;
      // 建立这一版授权：新的对象身份 + 推进一版授权版本。
      clarificationScopeIndexesRef.current = [...indexes];
      try {
        clarificationObjectIdentityRef.current = captureWpsObjectIdentity(
          getWpsApplication(),
          indexes
        );
      } catch {
        clarificationObjectIdentityRef.current = null;
      }
      const nextRevision = authorizationRevision + 1;
      authorizationRevisionBaseRef.current = authorizationKeyOf(indexes);
      setAuthorizationRevision(nextRevision);
      if (record.phase === "awaiting_clarification" && !message.clarification?.answer?.trim() &&
          message.clarification && !localResume) {
        const question = message.clarification;
        updateMessages(current => current.map(item => item.id === message.id ? {
          ...item, taskResume: withTaskResumeState(record, { blocker: "user_input", authorizationRevision: nextRevision }),
          clarification: { ...question, status: "pending", sheetIdentityFingerprint: currentIdentity ?? undefined }
        } : item));
        // History keeps displayed option labels, not unselected model resolutions. Only a later user choice submits its label.
        setClarification({ messageId: message.id, originalPrompt: record.originalPrompt, round: 0, options: question.options.map((option, index) => ({ ...option, id: String(index), resolution: option.label })), questionId: question.questionId, sheetIdentityFingerprint: currentIdentity ?? undefined, selectedSheetIndexes: indexes });
        setClarificationChoice(null); setClarificationFieldDrafts({}); setPrompt("");
        return;
      }
      updateMessages((current) => current.map((item) =>
        item.id === message.id
          ? {
              ...item,
              taskResume: withTaskResumeState(record, {
                phase: "answer_submitted",
                blocker: "none",
                resumability: "replan",
                authorizationRevision: nextRevision
              }),
              /*
               * 重新确认范围是**授权动作**，不是对那道题的回答。
               *
               * 早期实现往 `answer` 里写一句"已重新确认数据范围并继续"：
               * 一是把用户真正的回答覆盖掉，二是让"写入资格"看起来已经具备，
               * 而重新授权其实只证明"你现在授权这几张表"。
               *
               * 现在分两态：有真实答案 → 保留答案并记为已作答（`resolved`）；
               * 没有答案 → 记为"已重新授权并作为新一轮继续"（`continued`），
               * **绝不**编一条答案出来。
               */
              clarification: item.clarification
                ? item.clarification.answer?.trim()
                  ? clarificationAfterReauthorization(item.clarification)
                  : { ...item.clarification, status: "continued" as const }
                : item.clarification
            }
          : item
      ));
      setClarification(null);
      setClarificationChoice(null);
      // 系统说明，不是答案：只进消息流，不写进任何卡片的 `answer`。
      append({ role: "system", text: REAUTHORIZATION_NOTICE });
      if (canResumeLocal && localResume) {
        await resolveLocalMapping(localResume.rule, { pending: localResume.pending, revision: nextRevision });
      } else {
        localMappingResumeRef.current = null;
        await runTurn(resumePrompt(record), {
          intentConfirmed: true,
          clarificationRound: Math.min(record.confirmations.length, 1),
          showUser: false,
          images: resumeImages
        });
      }
      if (lastTurnFailedRef.current) markTaskInterrupted(message.id);
    } finally {
      // 携带只在"继续历史任务"这一轮生效，结束即清空，不影响后续新任务。
      resumeCarryRef.current = null;
      setResumingTaskMessageId(null);
    }
  };

  /**
   * 核对一次"写入结果未知"的任务。**只读：不重新规划、不写原表。**
   *
   * 能核对的前提是拿得到**可靠证据** —— 记录里带着 `operationId`，且同一个加载项
   * 会话内宿主仍保存着那条恢复记录。这时读目标区域、和记录里的写前/写后指纹比，
   * 结论如实分四种：已完成 / 确实没开始 / 现场冲突 / 读不到。
   *
   * CAP-03 的跨关闭持久执行账本尚未实现，所以"重开面板且插件存储已清"这一档
   * 必然落到"读不到"。**宁可明说核对不了，也不假装核对过**，更不给一个点了就
   * 重新写入的按钮。
   */
  resumeTaskRef.current = (message) => { void resumeInterruptedTask(message); };

  const reconcileSuspendedTask = (message: ChatMessage, record: TaskResumeRecord) => {
    const executionId = record.operationId;
    if (!executionId) {
      append({
        role: "system",
        text:
          "无法自动核对这次写入：本次执行没有留下可跨会话读取的身份记录" +
          "（持久执行账本尚未实现）。请先在原表里人工确认目标区域：\n" +
          "· 已按预期改好 → 按完成处理，不必重跑；\n" +
          "· 完全没变 → 可以重新发送需求，重新生成预览后确认写入；\n" +
          "· 只改了一部分 → 请先修好原表，再重新提出需求。"
      });
      return;
    }
    let inspection: ReturnType<typeof inspectWpsUndoRecord>;
    try {
      inspection = inspectWpsUndoRecord(getWpsApplication(), executionId);
    } catch {
      inspection = { kind: "unknown", detail: "读取原表现场失败。" };
    }
    if (inspection.kind === "completed") {
      advanceTaskResume(message.id, taskResumePatchForEvidence({ kind: "completed", executionId }));
      append({
        role: "system",
        text: "核对结果：原表目标区域与这次执行的**写后**状态一致 —— 写入其实已经完成，不会再写一遍。"
      });
      return;
    }
    if (inspection.kind === "not_started") {
      advanceTaskResume(message.id, taskResumePatchForEvidence({ kind: "not_started", executionId }));
      append({
        role: "system",
        text: "核对结果：原表目标区域仍是写入**之前**的状态 —— 这次写入确实没有开始。可以重新生成预览后再确认写入。"
      });
      return;
    }
    if (inspection.kind === "conflict") {
      advanceTaskResume(message.id, taskResumePatchForEvidence({ kind: "needs_review", executionId }));
      append({
        role: "system",
        text: `核对结果：${inspection.detail} 任务保持挂起；请先核对原表，不要直接重跑。`
      });
      return;
    }
    append({
      role: "system",
      text: `无法自动核对这次写入：${inspection.detail} 任务保持挂起；请人工核对原表后再决定。`
    });
  };

  /**
   * 用户显式取消任务。取消是**终态**：恢复记录被改成 `unavailable`，
   * 之后无论怎样重开面板都不会再把它摆成"可以继续"。
   */
  const cancelInterruptedTask = (message: ChatMessage) => {
    const record = message.taskResume
      ? sanitizeTaskResumeRecord(message.taskResume)
      : null;
    if (!record || busy) return;
    updateMessages((current) => current.map((item) =>
      item.id === message.id
        ? {
            ...item,
            taskResume: withTaskResumeState(record, {
              phase: "answer_submitted",
              blocker: "none",
              resumability: "unavailable"
            }),
            clarification: item.clarification
              ? { ...item.clarification, status: "cancelled" as const }
              : item.clarification
          }
        : item
    ));
    if (clarification?.messageId === message.id) {
      setClarification(null);
      setClarificationChoice(null);
    }
  };

  /**
   * 把**某条消息**上的恢复记录推进到新状态（消息没有记录时什么都不做）。
   *
   * 按 `messageId` 定位而不是按"最新一条"：同一屏里可能有好几件任务的卡，
   * 按位置推断就会把状态写到别人的卡上。
   */
  const advanceTaskResume = (
    messageIdValue: string | null,
    patch: Parameters<typeof withTaskResumeState>[1]
  ) => {
    if (!messageIdValue) return;
    updateMessages((current) => current.map((item) => {
      if (item.id !== messageIdValue || !item.taskResume) return item;
      const record = sanitizeTaskResumeRecord(item.taskResume);
      if (!record) return item;
      return { ...item, taskResume: withTaskResumeState(record, patch) };
    }));
  };

  /**
   * **同步**把某条消息上的恢复记录写进存储，并返回是否成功。
   *
   * 为什么不复用 `useEffect` 那条落盘路径：它在 commit 之后才跑，是**异步**的。
   * 而"第一次宿主写入之前，恢复标记必须已经在存储里"要的是**顺序保证** ——
   * 依赖 effect 的调度顺序等于没有保证：真在写入途中被关掉，存储里可能还是
   * 写前的 `not_written`，界面于是会对用户说"原表未写入"。
   *
   * 为什么用 `flushSync` 而不是读渲染闭包里的 `chatHistory`：同一个点击里
   * 前面刚 `append` 过活动消息，闭包里的值**还没包含它** —— 拿它整份覆盖会把
   * 那条消息抹掉（本轮就踩到过：执行过程时间线整段消失）。`flushSync` 里的
   * `current` 由 React 保证是最新值。
   *
   * 返回 `false` 表示宿主拒绝写入；此时内存也会回滚，保持"界面 == 存储"。
   * 调用方**必须**据此中止这次写入 —— 没有落盘的"恢复标记"在关闭之后并不存在。
   */
  const persistTaskResumeNow = (
    messageIdValue: string | null,
    patch: Parameters<typeof withTaskResumeState>[1]
  ): boolean => {
    if (!messageIdValue) return true;
    let before: WpsChatHistory | null = null;
    let next: WpsChatHistory | null = null;
    flushSync(() => {
      setChatHistory((current) => {
        before = current;
        const now = new Date().toISOString();
        next = {
          ...current,
          conversations: current.conversations.map((conversation) => {
            if (conversation.id !== current.activeConversationId) return conversation;
            return {
              ...conversation,
              messages: conversation.messages.map((item) => {
                if (item.id !== messageIdValue || !item.taskResume) return item;
                const record = sanitizeTaskResumeRecord(item.taskResume);
                if (!record) return item;
                return { ...item, taskResume: withTaskResumeState(record, patch) };
              }),
              updatedAt: now
            };
          })
        };
        return next;
      });
    });
    if (!next) return true;
    try {
      localStorage.setItem(WPS_CHAT_STORAGE_KEY, serializeHistoryForStorage(next));
      return true;
    } catch {
      // 存不下就把内存回滚：否则界面说"已登记"、存储里却什么都没有。
      const rollback = before;
      if (rollback) setChatHistory(rollback);
      return false;
    }
  };

  /**
   * 把用户刚提交的回答写进恢复记录。
   *
   * 这一步把"已提交答案"变成**可跨重载**的事实：即使紧接着断线，重开后卡片
   * 也带着这条回答，不必让用户重新回答同一个问题。
   */
  const settleTaskAnswer = (
    messageIdValue: string,
    confirmation: TaskResumeConfirmation,
    mode: "append" | "replace" = "append"
  ) => {
    const previous = messages.find((item) => item.id === messageIdValue)?.taskResume;
    const record = previous ? sanitizeTaskResumeRecord(previous) : null;
    const context = record ? confirmAgentTaskDecision(
      createAgentTaskContext(record.originalPrompt, record.confirmations), confirmation, mode
    ) : null;
    // Replacement must reset the recovery record, not just one outgoing
    // request. Otherwise the next question revives the old task and rules.
    const sanitized = record && context ? sanitizeTaskResumeRecord({
      ...record, originalPrompt: context.originalPrompt, confirmations: context.confirmations
    }) : null;
    const answered = sanitized ? withTaskResumeState(sanitized, { phase: "answer_submitted" }) : null;
    updateMessages((current) => current.map((item) => {
      if (item.id !== messageIdValue || !item.taskResume) return item;
      if (!answered) return item;
      return {
        ...item,
        taskResume: answered
      };
    }));
    return answered;
  };

  /** 续答那一轮失败时，把卡还原成"可恢复的中断卡"，并如实标明是连接中断。 */
  const markTaskInterrupted = (messageIdValue: string) => {
    updateMessages((current) => current.map((item) => {
      if (item.id !== messageIdValue) return item;
      const record = item.taskResume
        ? sanitizeTaskResumeRecord(item.taskResume)
        : null;
      return {
        ...item,
        taskResume: record
          ? withTaskResumeState(record, {
              blocker: "network",
              resumability: "replan"
            })
          : item.taskResume,
        clarification: item.clarification
          ? { ...item.clarification, status: "unconfirmed" as const }
          : item.clarification
      };
    }));
  };

  const cancelClarification = () => {
    if (!clarification || busy) return;
    updateMessages((current) => current.map((message) =>
      message.id === clarification.messageId && message.clarification
        ? { ...message, clarification: { ...message.clarification, status: "cancelled" } }
        : message
    ));
    setClarification(null);
    setClarificationChoice(null);
  };

  const closeModelSettings = () => {
    setModelSettingsOpen(false);
    modelManagement.setApiKeyDraft("");
    modelManagement.setShowApiKey(false);
    modelManagement.setConnectionDraft(null);
    modelManagement.setPendingDeleteConnectionId(null);
    modelManagement.setSettingsFeedback("");
  };

  const openModelSettings = async (createConnection: boolean) => {
    setModelMenuOpen(false);
    setModelSettingsOpen(true);
    if (createConnection) {
      // 先展示可填写的表单，再异步发现 Excel/WPS 共用的已有连接。
      modelManagement.openConnectionCreator();
      void modelManagement.checkExistingConnections();
    } else {
      await modelManagement.openSettings();
    }
  };

  // 「编辑计划」后重新预览时给出可见标识：屏幕上这份已不再是模型最初给的那版。
  const pendingPlanMessage = pendingPlanMessageId
    ? messages.find((message) => message.id === pendingPlanMessageId)
    : undefined;
  const planRevised = pendingPlanMessage?.planPreview?.revised === true;

  /**
   * 目标行与"试算了什么"的真实状态。
   *
   * `writeFormulas` 是计划里真实记录的动作类型 —— 侧栏据此区分"公式已试算"
   * 与"固定值"，而不是靠文案猜测。跨多动作时只要有一个不是公式就按固定值说，
   * 不为好看而夸大。
   */
  const planTargetLine = pendingPlan
    ? pendingPlan.actions.length === 1
      ? `${pendingPlan.actions[0].sheetName}!${pendingPlan.actions[0].range}`
      : pendingPlan.actions.map((action) => `${action.sheetName}!${action.range}`).join("、")
    : "";
  /**
   * 首屏「位置 / 修改前 / 修改后」预览。
   *
   * 纯计算、零宿主读取：只用已经在内存里的计划动作与来源快照。
   * 拿不到原值的格子如实标"原值未取得"，不编造。
   */
  const planChangePreview = pendingPlan
    ? buildPlanChangePreview(pendingPlan)
    : { actions: [], totalCells: 0 };

  /** 「修改前 → 修改后」预览体。审阅中会被折叠，所以单独抽出来复用。 */
  const planChangePreviewBodyFor = (preview: ReturnType<typeof buildPlanChangePreview>) => (
    <>
      <strong className="wps-plan-change-title">修改前 → 修改后</strong>
      {preview.actions.map((action) => (
        <div className="wps-plan-change-block" key={action.key}>
          <span className="wps-plan-change-head">
            {action.label} · {action.sheetName}!{action.range}
            <small>共 {action.totalCells} 格</small>
          </span>
          {action.formatDescription != null ? (
            <p className="wps-plan-change-format">{action.formatDescription}</p>
          ) : (
            <table className="wps-plan-change-table">
              <thead>
                <tr>
                  <th scope="col">位置</th>
                  <th scope="col">修改前</th>
                  <th scope="col">修改后</th>
                </tr>
              </thead>
              <tbody>
                {action.rows.map((row) => (
                  <tr key={row.key} className={row.changed ? "changed" : undefined}>
                    <th scope="row">{row.address}</th>
                    <td>
                      {row.before.kind === "value"
                        ? row.before.text
                        : <span className="wps-plan-change-unknown">原值未取得</span>}
                    </td>
                    <td>{row.after.kind === "value" ? row.after.text : "—"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
          {action.truncated && (
            <small className="wps-plan-change-more">
              此处仅展示代表性样例（前几行、前几列）；完整内容可展开下方「查看预计结果」。
            </small>
          )}
        </div>
      ))}
    </>
  );

  const planCard = pendingPlan && (() => {
    const readablePendingPlan = formatReadablePlanTitle(pendingPlan.plan);
    return (
    <section className="wps-plan-card" aria-label="WPS 写入计划预览">
      {/* 执行已由结果审阅通道自动完成：这张卡是**本次执行的记录**，不是确认入口。 */}
      <span className="clarification-eyebrow">本次执行计划</span>
      <strong>{readablePendingPlan.title}</strong>
      {readablePendingPlan.summary && <p>{readablePendingPlan.summary}</p>}
      {planRevised && (
        <p className="wps-plan-revised">已按你的修改更新；写入前请重新核对下面的目标与内容。</p>
      )}
      {/*
        开发环境提示**只在诊断入口**展示：它是排查用的，不是"要不要按确认"需要的。
        见下面的「诊断详情」。
      */}
      {/*
        目标与规模是决策必需信息，留在主卡（默认可见）。
        长说明不再与按钮同排 —— 那正是真机上按钮被压到逐字折行的原因。
      */}
      <div className="wps-plan-target" title={planTargetLine}>
        <span>{planTargetLine}</span>
        <small>{pendingPlan.totalCells} 格 · {pendingPlan.actions.length} 个操作</small>
      </div>
      <div className="wps-plan-meta">
        <span>{SESSION_RECOVERY_LABEL}</span>
      </div>
      <div className="wps-plan-change-preview" aria-label="本次修改的修改前与修改后">
        {planChangePreviewBodyFor(planChangePreview)}
      </div>
      {/*
        结果状态由固定操作条（`ResultReviewBar`）承担：它常驻在滚动区之外，
        所以"确认变更"这个入口不会随对话滚走。这里不再重复一遍状态，
        也不再放任何确认按钮 —— 两个入口会让人以为要确认两次。
      */}
      {pendingPlan.plan.assumptions.length > 0 && (
        <div className="wps-plan-notes">
          <strong>{PLAN_NOTE_SECTIONS.assumptions}</strong>
          <ul className="wps-plan-assumptions">
            {pendingPlan.plan.assumptions.map((item) => <li key={item}>{item}</li>)}
          </ul>
        </div>
      )}
      {/*
        正文默认收起，但**默认收起不等于删除信息**：授权范围、覆盖风险、
        未知类别策略与实际写入类型都仍可从这两处展开查到。
        公式用等宽字 + 横向滚动，绝不在窄列里任意折断（`overflow-wrap:anywhere`
        曾让一条长公式占掉多屏高度）。
      */}
      <details className="wps-plan-disclosure">
        <summary>查看预计结果（尚未写入）</summary>
        <p className="wps-plan-disclosure-note">
          以下是本地确定性计算给出的<strong>预计</strong>值，尚未写入任何工作表。
        </p>
        <div className="wps-plan-preview">
          {pendingPlan.actions.map((action) => (
            <div key={`expected:${action.actionIndex}:${action.sheetName}:${action.range}`}>
              <strong>{actionTypeLabel(action.type)} · {action.sheetName}!{action.range}</strong>
              {isFormatActionType(action.type) ? (
                <div className="wps-plan-values" aria-label={`${action.sheetName}!${action.range} 待应用格式`}>
                  <p>{describeWpsFormatAction(action.formatAction ?? (action as unknown as Parameters<typeof describeWpsFormatAction>[0]))}</p>
                </div>
              ) : (
                <div className="wps-plan-values">
                  <table><tbody>
                    {action.values.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        <th scope="row">{rowIndex + 1}</th>
                        {row.map((value, columnIndex) => (
                          <td key={columnIndex}>{value === null ? "空单元格" : value === "" ? "空字符串" : String(value)}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody></table>
                </div>
              )}
            </div>
          ))}
        </div>
      </details>
      <details className="wps-plan-disclosure">
        <summary>查看公式与完整计划</summary>
        <div className="wps-plan-actions-list">
          {pendingPlan.actions.map((action) => (
            <div key={`${action.actionIndex}:${action.sheetName}:${action.range}`}>
              <strong>{actionTypeLabel(action.type)}</strong>
              <span>{action.sheetName}!{action.range}</span>
              <small>{action.rowCount} 行 × {action.columnCount} 列</small>
              {isFormatActionType(action.type) ? (
                <div className="wps-plan-values" aria-label={`${action.sheetName}!${action.range} 待应用格式`}>
                  <p>{describeWpsFormatAction(action.formatAction ?? (action as unknown as Parameters<typeof describeWpsFormatAction>[0]))}</p>
                </div>
              ) : (
                <div className="wps-plan-values" aria-label={`${action.sheetName}!${action.range} 待写内容预览`}>
                  <table><tbody>
                    {action.preview.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        <th scope="row">{rowIndex + 1}</th>
                        {row.map((value, columnIndex) => (
                          <td key={columnIndex}>{value === null ? "空单元格" : value === "" ? "空字符串" : String(value)}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody></table>
                  {(action.rowCount > 5 || action.columnCount > 5) && <small>此处仅显示前 5 行、前 5 列；编辑计划可查看完整矩阵。</small>}
                </div>
              )}
            </div>
          ))}
        </div>
      </details>
      {pendingPlan.plan.warnings.length > 0 && (
        <div className="wps-plan-notes warning">
          <strong>{PLAN_NOTE_SECTIONS.warnings}</strong>
          <ul className="wps-plan-warnings">
            {pendingPlan.plan.warnings.map((warning) => <li key={warning}>{warning}</li>)}
          </ul>
        </div>
      )}
    </section>
    );
  })();

  /**
   * 已执行计划的摘要卡。
   *
   * 与执行前的计划卡**同一套事实**（目标、规模、采用了哪些口径、格式动作具体改什么、
   * 行高列宽影响整行），只是没有任何按钮：执行已经发生，确认入口属于结果操作条。
   * 没有它，用户事后只能看到"已执行"，看不到"按什么口径改的"。
   */
  const renderExecutedPlanCard = (compactInReceipt = false) =>
    executedPlan && (() => {
      const planned = executedPlan.plan;
      const readableExecutedPlan = formatReadablePlanTitle(planned.plan);
      const preview = buildPlanChangePreview(planned);
      const targets = planned.actions.length === 1
        ? `${planned.actions[0].sheetName}!${planned.actions[0].range}`
        : planned.actions.map(action => `${action.sheetName}!${action.range}`).join("、");
      return (
        <section
          className={`wps-plan-card${compactInReceipt ? " is-executed-compact" : ""}`}
          aria-label="本次执行的计划摘要"
        >
          {!compactInReceipt && (
            <>
              <span className="clarification-eyebrow">本次执行计划</span>
              <strong>{readableExecutedPlan.title}</strong>
              {readableExecutedPlan.summary && <p>{readableExecutedPlan.summary}</p>}
              <div className="wps-plan-target" title={targets}>
                <span>{targets}</span>
                <small>{planned.totalCells} 格 · {planned.actions.length} 个操作</small>
              </div>
            </>
          )}
          {executedPlan.revised && <p className="wps-plan-revised">已按你的修改更新。</p>}
          {planned.plan.assumptions.length > 0 && (
            <div className="wps-plan-notes">
              <strong>{PLAN_NOTE_SECTIONS.assumptions}</strong>
              <ul className="wps-plan-assumptions">
                {planned.plan.assumptions.map(item => <li key={item}>{item}</li>)}
              </ul>
            </div>
          )}
          {planned.plan.warnings.length > 0 && (
            <div className="wps-plan-notes warning">
              <strong>{PLAN_NOTE_SECTIONS.warnings}</strong>
              <ul className="wps-plan-warnings">
                {planned.plan.warnings.map(warning => <li key={warning}>{warning}</li>)}
              </ul>
            </div>
          )}
          {compactInReceipt ? (
            <details className="wps-plan-disclosure">
              <summary>
                查看本次执行计划
                <span>{planned.actions.length} 步</span>
              </summary>
              <div className="wps-plan-meta"><span>{SESSION_RECOVERY_LABEL}</span></div>
              <div className="wps-plan-change-preview" aria-label="本次修改的修改前与修改后">
                {planChangePreviewBodyFor(preview)}
              </div>
              <details className="wps-plan-raw-json">
                <summary>查看动作结构</summary>
                <pre className="wps-plan-json" aria-label="本次执行计划 JSON">
                  {JSON.stringify(planned.plan, null, 2)}
                </pre>
              </details>
            </details>
          ) : (
            <>
              <div className="wps-plan-meta"><span>{SESSION_RECOVERY_LABEL}</span></div>
              <div className="wps-plan-change-preview" aria-label="本次修改的修改前与修改后">
                {planChangePreviewBodyFor(preview)}
              </div>
              <details className="wps-plan-disclosure">
                <summary>查看动作结构</summary>
                <pre className="wps-plan-json" aria-label="本次执行计划 JSON">
                  {JSON.stringify(planned.plan, null, 2)}
                </pre>
              </details>
            </>
          )}
        </section>
      );
    })();
  const executedPlanCard = renderExecutedPlanCard(false);

  const progressCard = (progress || writeProgress) && (
    <section className="agent-progress" aria-label="任务执行过程">
      <div className="agent-progress-heading">
        <strong>{writeProgress ? "写入过程" : "任务过程"}</strong>
        <span>{writeProgress ? SESSION_RECOVERY_LABEL : "处理中"}</span>
      </div>
      <div className="agent-progress-current">
        <span className="progress-dot" aria-hidden="true" />
        <strong>{writeProgress ? "执行与校验" : "处理中"}</strong>
        <span>{writeProgress ?? progress?.message}</span>
        {/*
          「暂停」只在**真的能停**时出现（共享判据）。以前只要 `progress` 非空就画，
          于是出现过"按钮在那儿、点下去没反应"。不能停时如实说明原因，不留死按钮。
        */}
        {cardPauseButton.canPause
          ? (
            <>
              <button type="button" className="activity-stop-button" onClick={() => pauseCurrentTurn("card")}>暂停</button>
              <button type="button" className="activity-cancel-button" onClick={() => cancelCurrentTurn("card")}>取消</button>
            </>
          )
          : cardPauseButton.kind === "unavailable" && !writeProgress
            ? <span className="agent-progress-note" role="status">{cardPauseButton.reason}</span>
            : null}
      </div>
    </section>
  );

  /**
   * 审阅栏节点只构造一次：有决定要做时它是固定区域的主视图；只是**状态**
   * （未执行 / 正在执行 / 需要核对）时单独排在容器上方，不参与主视图竞争。
   */
  const reviewMarkIdentity = scopeSource === "workbook" ? workbookIdentityKey : null;
  const readReviewMarkIdentity = () => currentWpsWorkbookIdentity(getWpsApplication());
  const reviewMarks = useReviewMarkRecovery<StoredWpsReviewMark>({
    host: 'wps', identity: reviewMarkIdentity, readIdentity: readReviewMarkIdentity,
    live: resultReviewState, store: wpsReviewMarkRecords, load: getWpsExecutionStatus,
    canClear: record => record.ready === true && record.ranges.every(range => Boolean(range.sheetId)),
    clear: (record, isCurrent) => clearStoredWpsResultMarks(getWpsApplication(), record, isCurrent),
    openLive: id => {
      const owner = reviewMarkerOwner.current;
      const current = resultReview.getSnapshot();
      if (owner?.identity !== reviewMarkIdentity || owner?.executionId !== id ||
          current.executionId !== id || current.phase !== 'reviewing') return false;
      setDockPinned('review');
      return true;
    },
    openPending: async (execution, isCurrent) => {
      if (running || !isCurrent()) return;
      const current = resultReview.getSnapshot();
      if (current.phase === 'reviewing' && current.executionId !== execution.operationId) return;
      const fresh = await getWpsExecutionStatus(execution.operationId).catch(() => null);
      if (!fresh || !isCurrent() || fresh.operationId !== execution.operationId ||
          fresh.workbookIdentity !== execution.workbookIdentity || fresh.status !== 'completed' ||
          !reviewNeedsAttention(fresh.review?.state ?? null)) return;
      const opened = await restoreWpsResultReview(fresh, isCurrent);
      if (isCurrent() && opened === 'restorable') setDockPinned('review');
    }
  });
  const liveMarkFailure = useLiveReviewMarkFailure('wps', reviewMarkIdentity, reviewMarkerOwner.current,
    resultReviewState, readReviewMarkIdentity, () => resultReview.retryMarkerCleanup(resultReviewState.key ?? ''));
  const visibleReviewState = reviewMarkOnAnotherBook
    ? { ...resultReviewState, phase: 'idle' as const, markerPending: false, notice: null, conflict: null }
    : resultReviewState.markerPending && ownReview
      ? { ...resultReviewState, markerPending: false, notice: resultReviewState.decisionPending ? resultReviewState.notice : null }
      : resultReviewState;
  const reviewComposerMode = !visibleReviewState.conflict && resultReviewComposerActive(visibleReviewState, answeringClarification, composerComposing) && !taskResumeComposerMode;
  /*
   * 待审阅期间不画 EB 菜单 —— 判据唯一出处 `composerAppMenuVisible`，与 Excel 同源。
   * 卡片以「双视图对比 / 放弃全部变更 / 确认全部变更」收尾，菜单图标留在这里
   * 只会多一条只有图标的空行。
   */
  const showComposerAppMenu = composerAppMenuVisible(visibleReviewState);
  const usableNativeReview = scopeSource === "workbook" && ownReview && !reviewMarkOnAnotherBook
    && visibleReviewState.phase === "reviewing" && !visibleReviewState.conflict && !visibleReviewState.pending
    && (reviewComposerMode || currentAction.kind === "review");
  const planPreviewOutcome = (message: ChatMessage) => {
    const preview = message.planPreview;
    // Changing scope also retires a plan card after a verified partial write.
    if (preview?.status === "cancelled") {
      return preview.stoppedBeforeFirstWrite ? "计划已停止，未写入工作表。" : "计划卡已关闭。请在原表核对写入结果。";
    }
    const receipt = preview?.nativeReceipt;
    if (preview?.status === "executed" && receipt) {
      if (receipt.decision === "confirmed") return "写入已完成，变更已确认。";
      if (receipt.decision === "discarded") return "本次写入已撤销。";
      if (usableNativeReview && visibleReviewState.key === message.id &&
          visibleReviewState.executionId === receipt.executionId) return "写入已完成，请在下方审阅。";
      return "写入已完成并回读。";
    }
    return preview?.status === "executed" ? "计划已执行并回读确认" : "计划预览已失效，请核对原任务结果。";
  };
  const outcomeExecutionIds=messages.map(m=>m.changeReviewExecutionId);
  const reviewHistoryStatus = useReviewHistoryStatus('wps', workbookIdentityKey, outcomeExecutionIds, resultReviewState);
  const wpsReviewPlan = executedPlan?.plan.plan ?? pendingPlan?.plan ?? null;
  const wpsReviewBarNode = (
      <ResultReviewBar
        stripIssue={compactComparison.stripIssue}
        updateOnly={reviewUpdateOnly}
        inComposer={reviewComposerMode}
        paneNeedsResize={reviewPaneNeedsResize}
        state={visibleReviewState}
        title={resultTitle}
        inlineSummary={wpsReviewPlan ? formatReadablePlanTitle(wpsReviewPlan).title : resultTitle || null}
        singleTarget={Boolean(wpsReviewPlan && wpsReviewPlan.actions.length === 1)}
      onComparisonSheet={sheet => void compactComparison.compare(sheet)}
      onCompare={() => void compactComparison.compare()}
      onExitComparison={() => void compactComparison.exit()}
      onConfirm={() => void completeResultReview('confirmed')}
      onDiscard={() => void completeResultReview('discarded')}
      onRetryCopy={() => void resultReview.retryCopyCleanup(resultReviewState.key ?? '')}
      onRetryDecision={() => void resultReview.retryDecision(resultReviewState.key ?? '')}
      onRetryMarker={!ownReview ? () => void resultReview.retryMarkerCleanup(resultReviewState.key ?? '') : undefined} />
  );
  async function completeResultReview(decision: 'confirmed'|'discarded') {
    const key=resultReviewState.key ?? '';
    const executionId=resultReviewState.executionId;
    const done=await (decision==='confirmed'?resultReview.confirm(key):resultReview.discard(key));
    if (done && executionId) await finishNativeRecoveryReview(executionId,decision).catch(() => undefined);
  }

  /**
   * 固定区域里的**恢复视图**（三张卡：已选定的恢复、多候选、读不到）。
   *
   * 三件事：
   *  - 位置：从消息流搬到输入区上方的固定区域（与 Excel 2026-10-29 的修法一致）。
   *    卡在消息末尾时，点一下追加的日志会把入口顶出视口 —— 而"要用户点的那一下"
   *    绝不能住在某条历史消息下面。
   *  - 按钮：`核对 / 继续` 已经搬到输入框右下角那颗主按钮，卡面只留一句话指路，
   *    外加 `replan / dismiss / backfill`（它们既不是核对也不是续跑）与"重新核对（只读）"。
   *  - 多候选照旧**一条也不自动挑**：候选行只显示执行身份、时间与进度。
   */
  const wpsRecoveryViewNode = (
    <>
      {/*
        终态（撤销确认 / 放弃 / 收尾）**不占固定区域**：结论、进度与边界说明一律
        移到消息流里的只读历史记录（有归属消息挂在结果卡内、无归属消息单独一条），
        固定区域这里一个像素都不画 —— 它已经没有下一步可做，不该再和"还有 N 项"抢版面。
      */}
      {wpsRecovery && wpsRecoveryTerminal === null && !wpsRecoveryComposerMode && (
        <article className="wps-write-recovery" role="status">
          <div className="wps-write-recovery-head">
            <strong>{EXECUTION_RECOVERY_TITLE}</strong>
            <span className={`wps-write-recovery-badge wps-write-recovery-${wpsRecovery.verdict.kind}`}>
              {executionRecoveryBadge(wpsRecovery.verdict)}
            </span>
          </div>
          {wpsRecovery.identity.kind !== "match" && (
            <p className="wps-write-recovery-detail">{wpsRecovery.identity.detail}</p>
          )}
          <p className="wps-write-recovery-detail">
            {wpsRecovery.checking
              ? "正在查询服务端写入现场…"
              : WPS_RECOVERY_DETAIL(wpsRecovery.verdict)}
          </p>
          <p className="wps-write-recovery-detail">
            {executionRecoveryNote(wpsRecovery.verdict)}
          </p>
          {/*
           * 按钮**只**来自判定给的 `wpsReconcileActions`，并去掉已搬到主按钮的
           * `reconcile / resume`：判定说证据不足/现场冲突就一个写入或补记按钮都不画，
           * "继续"只在真的能安全续跑时出现（在主按钮上）。
           */}
          {wpsRecovery.verdict.kind === "blocked" && wpsRecovery.verdict.reason === "source_changed" && <>
            {canContinueCellCopy(wpsRecovery.state ? {actions:wpsRecovery.state.descriptor.actions,calculatedResultEvidence:wpsRecovery.state.descriptor.resumeContext?.calculatedResultEvidence} : null) ? <button type="button" disabled={busy} onClick={()=>void continueWpsLatestCopy()}>按最新数据继续</button> : <p>当前记录缺少完整的原计划逐格映射，不能再次按最新数据接续；已写部分仍按已有恢复材料独立核对。</p>}
            <button type="button" disabled={busy} onClick={()=>void inspectWpsWrittenPart()}>查看已写部分</button>
            {wpsWrittenInspection?.operationId===wpsRecovery.operationId && wpsWrittenInspection.canUndo && <button type="button" disabled={busy} onClick={()=>void restoreWpsWrittenCopy()}>撤销本次已写部分</button>}
            {wpsWrittenInspection?.operationId===wpsRecovery.operationId && <p role="status" data-written-inspection>{wpsWrittenInspection.detail}</p>}
          </>}
          {wpsRecovery.verdict.kind === "blocked" && wpsRecovery.verdict.reason === "authorization_missing" && onOpenScope &&
            <button type="button" disabled={busy} onClick={onOpenScope}>选择工作表并继续</button>}
          {wpsRecovery.verdict.kind === "replan" && <label>
            <input type="checkbox" checked={recoveryScopeConfirmed}
              onChange={(event) => setRecoveryScopeConfirmed(event.target.checked)} />
            使用当前已选工作表重新读取和规划；校验通过后执行，再审阅结果。
          </label>}
          <div className="wps-write-recovery-actions">
            {(wpsRecovery.verdict.kind === "reconcile" || wpsRecovery.verdict.kind === "resume") && (
              <p className="wps-recovery-primary-hint" data-recovery-primary-hint={wpsRecovery.verdict.kind}>
                {/*
                 * 两种说法**分开写**：输入区真的摆着主操作时照实说"在输入框里"；
                 * 输入区归别的正事（审阅在等决定 / 澄清在等回答 / 正在跑）时，
                 * 恢复操作区不接管，那里只剩一块普通 textarea —— 再那么说就是让用户
                 * 去点一颗不存在的按钮。恢复待办本身没被藏起来，它就在固定区域的
                 * chip 里（点一下这张卡就回到主视图）。
                 */}
                {wpsRecoveryComposerMode || wpsRecoveryPendingEntry !== null
                  ? wpsRecovery.verdict.kind === "reconcile"
                    ? `下一步「${wpsRecoveryPrimaryLabel}」在输入框里：只读核对，不写任何单元格。`
                    : `下一步「${wpsRecoveryPrimaryLabel}」在输入框里：只执行剩下的动作，已写过的不会重写。`
                  : wpsRecovery.verdict.kind === "reconcile"
                    ? `下一步「${wpsRecoveryPrimaryLabel}」：等当前事项处理完后，入口会出现在输入框里 —— 它只读核对，不写任何单元格。`
                    : `下一步「${wpsRecoveryPrimaryLabel}」：等当前事项处理完后，入口会出现在输入框里 —— 它只执行剩下的动作，已写过的不会重写。`}
              </p>
            )}
            {wpsReconcileActions(wpsRecovery.verdict)
              /*
               * `reconcile / resume` 已在输入框里；`dismiss` 在**同一块操作区的
               * 「查看详情」里**（次要位置，并且明说它不等于撤销）。
               *
               * 只在操作区真的接手输入框时才把 `dismiss` 从卡面收走 —— 结论是
               * `blocked` / `insufficient` 时根本没有操作区，卡面就是它唯一的入口，
               * 收走等于把用户锁在一条再也收不起来的提示里。
               */
              .filter((action) =>
                action !== "reconcile" &&
                action !== "resume" &&
                !(action === "dismiss" && wpsRecoveryComposerMode)
              )
              .map((action) => (
                <button
                  key={action}
                  className="wps-recovery-action"
                  type="button"
                  disabled={busy || wpsRecovery.checking || wpsRecovery.acting || (action === "replan" && !recoveryScopeConfirmed)}
                  onClick={() => void runWpsRecoveryAction(action)}
                >
                  {WPS_RECOVERY_ACTION_LABEL[action]}
                </button>
              ))}
            {(wpsRecovery.verdict.kind === "blocked" || wpsRecovery.verdict.kind === "insufficient") && recoveryCanRecheck(wpsRecovery.verdict) &&
              <button type="button" disabled={busy || wpsRecovery.checking || wpsRecovery.acting}
                onClick={() => void refreshWpsRecovery()}>重新核对（只读）</button>}
          </div>
          {/*
           * 开发诊断（仅 DEV，收起状态）。只放原因码与计数，不放任何单元格内容。
           * 用 `<details>` 而不是按钮：不往动作区里塞可执行项。
           */}
          {import.meta.env.DEV && (
            <details className="wps-recovery-diag">
              <summary>开发诊断（仅 DEV）</summary>
              <pre>{wpsRecoveryDiagnosticReport()}</pre>
            </details>
          )}
        </article>
      )}

      {wpsRecoveryChoices && (
        <article className="wps-write-recovery" role="status">
          <div className="wps-write-recovery-head">
            <strong>这个工作簿有未完成的写入</strong>
            <span className="wps-write-recovery-badge wps-write-recovery-insufficient">需要选择</span>
          </div>
          <p className="wps-write-recovery-detail">{PENDING_DISCOVERY_CHOOSE_DETAIL}</p>
          {wpsRecoveryChoices.truncated && (
            <p className="wps-write-recovery-detail">{PENDING_DISCOVERY_TRUNCATED_DETAIL}</p>
          )}
          <div className="wps-recovery-candidates">
            {wpsRecoveryChoices.candidates.map((candidate) => (
              <button
                key={candidate.operationId}
                type="button"
                className="wps-recovery-candidate"
                disabled={busy}
                onClick={() => void selectWpsRecoveryCandidate(candidate, wpsRecoveryChoices.workbookIdentity)}
              >
                <span className="wps-recovery-candidate-id">{shortWpsOperationId(candidate.operationId)}</span>
                <span className="wps-recovery-candidate-progress">{pendingExecutionCandidateLabel(candidate)}</span>
                <span className="wps-recovery-candidate-time">{pendingCandidateTimeLabel(candidate.updatedAt)}</span>
              </button>
            ))}
          </div>
          <div className="wps-write-recovery-actions">
            <button type="button" className="wps-recovery-action" disabled={busy}
              onClick={() => void refreshWpsDiscovery()}>重新核对（只读）</button>
          </div>
        </article>
      )}

      {/*
       * 查不到 ≠ 没有。服务不可达 / 身份被拒 / 响应不合规时给出这一张，
       * 文案明确"暂时读不到"，绝不写成"没有未完成任务"。
       */}
      {wpsDiscoveryFailure && !wpsRecovery && !wpsRecoveryChoices && (
        <article className="wps-write-recovery" role="status">
          <div className="wps-write-recovery-head">
            <strong>上次写入的恢复核对</strong>
            <span className="wps-write-recovery-badge wps-write-recovery-insufficient">暂时读不到</span>
          </div>
          <p className="wps-write-recovery-detail">{wpsDiscoveryFailure}</p>
          <div className="wps-write-recovery-actions">
            <button type="button" className="wps-recovery-action" disabled={busy}
              onClick={() => void refreshWpsDiscovery()}>重新核对（只读）</button>
          </div>
        </article>
      )}
    </>
  );

  /*
   * 消息行的分组呈现（署名 + 组间/组内间距），判据在 `packages/core/messageRows.ts`。
   *
   * 一段回复在账本里是多条消息（过程卡一条、结论一条、结果卡一条），每条都印一次
   * 「Excel Bro」就会读成三件事。判据与 Excel 侧**是同一份**：两端各写一遍
   * "行为相似"的副本，就会出现一边省了、另一边还印着，而用户切换端时看到的
   * 其实是同一段对话。
   */
  /*
   * 短操作反馈按 executionId 挂回自己的执行记录，判据与 Excel 端是同一份
   * `groupOperationFeedback`。找不到执行身份的消息照旧单独渲染，绝不瞎挂。
   */
  const feedbackGrouping = groupOperationFeedback(messages);
  const displayedMessages = messages.filter(message => !isLegacyReviewMarkNotice(message));
  const { suppressedWpsPlanIds, absorbedWpsPlanByReceiptId } = (() => {
    const suppressed = new Set<string>();
    const byReceipt = new Map<string, ChatMessage>();
    for (let i = 0; i < displayedMessages.length; i += 1) {
      const candidate = displayedMessages[i];
      if (
        candidate.planPreview?.status !== "executed" ||
        candidate.planPreview.nativeReceipt ||
        (pendingPlan && pendingPlanMessageId === candidate.id) ||
        candidate.verification ||
        candidate.clarification ||
        candidate.localResult ||
        candidate.resultContext ||
        candidate.planningPause ||
        candidate.errorDetail ||
        candidate.changeReviewExecutionId ||
        activeActivityMessageId === candidate.id
      ) {
        continue;
      }
      const planForEcho =
        executedPlan?.messageId === candidate.id
          ? executedPlan.plan.plan
          : { title: candidate.planPreview.title };
      if (!(shouldSuppressDuplicatePlanText(candidate.text, planForEcho) || !candidate.text.trim())) {
        continue;
      }
      for (let j = i + 1; j < displayedMessages.length; j += 1) {
        const later = displayedMessages[j];
        if (later.role === "user") break;
        if (later.role === "assistant" && later.verification && !byReceipt.has(later.id)) {
          suppressed.add(candidate.id);
          byReceipt.set(later.id, candidate);
          break;
        }
      }
    }
    return { suppressedWpsPlanIds: suppressed, absorbedWpsPlanByReceiptId: byReceipt };
  })();
  const messageRowChrome = messageRowPresentation(displayedMessages.map((message) => ({
    role: message.role,
    text: message.text,
    segmentId: message.replySegment?.id ?? null,
    badge: messageAuthorBadge(message),
    processLog: message.activityLog,
    // 原问题保留为只读消息；已归属的操作反馈与已合入回执卡的过渡计划壳不再单独占行。
    skipped: Boolean(
      feedbackGrouping.suppressed.has(message.id) ||
        suppressedWpsPlanIds.has(message.id)
    )
  })));

  const composerAppMenu = (
    <ComposerAppMenu logoSrc={brandLogoUrl} open={moreMenuOpen}
      onToggle={() => { const nextOpen = !moreMenuOpen; closeHeaderSurfaces(); setMoreMenuOpen(nextOpen); }} onClose={() => setMoreMenuOpen(false)}>
      <button type="button" role="menuitem" className="tools-entry" aria-label="我的工具" disabled={busy}
        onClick={() => { closeHeaderSurfaces(); setToolsOpen(true); }}><strong>工具</strong><span>打开我的工具</span></button>
      <button type="button" role="menuitemcheckbox" className="pet-toggle" aria-checked={petVisible}
        aria-label={petVisible ? "隐藏 EB 助手" : "显示 EB 助手"}
        onClick={() => { setMoreMenuOpen(false); setPetVisible((visible) => !visible); }}>
        <strong>宠物</strong><span>{petVisible ? "已显示 · 点击隐藏" : "已隐藏 · 点击显示"}</span>
      </button>
      <button type="button" role="menuitem" onClick={() => { setMoreMenuOpen(false); setThemeOpen(true); }}>
        <strong>壁纸</strong><span>设置主题与背景</span>
      </button>
      <button type="button" role="menuitem" onClick={() => { setMoreMenuOpen(false); setRuleManagerOpen(true); }}>
        <strong>EB 函数说明</strong><span>查看内置 =EB() 函数用法</span>
      </button>
      <button
        type="button"
        role="menuitem"
        onClick={() => {
          setMoreMenuOpen(false);
          openFocusWindow();
        }}
        disabled={focusOpening}
      >
        <strong>{focusOpening ? "正在打开..." : "专注窗口"}</strong>
        <span>在独立窗口中查看对话、结果与工具说明</span>
      </button>
      <div role="separator" />
      <button type="button" role="menuitem" onClick={() => {
        setMoreMenuOpen(false);
        try { append({role: 'system', text: widenWpsPane(getWpsApplication(), window.innerWidth)}); }
        catch { append({role: 'system', text: '宿主暂不可用，窗格宽度未调整。'}); }
      }}>
        <strong>加宽对话窗格</strong><span>扩大对话区域</span>
      </button>


    </ComposerAppMenu>
  );

  /*
   * 底部结构与 Excel 端同构：`.composer-pending` 收全部通知/状态/恢复摘要，
   * `.composer-dock` 里只有工具栏与输入框，两者紧贴。判据 `composerPendingSummary`
   * 与 `ComposerPendingBar` 都在共享层，本端只填自己核实过的事实。
   */
  const pendingNodes: Array<{ item: ComposerPendingItem; node: ReactNode }> = [];
  if (sourceAuthorization.task?.status === 'deferred') pendingNodes.push({
    item: { id: 'source-authorization', kind: 'decision', label: `原查询等待选表：${sourceAuthorization.task.required.join('、')}` },
    node: <button type="button" onClick={sourceAuthorization.show}>继续选择来源工作表</button>
  });
  const pushPending = (item: ComposerPendingItem, node: ReactNode | null | false) => {
    if (node === null || node === false || node === undefined) return;
    pendingNodes.push({ item, node });
  };
  const wpsReviewStatusBarVisible = !reviewMarkOnAnotherBook && !visibleReviewState.conflict && resultReviewState.phase !== 'retained' && !reviewComposerMode && resultReviewVisible(visibleReviewState)
    && !resultReviewNeedsDecision(visibleReviewState)
    && !reviewStatusBarSuppressedByRecovery({
      recoveryComposerActive: wpsRecoveryComposerMode && resultReviewState.phase === "failed" && !resultReviewState.markerPending,
      reviewExecutionId: resultReviewState.executionId,
      reviewKey: resultReviewState.key,
      failedExecution: wpsReviewExecutionOperationIdRef.current,
      recoveryOperationId: wpsRecovery?.operationId ?? null
    });
  pushPending(
    {id:`review-conflict:${resultReviewState.executionId}`,label:'目标内容已变化，等待处理',kind:'decision',attentionKey:`${resultReviewState.executionId}:target_content_changed`},
    !reviewMarkOnAnotherBook && Boolean(resultReviewState.conflict) && <ReviewConflictNotice key={resultReviewState.executionId} state={resultReviewState} onRetain={()=>void resultReview.retainCurrent(resultReviewState.key ?? '')} />
  );
  pushPending(
    { id: "review-status", label: "本次执行状态", kind: resultReviewState.phase === "reviewing" ? "decision" : "status" },
    wpsReviewStatusBarVisible && wpsReviewBarNode
  );
  pushPending(
    targetScopePendingItem(targetGuard.notice),
    targetGuard.notice && onOpenScope && !scopePickerOpen && <TargetScopeNotice notice={targetGuard.notice}
      error={targetGuard.error} busy={targetGuard.confirming} onOpenScope={onOpenScope}
      onRecheck={() => void targetGuard.recheck()}
      onConfirmOriginal={() => void targetGuard.confirm("original", [])}
      restoredScope={scopeRestored} />
  );
  pushPending(
    { id: "service", label: "服务状态", kind: "status" },
    Boolean(composerStatusText) && <p className="composer-service-status" role="status">{composerStatusText}</p>
  );
  const dockVisible = currentAction.kind === "review" || currentAction.kind === "recovery"
    || currentAction.others.length > 0;
  pushPending(
    {
      id: "dock",
      label: currentAction.kind === "recovery" && wpsRecovery
        ? recoveryBlockSummary(wpsRecovery.verdict) ?? currentActionShortLabel(currentAction.kind)
        : currentAction.kind === "review" ? currentActionShortLabel(currentAction.kind) : "其他待处理事项",
      attentionKey: currentAction.kind === "recovery" && wpsRecovery && recoveryBlockSummary(wpsRecovery.verdict)
        ? `${wpsRecovery.operationId}:${recoveryBlockSummary(wpsRecovery.verdict)}` : undefined,
      kind: currentAction.kind === "review" ? "decision" : "recovery"
    },
    dockVisible && <ComposerActionDock
      selection={currentAction} onSwitch={setDockPinned} clarificationSwitchable={Boolean(interruptedClarificationMessage)}
      views={{ review: reviewComposerMode ? null : wpsReviewBarNode, recovery: wpsRecoveryViewNode }} />
  );
  pushPending(
    { id: "recovery-pending", label: "恢复待办", kind: "recovery" },
    wpsRecoveryPendingEntry && wpsRecovery && <RecoveryPendingEntry
      entry={wpsRecoveryPendingEntry} busy={busy}
      onReturn={() => setRecoveryComposerChoice({
        operationId: wpsRecovery.operationId, choice: "recovery"
      })} />
  );
  pushPending(
    { id: "task-status", label: "任务状态", kind: "status" },
    !wpsRecoveryComposerMode &&
      !reviewComposerMode &&
      Boolean(
        taskExecutionNoticeText(
          composerPrimary,
          visibleReviewState.phase === "reviewing",
          visibleReviewState.conflict
        )
      ) && (
        <div className="task-execution-notice-row">
          <TaskExecutionNotice
            action={composerPrimary}
            reviewing={visibleReviewState.phase === "reviewing"}
            reviewConflict={visibleReviewState.conflict}
          />
          {composerPrimary.kind === "continue" && composerPausedMessage && (
            <button
              type="button"
              className="task-execution-cancel-button"
              disabled={busy || preparingImages}
              onClick={() => cancelPausedWpsTask(composerPausedMessage)}
            >
              取消任务
            </button>
          )}
        </div>
      )
  );
  const composerPendingItems = pendingNodes.map(({ item }) => item);

  return (
    <section className="wps-chat-shell chat-shell chat-shell-headerless">
      {targetGuard.notice && !onOpenScope && <AuthorizedTargetConfirmation notice={targetGuard.notice}
        error={targetGuard.error} busy={targetGuard.confirming}
        onConfirm={(choice, selected) => void targetGuard.confirm(choice, selected)} onCancel={targetGuard.cancel}
        onRecheck={() => void targetGuard.recheck()} />}


      {toolsOpen && (
        <aside className="tool-drawer" aria-label="我的工具">
          <div className="tool-drawer-header">
            <div><strong>我的工具</strong><span>选择后仍会先校验并预览，不会立即修改工作簿</span></div>
            <button type="button" aria-label="关闭" onClick={() => setToolsOpen(false)}>×</button>
          </div>
          <div className="tool-library">
            {tools.length === 0 && queryTools.length === 0 ? (
              <div className="tool-empty">
                <i>▦</i><strong>工具箱还是空的</strong><span>执行并验证一个计划后，可以把它保存到这里。</span>
              </div>
            ) : (
              <>
                <div className="tool-library-intro">
                  <span>工具箱</span><strong>今天想用哪一个？</strong>
                  <p>这里显示当前 WPS 加载项保存的工具；运行前仍会按 WPS 白名单和本次授权重新校验。</p>
                </div>
                <div className="tool-card-grid">
                  {tools.map((tool) => (
                    <article className="tool-card-wrap" key={tool.id}>
                      <button className="tool-card" type="button" onClick={() => void prepareSavedWorkflow(tool)}>
                        <span className="tool-card-icon tone-green">▦</span>
                        <span className="tool-card-copy">
                          <small>工作流</small><strong>{tool.name}</strong><span>{tool.description}</span>
                        </span>
                      </button>
                      <div className="tool-card-footer">
                        <span className="tool-card-meta">{tool.planTemplate.actions.length} 个步骤 · 点击后预览</span>
                        <span className="tool-card-actions">
                          <button type="button" className="tool-card-edit" onClick={() => openToolPlanEditor(tool)}>编辑计划</button>
                          <button type="button" className="tool-card-delete" onClick={() => deleteSavedTool(tool)}>删除</button>
                        </span>
                      </div>
                    </article>
                  ))}
                  {queryTools.map((tool) => (
                    <article className="tool-card-wrap" key={tool.id}>
                      <button
                        className="tool-card"
                        type="button"
                        onClick={() => void runSavedQuery(tool)}
                      >
                        <span className="tool-card-icon tone-blue">查</span>
                        <span className="tool-card-copy">
                          <small>固化查询</small><strong>{tool.name}</strong><span>{tool.description}</span>
                        </span>
                      </button>
                      <div className="tool-card-footer"><span className="tool-card-meta">本地确定性执行 · 模型调用 0 次</span></div>
                    </article>
                  ))}
                </div>
              </>
            )}
          </div>
        </aside>
      )}

      {toolPlanEdit && (
        <aside className="tool-drawer plan-editor-drawer" aria-label="编辑工具计划模板">
          <div className="tool-drawer-header">
            <div>
              <strong>编辑工具计划模板</strong>
              <span>保存会检查 JSON 格式与白名单结构；运行前仍会按当前授权重新校验并预览</span>
            </div>
            <button type="button" aria-label="关闭" onClick={() => setToolPlanEdit(null)}>×</button>
          </div>
          <div className="plan-editor-body">
            <ControlledScriptEditor getAuthorizedSheets={scriptAuthorizedSheets}
              draft={toolPlanEdit.draft} onApply={value => setToolPlanEdit({ ...toolPlanEdit, draft: value, error: null })} disabled={busy} />
            <textarea
              className="plan-editor-textarea"
              aria-label="编辑工具计划 JSON"
              rows={14}
              value={toolPlanEdit.draft}
              disabled={busy}
              onChange={(event) => setToolPlanEdit({ ...toolPlanEdit, draft: event.target.value, error: null })}
            />
            {toolPlanEdit.error && <p role="alert" className="plan-editor-error">{toolPlanEdit.error}</p>}
            <div className="inline-plan-buttons">
              <button type="button" className="secondary-button" onClick={() => setToolPlanEdit(null)}>放弃修改</button>
              <button type="button" className="primary-button" onClick={applyEditedToolTemplate}>保存</button>
            </div>
          </div>
        </aside>
      )}

      {backupOpen && (
        <aside className="tool-drawer" aria-label="备份与恢复">
          <div className="tool-drawer-header">
            <div><strong>备份与恢复</strong><span>WPS 写入前保存完整快照，并在撤销前核对后续修改</span></div>
            <button type="button" aria-label="关闭" onClick={() => setBackupOpen(false)}>×</button>
          </div>
          <div className="wps-backup-content">
            {undoRecord ? (
              <section className="wps-backup-card">
                <span>最近恢复点</span><strong>{undoRecord.planTitle}</strong>
                {/*
                  标明它属于哪一次执行：恢复点是**上一轮**写入留下的，
                  不是当前这轮请求的下一步。短 id 足够区分，长 id 不必要地占地方。
                */}
                <small>所属执行 {undoRecord.executionId.slice(0, 8)}</small>
                <small>{undoRecord.state === "undo_conflict" ? "检测到后续修改，需要先处理冲突" : "当前可安全撤销"}</small>
                {/*
                  处理中原入口改字 + 禁用：不新增过程卡片，也不追加逐步进度消息。
                  重复点击在这一步就被挡掉（`undoingExecutionId` 命中即禁用）。
                */}
                <button type="button"
                  disabled={busy || undoRecord.state === "undo_conflict" || undoingExecutionId === undoRecord.executionId}
                  onClick={() => void undoExecution(undoRecord.executionId)}>
                  {undoingExecutionId === undoRecord.executionId ? "↶ 正在撤销…" : "↶ 撤销本次执行"}
                </button>
              </section>
            ) : (() => {
              /*
               * 空态分两种真实含义（判据在共享层 `backupEmptyState`）：
               * 「暂无恢复点」与「本次执行已撤销」。旧文案说"只有确认并完成写入后才会创建"，
               * 把写前快照说成了确认之后的事 —— 顺序反了，而且撤销之后再说"还没有恢复点"，
               * 会让人以为这次根本没被保护过。
               *
               * `latestExecutionUndone` 只认结果卡上那条权威留痕（`verification.status`），
               * 不按"刚点过撤销按钮"猜：撤销失败时它不会变成已撤销。
               */
              const latest = [...messages]
                .reverse()
                .find((message) => message.verification?.executionId);
              const empty = backupEmptyState({
                hasUndoRecord: false,
                latestExecutionUndone: latest?.verification?.status === "undone"
              });
              if (!empty) return null;
              return (
                <div className="tool-empty" data-backup-empty={empty.kind}>
                  <i>↶</i>
                  <strong>{empty.title}</strong>
                  <span>{empty.hint}</span>
                </div>
              );
            })()}
            <WorksheetCheckpointRecoverySection
              controller={worksheetCheckpoint}
              workbookPath={checkpointWorkbookPath}
            />
          </div>
        </aside>
      )}

      {historyOpen && (
        <aside className="tool-drawer history-drawer" aria-label="历史对话">
          <div className="tool-drawer-header">
            <div><strong>历史对话</strong><span>新建对话不会覆盖之前的记录</span></div>
            <button type="button" aria-label="关闭" onClick={() => setHistoryOpen(false)}>×</button>
          </div>
          <div className="history-list">
            <ExecutionLookupHistory history={wpsLookup.history} detail={wpsLookup.detail}
              busy={busy || wpsLookup.checking !== null} onRecheck={operationId => void recheckWpsExecutionLookup(operationId)} />
            {[...chatHistory.conversations]
              .sort((left, right) => right.updatedAt.localeCompare(left.updatedAt))
              .map((conversation) => {
                const active = conversation.id === chatHistory.activeConversationId;
                const questionCount = conversation.messages.filter(
                  (message) => message.role === "user"
                ).length;
                return (
                  <article className={`history-item${active ? " active" : ""}`} key={conversation.id}>
                    <button
                      className="history-open-button"
                      type="button"
                      disabled={busy}
                      onClick={() => openConversation(conversation.id)}
                    >
                      <span className="history-title-row">
                        <strong>{conversation.title}</strong>
                        {active && <em>当前</em>}
                      </span>
                      <span>
                        {formatConversationTime(conversation.updatedAt)}
                        {questionCount > 0 ? ` · ${questionCount} 条提问` : " · 尚未提问"}
                      </span>
                    </button>
                    <button
                      className="history-delete-button"
                      type="button"
                      disabled={busy}
                      title={`删除「${conversation.title}」`}
                      aria-label={`删除「${conversation.title}」`}
                      onClick={() => deleteConversation(conversation.id)}
                    >
                      删除
                    </button>
                  </article>
                );
              })}
          </div>
          <button className="history-new-button" type="button" disabled={busy} onClick={startNewConversation}>＋ 新建对话</button>
        </aside>
      )}

      {pendingDeleteConversationId && chatHistory.conversations
        .filter((conversation) => conversation.id === pendingDeleteConversationId)
        .map((conversation) => <HistoryDeleteDialog key={conversation.id}
          title={conversation.title} onCancel={() => setPendingDeleteConversationId(null)}
          onConfirm={confirmDeleteConversation} disabled={busy} />)}

      <div className={`message-stream-shell${messages.filter((message) => message.role === "user").length > 1 ? " has-conversation-navigation" : ""}${newConversationNotice ? " conversation-starting" : ""}`}>
      {newConversationNotice && (
        <div className="new-conversation-toast" role="status">
          {newConversationNotice.previousSaved ? "已新建对话" : "当前已是新对话"}
        </div>
      )}
      {copyError && (
        <div className="new-conversation-toast" role="status">
          复制未成功；可以选中文字后使用 Ctrl+C
        </div>
      )}
      <main ref={messageStreamRef} className="message-stream" aria-live="polite" onScroll={handleMessageStreamScroll}>
        {displayedMessages.length === 0 && (
          <article className="message-row assistant welcome">
            <div className="message-content">
              <div className="message-author">Excel Bro</div>
              <p className="message-text">
              {modelCatalogFailed
                ? "你好。点击上方模型图标开始连接；如果你已配置过模型，Excel Bro 后台连接后会自动显示。"
                : modelNotConfigured
                ? "你好。添加一个模型连接后，即可查询、分析或修改已授权的工作表。"
                : canWrite
                  ? "你好。直接告诉我你想查询、分析或修改什么；涉及写入时，我会在授权范围内完成校验和执行，再展示结果供你审阅。"
                  : `你好。你可以查询和分析工作表；写入前还需通过当前文件检查：${writeStatusReason}`}
              </p>
            </div>
          </article>
        )}

        {displayedMessages.map((message, messageIndex) => {
          if (feedbackGrouping.suppressed.has(message.id) || suppressedWpsPlanIds.has(message.id)) return null;
          const absorbedPlanMsg = absorbedWpsPlanByReceiptId.get(message.id) ?? null;
          const effectiveWpsActivityLog = absorbedPlanMsg
            ? mergeTurnActivityLogs(absorbedPlanMsg.activityLog, message.activityLog)
            : message.activityLog;
          const anchorFeedback = feedbackGrouping.byAnchor.get(message.id);
          const hasOutcomeSummary = Boolean(
            effectiveWpsActivityLog || message.verification || message.changeReviewExecutionId
          );
          const outcomeLive = activeActivityMessageId === message.id;
          const wasAbandoned = Boolean(
            message.verification?.abandoned ||
              anchorFeedback?.some((item) => item.kind === "discarded")
          );
          const outcomePhase = processOutcomePhaseFrom({
            currentExecutionPhase: reviewHistoryStatus.executionPhase(
              processMessageExecutionId(message, outcomeExecutionIds)
            ),
            undone: Boolean(message.verification?.status === "undone" && !wasAbandoned),
            abandoned: wasAbandoned,
            reviewPhase:
              message.id === lastExecutionMessageId && !reviewMarkOnAnotherBook
                ? resultReviewState.phase
                : null
          });
          const summaryShowsConfirmed =
            hasOutcomeSummary && !outcomeLive && outcomePhase === "confirmed";
          const visibleFeedback = anchorFeedback?.filter(
            (record) =>
              record.kind !== "confirmed" ||
              !summaryShowsConfirmed ||
              anchorFeedback.some((item) => item.kind === "copy_cleanup_failed")
          );
          const activePlanForMessage =
            pendingPlan && pendingPlanMessageId === message.id
              ? pendingPlan.plan
              : executedPlan?.messageId === message.id
                ? executedPlan.plan.plan
                : message.planPreview
                  ? { title: message.planPreview.title }
                  : null;
          const suppressWpsPlanEcho = shouldSuppressDuplicatePlanText(message.text, activePlanForMessage);
          const wpsCopyText = message.feedback
            ? ""
            : formatMessageCopyText({
                text: message.text,
                suppressText: suppressWpsPlanEcho,
                clarification: message.clarification
                  ? {
                      summary: message.clarification.summary,
                      question: message.clarification.question,
                      reason: message.clarification.reason,
                      status: message.clarification.status,
                      resolvedLabel: message.clarification.answer,
                      options: message.clarification.options
                    }
                  : null,
                localResult: message.localResult
                  ? {
                      title: message.localResult.title,
                      rowCount: message.localResult.rowCount,
                      columnCount: message.localResult.columnCount,
                      headers: message.localResult.headers,
                      sourceSheets: message.localResult.sourceSheets
                    }
                  : null,
                resultContext: message.resultContext
                  ? {
                      title: message.resultContext.title,
                      headers: message.resultContext.headers,
                      rows: message.resultContext.rows,
                      sourceSheets: message.resultContext.sourceSheets,
                      warnings: message.resultContext.warnings
                    }
                  : null,
                plan: message.planPreview
                  ? {
                      title: message.planPreview.title,
                      summary: planPreviewOutcome(message)
                    }
                  : null,
                verification: message.verification
                  ? {
                      title:
                        message.verification.status === "undone"
                          ? "已撤销并恢复"
                          : WPS_EXECUTION_OUTCOME_LABEL[normalizeWpsExecutionOutcome(message.verification.outcome)],
                      summary: `${message.verification.actionCount} 个动作 · ${message.verification.cellCount} ${WPS_EXECUTION_OUTCOME_DETAIL_SUFFIX[normalizeWpsExecutionOutcome(message.verification.outcome)]}`,
                      targets: message.verification.targets.map(
                        (target) => `${planActionLabel(target.type)} · ${target.sheetName}!${target.range}`
                      )
                    }
                  : null,
                planningResume: message.planningPause
                  ? {
                      heading: message.planningPause.resolved
                        ? message.planningPause.terminalReason ?? "本段已接续，查看后续结果"
                        : message.planningPause.awaitingStatus
                          ? "已暂停接收，待核对原任务"
                          : WPS_PLANNING_PAUSE_LABEL[message.planningPause.pauseType],
                      reason: message.planningPause.reason,
                      detail: message.planningPause.detail
                    }
                  : null,
                activity:
                  activeActivityMessageId !== message.id && effectiveWpsActivityLog?.steps.length
                    ? { steps: effectiveWpsActivityLog.steps }
                    : null,
                errorDetail: message.errorDetail ?? null,
                attachmentNames: message.attachmentNames ?? null
              });
          return (
          <Fragment key={message.id}>
            <ConversationMessage id={message.id} role={message.role}
              origin={message.role === "system" ? message.taskOriginLabel : undefined}
              workbookName={targetGuard.binding?.name}
              requestText={originRequestText(message.taskOriginLabel, messages)}
              actions={wpsCopyText ? <MessageCopyButton
                copied={copiedMessageId === message.id}
                onClick={() => void copyMessage(message.id, wpsCopyText)}
              /> : null}
              groupStart={messageRowChrome[messageIndex]?.groupStart}
              author={messageRowChrome[messageIndex]?.author} badge={messageAuthorBadge(message)}
              executionResult={Boolean(message.verification || message.planPreview)}
              feedback={visibleFeedback && visibleFeedback.length > 0
                ? <ExecutionFeedbackSummary records={visibleFeedback} /> : undefined}>
              {effectiveWpsActivityLog && effectiveWpsActivityLog.steps.length > 0 && (() => {
                const isLiveActivity = activeActivityMessageId === message.id;
                const hasPrePlanningPause =
                  message.replySegment?.status !== "superseded" &&
                  prePlanningPause.entries.some(
                    (entry) =>
                      entry.messageId === message.id &&
                      entry.conversationId === chatHistory.activeConversationId
                  );
                const linkedWpsPauseMessage =
                  !isLiveActivity && message.replySegment?.status !== "superseded"
                    ? messages.find(
                        (item) =>
                          item.planningPause &&
                          !item.planningPause.resolved &&
                          (item.planningPause.awaitingStatus || item.planningPause.canContinue) &&
                          (item.id === message.id || composerPausedMessage?.id === item.id)
                      )
                    : undefined;
                return (
                  <TaskProgressTimeline
                    log={effectiveWpsActivityLog}
                    live={isLiveActivity}
                    segment={{
                      live: isLiveActivity,
                      continuesTask: message.replySegment?.continuesTask,
                      ...(message.replySegment?.nextSegmentId
                        ? {
                            onShowLater: () => jumpToMessage(message.replySegment!.nextSegmentId!),
                            laterLabel: "查看后续进展"
                          }
                        : {})
                    }}
                    onRetry={
                      message.retryPrompt && message.replySegment?.status !== "superseded"
                        ? () => void retryStoppedTurn(message)
                        : undefined
                    }
                    retryDisabled={busy || preparingImages}
                    onContinue={
                      hasPrePlanningPause
                        ? () => void restartEarlyAnalysis(`preplanning-${message.id}`)
                        : undefined
                    }
                    onCancelPaused={
                      hasPrePlanningPause
                        ? () => cancelPausedWpsTask(message)
                        : linkedWpsPauseMessage && linkedWpsPauseMessage.id === message.id
                          ? () => cancelPausedWpsTask(linkedWpsPauseMessage)
                          : undefined
                    }
                    continueBusy={busy}
                    continuationError={prePlanningPause.entries.find((entry) => entry.messageId === message.id)?.error}
                    onStop={
                      isLiveActivity && cardPauseButton.canPause
                        ? () => pauseCurrentTurn("card")
                        : undefined
                    }
                    onCancel={
                      isLiveActivity && cardPauseButton.canPause
                        ? () => cancelCurrentTurn("card")
                        : undefined
                    }
                    awaitingAnswer={message.clarification?.status === "pending"}
                  />
                );
              })()}
              {message.localResult && (
                <LocalResultCardView
                  card={message.localResult}
                  assistantNote={
                    !message.errorDetail &&
                    !message.planningPause &&
                    !prePlanningPause.entries.some((entry) => entry.messageId === message.id)
                      ? message.text
                      : null
                  }
                  load={(resultRef) =>
                    message.localResultBinding
                      ? loadWpsBridgeResult(message.localResultBinding, resultRef)
                      : Promise.resolve(null)
                  }
                />
              )}
              {message.resultContext ? (
                <section className="query-result-card">
                  <HistoricalExecutionText status={reviewHistoryStatus(message.changeReviewExecutionId)} text={message.text} />
                  <div className="wps-query-result-meta">
                    <strong>{message.resultContext.title}</strong>
                    <span>显示 {Math.min(20, message.resultContext.rows.length)} / {message.resultContext.rows.length} 行</span>
                    {message.resultContext.sourceSheets.length > 0 && (
                      <small>数据来源：{message.resultContext.sourceSheets.join("、")}</small>
                    )}
                  </div>
                  <div className="preview-table-wrap">
                    <table>
                      <thead>
                        <tr>
                          {message.resultContext.headers.map((header) => <th key={header}>{header}</th>)}
                        </tr>
                      </thead>
                      <tbody>
                        {message.resultContext.rows.slice(0, 20).map((row, rowIndex) => (
                          <tr key={rowIndex}>
                            {row.map((cell, columnIndex) => (
                              <td key={columnIndex}>{cell == null ? "" : String(cell)}</td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  {message.resultContext.warnings.length > 0 && (
                    <ul className="wps-query-result-warnings">
                      {message.resultContext.warnings.map((warning, index) => <li key={`${index}:${warning}`}>{warning}</li>)}
                    </ul>
                  )}
                </section>
              ) : message.text && !suppressWpsPlanEcho && !(message.localResult && !message.errorDetail) && !message.planningPause &&
                  !prePlanningPause.entries.some((entry) => entry.messageId === message.id) ? (
                <>
                  <HistoricalExecutionText status={reviewHistoryStatus(message.changeReviewExecutionId)} text={message.text} />
                  {message.errorDetail && (
                    <details className="message-error-detail">
                      <summary>查看错误详情</summary>
                      <pre>{message.errorDetail}</pre>
                    </details>
                  )}
                </>
              ) : null}
              {hasOutcomeSummary && !message.verification && (
                <ProcessResultSummary
                  reviewStatus={reviewHistoryStatus(message.changeReviewExecutionId)}
                  dedupeWithReceiptCard={false}
                  suppressWhileReviewDockOpen={reviewComposerMode && message.id === lastExecutionMessageId && !reviewMarkOnAnotherBook}
                  input={{
                  live: outcomeLive,
                  phase: outcomePhase,
                  reviews: message.changeReviewExecutionId
                    ? changeReviewsRef.current.get(message.changeReviewExecutionId) ?? null
                    : null,
                  verification: null,
                  verificationNote: null,
                  pendingRecovery: Boolean(wpsRecovery) && wpsRecoveryTerminal === null
                }} />
              )}
              {message.clarification && (
                <section className={`clarification-card ${message.clarification.status}`} aria-label="需求澄清">
                  <ClarificationMessageIntro
                    {...message.clarification}
                    activeInComposer={Boolean(
                      clarification &&
                      !clarification.localMapping &&
                      clarification.messageId === message.id &&
                      answeringClarification
                    )}
                    hasLocalMapping={Boolean(clarification?.localMapping)}
                  />
                  {message.clarification.status === "pending" && clarification?.messageId === message.id ? (
                    <>
                      {clarification.localMapping ? (
                        <LocalMappingResolution
                          key={`${message.id}:${clarification.localMappingRevision ?? 0}`}
                          rule={clarification.localMapping.rule}
                          values={clarification.localMapping.values}
                          allowExactMapping={clarification.localMapping.allowExactMapping}
                          reason={clarification.localMapping.reason}
                          blankCount={clarification.localMapping.blankCount}
                          busy={busy || Boolean(pendingPlan)}
                          checkScope={() => checkLocalMappingScope(clarification)}
                          onResolve={(rule) => resolveLocalMapping(rule)}
                          onCancel={cancelClarification}
                        />
                      ) : !answeringClarification ? (
                        <p className="clarification-answer-hint">
                          在输入框上方选择或补充，按右下角「发送回答」提交。
                        </p>
                      ) : null}
                    </>
                  ) : resolvedOrCancelledOutcome(message) ? (
                    <div className="clarification-outcome">
                      {resolvedOrCancelledOutcome(message)}
                    </div>
                  ) : resumableRecord(message) ? (
                    <p className="clarification-outcome" role="status">原任务已保留，等待在输入区继续处理。{TASK_WRITE_STATE_LABEL[resumableRecord(message)!.writeState]}</p>
                  ) : (
                    <div className="clarification-outcome">
                      这张澄清卡已失效，且没有可用的恢复记录；如需继续，请重新发送需求。
                    </div>
                  )}
                </section>
              )}
              {message.planPreview && (
                pendingPlan && pendingPlanMessageId === message.id
                  ? planCard
                  : executedPlan?.messageId === message.id
                    // 执行完成后留住计划摘要：用户仍要能核对"按什么口径改的"。
                    ? executedPlanCard
                    : <div className="wps-plan-outcome" role="status">
                        <strong>{message.planPreview.title}</strong>
                        <span>{planPreviewOutcome(message)}</span>
                      </div>
              )}
              {!message.activityLog && prePlanningPause.entries.filter((entry) => entry.messageId === message.id &&
                entry.conversationId === chatHistory.activeConversationId).map((entry) =>
                <PrePlanningPauseCard key={entry.id} busy={busy} error={entry.error}
                  onContinue={() => void restartEarlyAnalysis(entry.id)}
                  onCancel={() => cancelPausedWpsTask(message)} />)}
              {message.planningPause && (() => {
                /*
                 * 规划暂停卡（CAP-02）。
                 *
                 * 三条纪律落在这张卡上：
                 *  1. 操作区只放 `<button>`，状态文字单独放在一个 role="status" 的
                 *     节点里 —— 与 WPS 结果卡同一条既有约定（状态与操作分离）。
                 *  2. 按钮只在**当前活跃暂停就是这条**时出现；已经过去的暂停卡只留
                 *     状态说明，避免用户点一条早就被取代的任务。
                 *  3. 文案全部来自结构化字段（`pauseType` / `reason` / `actionLabel`），
                 *     不看助手文本、不猜关键词。
                 */
                const active = planningPause?.sourceMessageId === message.id;
                const view = active ? planningPause!.view : null;
                /*
                 * 面板刚重开、还在这条任务的核对中。
                 *
                 * 这段刻意**排在 `active` 之前**：核对没完之前谁也不知道按钮
                 * 该不该画，画出来就是基于过期快照的假按钮。状态文字照旧给
                 * （用户知道这条任务还在），但操作区先不出现。
                 */
                const reloading =
                  planningPauseReload?.checking === true &&
                  planningPauseReload.turnId === message.planningPause!.turnId;
                const continuing = continuingTurnId === message.planningPause!.turnId;
                const reloadBlocked =
                  planningPauseReload?.checking === false &&
                  planningPauseReload.turnId === message.planningPause!.turnId
                    ? planningPauseReload.blockedReason
                    : null;
                return (
                  <PauseDetails active={reloading || continuing} sourceStopped={message.planningPause!.terminalCode === "SOURCE_CHANGED"} resolved={message.planningPause!.resolved && !message.planningPause!.terminalReason}
                    blocked={!!message.planningPause!.terminalReason || message.planningPause!.awaitingStatus === false && !message.planningPause!.canContinue && !message.planningPause!.resolved}>
                  <section
                    className="wps-planning-pause-card"
                    aria-label="规划已暂停"
                  >
                    <div className="wps-planning-pause-status" role="status">
                      {message.text && <p>{message.text}</p>}
                      <strong>
                        {message.planningPause!.resolved ? (message.planningPause!.terminalReason ?? "本段已接续，查看后续结果")
                          : continuing ? "正在继续"
                          : reloading ? "正在核对原任务"
                          : message.planningPause!.awaitingStatus ? "已暂停接收，待核对原任务"
                          : message.planningPause!.awaitingStatus === false && !message.planningPause!.canContinue ? "任务不能继续"
                          : WPS_PLANNING_PAUSE_LABEL[message.planningPause!.pauseType]}
                      </strong>
                      <span>{message.planningPause!.reason}</span>
                    </div>
                    {reloading || continuing ? (
                      <small className="wps-planning-pause-note">
                        {continuing ? "正在接续未完成的步骤…" : "正在核对该任务的真实进度…"}
                      </small>
                    ) : !message.planningPause!.resolved &&
                        (message.planningPause!.awaitingStatus === true || message.planningPause!.canContinue) &&
                        !(planningPauseReload?.turnId === message.planningPause!.turnId &&
                          planningPauseReload.checking === false && planningPauseReload.canRecheck === false) &&
                        !(active && view?.canContinue && view.action === "continue_checkpoint") ? (
                      /*
                       * 「核对任务状态」已经搬到输入框右下角那颗主按钮上（同一个动作
                       * 不再有两个入口）。卡面只留原因与指路 —— 输入框有字时那颗按钮
                       * 发的是新需求，所以这里必须写清"清空输入框后"。
                       */
                      <div className="wps-planning-pause-actions">
                        <small>
                          {reloadBlocked ?? "「核对任务状态」在输入框右下角（输入框为空时显示）：只查询，不自动继续、不写入。"}
                        </small>
                      </div>
                    ) : active && view && view.canContinue && view.action === "continue_checkpoint" ? (
                      <div className="wps-planning-pause-actions">
                        <small>
                          {view.detail}
                          {" "}「{view.actionLabel || "继续分析"}」在输入框右下角（输入框为空时显示）。
                        </small>
                      </div>
                    ) : (
                      <small className="wps-planning-pause-note">
                        {message.planningPause!.resolved ? message.planningPause!.detail : reloadBlocked
                          ? `该任务当前不能继续分析：${reloadBlocked}`
                          : message.planningPause!.awaitingStatus === false && !message.planningPause!.canContinue
                            ? `${message.planningPause!.detail} 如需处理请重新开始任务。`
                          : active && view && !view.canContinue
                            ? `该任务当前不能继续分析：${view.reason}`
                            : "原任务记录仍保留；请先核对状态，不要重复发送原需求。"}
                      </small>
                    )}
                  </section></PauseDetails>
                );
              })()}
              {!message.verification && message.changeReviewExecutionId && (
                <ReviewMarkHistoryAction disabled={running} hint={reviewMarks.historyHint(message.id)}
                  onOpen={() => void reviewMarks.inspectHistory(message.id, message.changeReviewExecutionId!)} />
              )}
              {message.verification && (() => {
                const execId = message.changeReviewExecutionId ?? message.verification.executionId;
                const wpsRevStatus = reviewHistoryStatus(message.changeReviewExecutionId);
                const wpsTone = wpsExecutionCardTone({
                  outcome: normalizeWpsExecutionOutcome(message.verification.outcome),
                  undone: message.verification.status === "undone"
                });
                const wpsReviews = changeReviewsRef.current.get(execId) ?? [];
                const wpsActionTitle =
                  message.verification.actionTitle ??
                  (verifiedPlanForSaveRef.current?.executionId === message.verification.executionId
                    ? formatReadablePlanTitle(verifiedPlanForSaveRef.current.plan).title
                    : null);
                const canSaveWpsTool =
                  message.verification.status !== "undone" &&
                  normalizeWpsExecutionOutcome(message.verification.outcome) === "readback_passed" &&
                  verifiedPlanForSaveRef.current?.executionId === message.verification.executionId;
                const saveWpsToolButton = canSaveWpsTool ? (
                  <button
                    type="button"
                    className="execution-save-tool-button"
                    disabled={busy}
                    onClick={() => openSaveToolDialog(message.verification!.executionId)}
                  >
                    保存为工具
                  </button>
                ) : null;
                const wpsCardState = wpsRecoveryCardStateFor(message.verification);
                return (
                <>
                <ExecutionResultCard
                  reviewStatus={wpsRevStatus}
                  className="wps-verification-card"
                  tone={wpsTone}
                  actionTitle={wpsActionTitle}
                  reviews={wpsReviews}
                  headerAction={
                    <ReviewMarkHistoryAction
                      disabled={running}
                      hint={reviewMarks.historyHint(message.id)}
                      onOpen={() => void reviewMarks.inspectHistory(message.id, execId)}
                    />
                  }
                  title={message.verification.status === "undone"
                      ? "已撤销并恢复"
                      : WPS_EXECUTION_OUTCOME_LABEL[normalizeWpsExecutionOutcome(message.verification.outcome)]}
                  summary={<>
                    {message.verification.actionCount} 个动作 · {message.verification.cellCount}{" "}
                    {WPS_EXECUTION_OUTCOME_DETAIL_SUFFIX[normalizeWpsExecutionOutcome(message.verification.outcome)]}
                  </>}
                >
                  <ExecutionResultDetails
                    open={shouldAutoExpandExecutionReceiptDetails({
                      tone: wpsTone,
                      reviews: wpsReviews,
                      reviewStatus: wpsRevStatus
                    })}
                    auditNote={`${SESSION_RECOVERY_NOTICE_PREFIX}；关闭后不能从此卡片撤销。`}
                  >
                    {wpsReviews.length > 0 &&
                      normalizeWpsExecutionOutcome(message.verification.outcome) !== "readback_passed" && (
                        <ChangeReviewSummaryCard reviews={wpsReviews} />
                      )}
                    <ul>
                      {message.verification.targets.slice(0, 5).map((target, index) => (
                        <li key={`${message.id}-target-${index}`}>
                          {planActionLabel(target.type)} · {target.sheetName}!{target.range}
                        </li>
                      ))}
                    </ul>
                    {message.verification.targets.length > 5 && (
                      <small>另有 {message.verification.targets.length - 5} 个目标，详见执行过程。</small>
                    )}
                  </ExecutionResultDetails>
                  {/*
                    终态摘要：这条执行的恢复记录已经结束（撤销确认 / 放弃 / 收尾），
                    固定区域**不再**显示那张恢复卡 —— 结论、进度与边界说明留在这里，
                    可展开但不占输入区版面。记录与账本、恢复材料一条都没删。
                  */}
                  {wpsRecovery && wpsRecoveryTerminal !== null &&
                    wpsRecovery.operationId === message.verification.executionId && (
                    <RecoveryTerminalRecord className="wps-recovery-record" kind={wpsRecoveryTerminal}
 title={executionRecoveryBadge(wpsRecovery.verdict)} summary={executionRecoveryTerminalSummary(wpsRecovery.verdict)}>
                      <p>{WPS_RECOVERY_DETAIL(wpsRecovery.verdict)}</p>
                      <p>
                        {executionRecoveryProgress(wpsRecovery.verdict, {
                          nextActionIndex: wpsRecovery.state?.nextActionIndex ?? 0,
                          totalActions: wpsRecovery.state?.totalActions ?? message.verification.actionCount
                        })}
                      </p>
                      <p>{executionRecoveryNote(wpsRecovery.verdict)}</p>
                    </RecoveryTerminalRecord>
                  )}
                  {/*
                    撤销与保存工具双按钮统一收口在此行，归属靠 `executionId`。
                  */}
                  <div className={`wps-undo-inline execution-recovery-footer ${wpsCardState}`}>
                    <span>
                      {summaryShowsConfirmed && wpsCardState === "undoable"
                        ? `已确认变更 · ${WPS_RECOVERY_CARD_LABEL.undoable} · 落盘请保存`
                        : WPS_RECOVERY_CARD_LABEL[wpsCardState]}
                    </span>
                    {(wpsCardState === "undoable" || saveWpsToolButton) && (
                      <div className="execution-recovery-actions">
                        {wpsCardState === "undoable" && (
                          <button
                            type="button"
                            aria-label="撤销本次执行"
                            className="secondary-button execution-undo-button"
                            disabled={busy || undoingExecutionId === message.verification!.executionId}
                            onClick={() => void undoExecution(message.verification!.executionId)}
                          >
                            {undoingExecutionId === message.verification!.executionId ? "↶ 正在撤销…" : "↶ 撤销本次执行"}
                          </button>
                        )}
                        {saveWpsToolButton}
                      </div>
                    )}
                  </div>
                </ExecutionResultCard>
                {absorbedPlanMsg && executedPlan?.messageId === absorbedPlanMsg.id && renderExecutedPlanCard(true)}
                {hasOutcomeSummary && (
                  <ProcessResultSummary
                    reviewStatus={reviewHistoryStatus(message.changeReviewExecutionId)}
                    dedupeWithReceiptCard
                    suppressWhileReviewDockOpen={reviewComposerMode && message.id === lastExecutionMessageId && !reviewMarkOnAnotherBook}
                    input={{
                      live: outcomeLive,
                      phase: outcomePhase,
                      reviews: message.changeReviewExecutionId
                        ? changeReviewsRef.current.get(message.changeReviewExecutionId) ?? null
                        : null,
                      verification: null,
                      verificationNote:
                        message.verification.status !== "undone"
                          ? WPS_EXECUTION_OUTCOME_LABEL[normalizeWpsExecutionOutcome(message.verification.outcome)]
                          : null,
                      pendingRecovery: Boolean(wpsRecovery) && wpsRecoveryTerminal === null
                    }}
                  />
                )}
                </>
                );
              })()}
              {!message.verification && message.changeReviewExecutionId && (
                <ChangeReviewSummaryCard
                  reviews={changeReviewsRef.current.get(message.changeReviewExecutionId) ?? []}
                />
              )}
              {message.verification && message.verification.status === "undone" && (
                <ChangeReviewUndoNote
                  summaries={changeReviewSummariesRef.current.get(message.verification.executionId) ?? []}
                />
              )}
              {message.attachmentNames?.length ? (
                <p className="message-text">附件：{message.attachmentNames.join("、")}</p>
              ) : null}
              {/*
                删表结果卡只画在**发起这次删除的那条消息**下面。
                它不是"会话里最新的一张卡"：换会话、换工作簿、刷新都不会改写它的归属。

                位置固定为「执行过程之后」：删表这一轮的执行过程与结果卡同属一条消息，
                卡在时间线之前会让人看到"结果先出、过程后补"。撤销按钮属于这张卡，
                所以它自然也排在过程之后 —— 卡下面不再重复画一遍执行过程。
              */}
              {(() => {
                const checkpoint = worksheetCheckpoint.entryForMessage(
                  message.id,
                  chatHistory.activeConversationId
                );
                if (!checkpoint) return null;
                return (
                  <WorksheetCheckpointCard
                    entry={checkpoint}
                    controller={worksheetCheckpoint}
                    onRestored={async (result, entry) => {
                      await adoptVerifiedRestore(entry.workbookIdentity, result.restoredSheets);
                    }}
                  />
                );
              })()}


            </ConversationMessage>
          </Fragment>
          );
        })}

        {/*
          这里**不再**放撤销卡。它曾经无条件挂在消息流末尾，于是永远出现在
          最新一条回复下面，看起来像"本轮唯一能做的操作" —— 而它其实属于
          上一轮已经完成的写入。恢复点只从「备份与恢复」进入（见上方 tool-drawer），
          那里会标明它属于哪一次执行。
        */}

        {/* 已结束的恢复记录只附在匹配 executionId 的原任务消息中。
            无归属记录仍保留在账本与恢复材料中，不注入新对话。 */}

        {(progress || writeProgress) && !activeActivityMessageId && progressCard}
      </main>
      {/*
        用户往上滚离底部时出现，判据是 `useMessageAutoFollow` 的 `awayFromBottom`
        —— **只看位置**，不要求"期间又来了一次新内容"。旧口径（`hasUnseenProgress`）
        只在"离底 **且** 有新内容"时才亮，于是往上翻历史时什么都不出现。
        字形跟着**本轮是否在跑**走：跑着是三点动效，跑完换成锚。判据用 `busy`
        （进度/写入/目标核对任一在途），与 Excel 端同一个组件、同一套语义。
      */}
      <ConversationNavigation key={chatHistory.activeConversationId} messages={messages} streamRef={messageStreamRef} onNavigate={scrollToMessage} />
      {awayFromBottom && (
        <ScrollToLatestButton running={running} onClick={scrollToLatest} />
      )}
      </div>

      {historyNotice && (
        <div className="storage-write-warning" role="alert">
          <strong>对话历史没能保存到本机</strong>
          <span>{historyNotice}</span>
        </div>
      )}

      {staleCredentials && (
        <div className="stale-credentials-warning" role="alert">
          <strong>这段历史来自旧版本，曾包含凭据</strong>
          <span>
            凭据已在读取时抹掉，界面里不会再显示原文。为避免把它当作正常历史
            续聊，发送仍会被拦下；请点「新对话」开始一段干净的对话，或删掉
            这段历史。
          </span>
        </div>
      )}

      {/*
        数据范围面板的**独立呈现层**：它是外壳的直接子层，不是 `.composer` 的后代。
        这样它既不会被审阅条/输入框挤掉，也不受那一层的 `backdrop-filter`、
        `z-index` 与外壳裁剪牵制；打开时整格铺开，关闭时彻底不留。
      */}
      {scopeOverlay ? <div className="scope-layer">{scopeOverlay}</div> : null}

      <footer className="composer">
        {/*
          常驻待处理事项放在**整个输入容器上方**：默认一行紧凑摘要，可展开看详情。
          通知 / 错误 / 恢复摘要 / 历史执行结果一律住在这里，不进 `.composer-dock`。
        */}
        <ComposerPendingBar items={composerPendingItems}>
          {pendingNodes.map(({ item, node }) => <Fragment key={item.id}>{node}</Fragment>)}
        </ComposerPendingBar>
        <ReviewMarkRecoveryNotice failure={liveMarkFailure.visible || Boolean(reviewMarks.failure)}
          pending={reviewMarks.pending.filter(item => item.operationId !== visibleReviewState.executionId || visibleReviewState.phase !== 'reviewing')}
          busy={running || reviewMarks.checking}
          onClear={liveMarkFailure.visible ? liveMarkFailure.retry : reviewMarks.retry}
          onDismiss={liveMarkFailure.visible ? liveMarkFailure.dismiss : reviewMarks.dismiss}
          onOpen={reviewMarks.openPending} />
        {wpsLookup.notice && <ExecutionLookupNotice key={`${workbookIdentityKey}:${wpsLookup.notice.operationId}`}
          detail={wpsLookup.detail(wpsLookup.notice.operationId)} busy={busy || wpsLookup.checking !== null}
          onDismiss={() => wpsLookup.dismiss(wpsLookup.notice!.operationId)}
          onRecheck={() => void recheckWpsExecutionLookup(wpsLookup.notice!.operationId)} />}
        {visibleReviewState.phase !== 'reviewing' && <WpsNativeRecoveryNotice workbookPath={scopeSource === 'workbook' && workbookIdentityKey
          ? String(wpsReadWorkbook(getWpsApplication())?.FullName ?? '') || null : null} />}
        {/* 固定底部容器：工具栏与输入框是它仅有的两个子节点，紧贴、间距统一。 */}
        <div className="composer-dock">
        <div className="scope-entry-row scope-entry-row-with-new-chat">
          <NewConversationButton disabled={busy} onClick={startNewConversation} />
          <ConversationUtilityButtons disabled={busy} backupCount={undoRecord ? 1 : 0}
            onBackup={() => { const nextOpen = !backupOpen; closeHeaderSurfaces(); setBackupOpen(nextOpen); }} onHistory={() => { closeHeaderSurfaces(); setHistoryOpen(true); }} />
          <div className="scope-entry-target">{scopeDock}</div>
        </div>
        {/*
          与 Excel 端同构：把手放在 `.composer-input-region` 的上内边距里（在输入框
          之外），这样它既不会盖住文本区抢走光标，又能整宽拖动。
          通知与恢复摘要已全部移到上方的 `ComposerPendingBar`。
        */}
        <div className={`composer-input-region ${draggingImage ? "dragging-image" : ""}`}
          onDragEnter={handleDragEnter} onDragOver={handleDragOver}
          onDragLeave={handleDragLeave} onDrop={(event) => { if (!busy) void handleDrop(event); else event.preventDefault(); }}>
          <div className="composer-resize-handle" {...composerResizeHandleProps}>
            <i />
          </div>
          <form
            className={`composer-box${reviewComposerMode ? " is-reviewing" : ""}${answeringClarification ? " is-answering" : ""}${
              wpsRecoveryComposerMode ? " is-recovery" : ""
            }`}
            onSubmit={(event) => {
              event.preventDefault();
              if (
                !taskResumeComposerMode &&
                !reviewComposerMode &&
                (composerPrimary.invoke === "send" ||
                  composerPrimary.invoke === "supplement" ||
                  composerPrimary.invoke === "answer")
              ) {
                void invokeComposerPrimary(composerPrimary.invoke);
              }
            }}
          >
            {sourceAuthorization.task && sourceAuthorization.task.status !== 'deferred' && sourceAuthorization.task.status !== 'running' && !reviewComposerMode && !wpsRecoveryComposerMode ? (
              <SourceAuthorizationComposer task={sourceAuthorization.task} canSelect={sourceAuthorization.canSelect} busy={baseBusy}
                onSelect={() => { const request = sourceAuthorization.picker(); if (request) onSelectSourceScope?.(request); }}
                onDefer={() => { onSelectSourceScope?.(null); sourceAuthorization.defer(); }} />
            ) : taskResumeComposerMode && interruptedClarificationMessage ? (
              <>
                {resumableMessages.length > 1 && <label>选择原任务<select aria-label="选择中断的澄清任务" value={interruptedClarificationMessage.id}
                  onChange={event => setResumeSelection({ conversationId: chatHistory.activeConversationId, messageId: event.target.value })}>
                  {resumableMessages.map(message => <option key={message.id} value={message.id}>{message.clarification!.question}</option>)}
                </select></label>}
                <TaskResumeComposer key={`${chatHistory.activeConversationId}:${interruptedClarificationMessage.id}`}
                  record={resumableRecord(interruptedClarificationMessage)!}
                  reason={interruptedClarificationMessage.clarification!.reason}
                  originalScope={interruptedClarificationMessage.clarification!.scopeLabel}
                  scopeLabel={currentScopeLabel} busy={busy} resuming={resumingTaskMessageId !== null}
                  canPickScope={selectedSheetIndexes.length > 0}
                  missingSheets={(() => { try {
                    const names = authorizeWpsSheets(getWpsApplication(), selectedSheetIndexes).sheets.map(sheet => sheet.name);
                    return (interruptedClarificationMessage.clarification!.authorizedSheetNames ?? []).filter(name => !names.includes(name));
                  } catch { return []; } })()}
                  onPickScope={onOpenScope}
                  localAnswerPending={localMappingResumeRef.current?.pending.messageId === interruptedClarificationMessage.id}
                  onResume={() => resumeInterruptedTask(interruptedClarificationMessage)}
                  onCancel={() => cancelInterruptedTask(interruptedClarificationMessage)} />
              </>
            ) : reviewComposerMode ? (
              <>
                <QueuedSupplementBar
                  queued={queuedSupplement}
                  holdHint={queuedSupplementHoldHint}
                  onEdit={editQueuedSupplement}
                  onWithdraw={withdrawQueuedSupplement}
                />
                {wpsReviewBarNode}
              </>
            ) : wpsRecoveryComposerMode && wpsRecoveryComposer?.mode === "recovery" ? (
              /*
               * **置换**：普通输入整块让给恢复操作区。判据保证走到这里时输入框里
               * 没有草稿（有草稿只退成上面那枚入口），换下去的不是他正在写的东西。
               */
              <RecoveryComposer
                view={wpsRecoveryComposer.view}
                busy={Boolean(wpsRecovery?.checking || wpsRecovery?.acting) || busy}
                acting={null}
                detailsOpen={wpsRecoveryDetailsOpen}
                /*
                 * WPS 有处置端点 ⇒ 「清除恢复提示」照常给，但只在「查看详情」里，
                 * 并且明说它**不等于撤销**（撤销在卡面/消息里，是另一件事）。
                 */
                dismiss={{
                  label: WPS_RECOVERY_ACTION_LABEL.dismiss,
                  hint: "只收起这条恢复提示；已经写入的内容与恢复材料都不动，撤销请用结果卡上的入口。"
                }}
                onPrimary={() => {
                  if (!wpsRecovery) return;
                  void runWpsRecoveryAction(
                    wpsRecoveryComposer.view.action === "reconcile" ? "reconcile" : "resume"
                  );
                }}
                onNewRequest={() => {
                  if (!wpsRecovery) return;
                  setRecoveryComposerChoice({
                    operationId: wpsRecovery.operationId,
                    choice: "composer"
                  });
                }}
                onToggleDetails={() => {
                  if (!wpsRecovery) return;
                  setRecoveryDetailsFor((current) =>
                    current === wpsRecovery.operationId ? null : wpsRecovery.operationId
                  );
                }}
                onDismiss={() => void runWpsRecoveryAction("dismiss")}
                /*
                 * 开发诊断跟着搬进详情：卡被收走之后，它是**唯一**还写着原因码/阶段/
                 * 计数的地方。仍然只在 DEV 下给，只放标量，不放任何单元格内容。
                 */
                diagnostics={
                  import.meta.env.DEV
                    ? <pre>{wpsRecoveryDiagnosticReport()}</pre>
                    : undefined
                }
              />
            ) : (
              <>
        {clarification && !clarification.localMapping && (
          <div className={answeringClarification ? "clarification-answer-region" : "clarification-answer-region is-bypassed"}>
            {answeringClarification ? (
              <>
              <ClarificationComposer
                question={
                  messages.find((message) => message.id === clarification.messageId)
                    ?.clarification?.question ?? ""
                }
                summary={
                  messages.find((message) => message.id === clarification.messageId)
                    ?.clarification?.summary
                }
                reason={
                  messages.find((message) => message.id === clarification.messageId)
                    ?.clarification?.reason
                }
                options={clarification.options.map((option, index) => ({
                  id: String(index), label: option.label, description: option.description,
                  resolution: option.resolution
                }))}
                selected={clarificationSelectedIndex === null ? [] : [String(clarificationSelectedIndex)]}
                multiple={false}
                fields={clarificationFields}
                fieldValues={clarificationFieldDrafts}
                freeText={prompt}
                busy={busy}
                onToggle={(optionId) => { setPrompt(""); toggleClarificationChoice(Number(optionId)); }}
                onFieldChange={setClarificationFieldDrafts}
              />
              </>
            ) : (
              <p className="clarification-answer-hint">
                这道题还没回答；你正在输入的内容会作为**新需求**发送。
              </p>
            )}
            {/*
              显式逃生口：不回答、只想换个需求时用。**不按文字猜**是这里的纪律 ——
              猜错的代价是用户的话被塞成旧问题的答案。
            */}

          </div>
        )}
            <QueuedSupplementBar
              queued={queuedSupplement}
              holdHint={queuedSupplementHoldHint}
              typingWhileRunning={wpsTaskRunning && Boolean(prompt.trim()) && !answeringClarification}
              onEdit={editQueuedSupplement}
              onWithdraw={withdrawQueuedSupplement}
            />
            <textarea
              ref={composerInputRef}
              aria-label="给 Excel Bro 发消息"
              data-clarification-other={answeringClarification ? "true" : undefined}
              value={prompt}
              placeholder={answeringClarification ? "其他" : "描述你想查询、分析或修改的内容…"}
              onChange={(event) => { if (answeringClarification && event.target.value.trim()) setClarificationChoice(null); setPrompt(event.target.value); }}
              /* 组合起止只决定"现在能不能把输入框换掉"（见 `composerComposing`），不参与发送与回车判据。 */
              onCompositionStart={() => setComposerComposing(true)}
              onCompositionEnd={() => setComposerComposing(false)}
              onPaste={(event) => { if (!busy && !answeringClarification) handleImagePaste(event); }}
              onKeyDown={(event) => {
                /*
                 * 输入法组合中的 Enter 是"选定候选词"，不是"发送"。三道判据缺一不可：
                 * `isComposing`（Chromium/Edge 可靠）、React 侧的同一标记、
                 * 以及部分输入法在组词结束那一拍只留的 `keyCode === 229`。
                 */
                if (event.nativeEvent.isComposing ||
                  (event.nativeEvent as unknown as { isComposing?: boolean }).isComposing ||
                  event.nativeEvent.keyCode === 229) return;
                if (event.key === "Escape" && cardPauseButton.canPause) {
                  event.preventDefault();
                  manualStopFlagRef.current = true;
                  pauseCurrentTurn("composer");
                  return;
                }
                if (event.key === "ArrowUp" && !prompt && queuedSupplement) {
                  event.preventDefault();
                  editQueuedSupplement();
                  return;
                }
                if (event.key !== "Enter" || event.shiftKey) return;
                if (
                  composerPrimary.invoke !== "send" &&
                  composerPrimary.invoke !== "supplement" &&
                  composerPrimary.invoke !== "answer"
                ) {
                  return;
                }
                event.preventDefault();
                void invokeComposerPrimary(composerPrimary.invoke);
              }}
            />
            {pendingImages.length > 0 && <div className="composer-attachments">
              {pendingImages.map((image, index) => <figure key={image.id}>
                <img src={image.previewUrl} alt={image.name} />
                <figcaption title={image.name}>{image.name}</figcaption>
                <button type="button" disabled={busy || preparingImages} aria-label={`移除图片 ${image.name}`} onClick={() => removeImage(index)}>×</button>
              </figure>)}
            </div>}
            {preparingImages && <div className="composer-image-error" role="status">正在处理图片…</div>}
            {pendingImages.length > 0 && !selectedModel?.supportsVision &&
              <div className="composer-image-error" role="status">当前模型不支持图片，请切换到支持视觉输入的模型后发送。附件不会自动发送。</div>}
            {imageError && <div className="composer-image-error" role="alert">{imageError}</div>}
            <div className={`composer-toolbar${showComposerAppMenu ? "" : " is-app-menu-hidden"}`}>
              <input ref={imageInputRef} className="image-file-input" type="file"
                aria-label="选择图片附件" accept="image/png,image/jpeg,image/webp" multiple
                onChange={(event) => {
                  const files = Array.from(event.target.files ?? []);
                  event.target.value = "";
                  if (!busy) void addImageFiles(files);
                }} />
              {showComposerAppMenu && <div className="composer-tools-left" hidden={answeringClarification}>
                {composerAppMenu}
              </div>}
              <span hidden={answeringClarification} className="composer-shortcut-hint">{composerHint}</span>
              {answeringClarification && (<button type="button" className="clarification-bypass-toggle" disabled={busy}
              onClick={() => { cancelClarification(); setPrompt(""); setClarificationFieldDrafts({}); }}>
              取消本次任务
            </button>)}
              <div className="composer-tools-right">
              <div
                  className="model-picker"
                  hidden={answeringClarification}
                  onBlur={(event) => {
                    if (!event.currentTarget.contains(event.relatedTarget as Node | null)) {
                      setModelMenuOpen(false);
                    }
                  }}
                >
                  <button
                    className="model-picker-trigger"
                    type="button"
                    disabled={busy}
                    aria-haspopup="menu"
                    aria-expanded={modelMenuOpen}
                    aria-label={modelNotConfigured || modelCatalogFailed ? "添加模型" : "选择或添加模型"}
                    title={selectedModel ? `选择或添加模型 · 当前模型：${selectedModel.label}` : "选择或添加模型"}
                    onClick={() => {
                      const nextOpen = !modelMenuOpen;
                      closeHeaderSurfaces();
                      setModelMenuOpen(nextOpen);
                    }}
                  >
                    <ModelPickerLabel model={selectedModel} />
                  </button>
                  {modelMenuOpen && (
                    <div className="model-menu" role="menu" aria-label="模型">
                      <span className="model-menu-title">选择模型</span>
                      {modelCatalogLoading && (
                        <p className="eb-model-menu-note">正在读取模型配置…</p>
                      )}
                      {modelCatalogFailed && (
                        <p className="eb-model-menu-note">
                          暂时无法取得已保存的模型连接。可先填写模型信息；测试和保存前需启动 Excel Bro 后台。已有配置会在连接恢复后显示。
                        </p>
                      )}
                      {modelNotConfigured && (
                        <p className="eb-model-menu-note">
                          尚未配置模型。添加一个模型连接后，即可通过对话查询和分析表格。
                        </p>
                      )}
                      {models.map((model) => (
                        <button
                          key={model.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={model.id === effectiveModelId}
                          disabled={!agentModelAvailable(model)}
                          title={!agentModelAvailable(model) ? agentModelUnavailableReason(model) : undefined}
                          onClick={() => {
                            if (!isRealModelId(model.id)) return;
                            modelManagement.selectModel(model.id);
                            setModelMenuOpen(false);
                          }}
                        >
                          <i aria-hidden="true" />
                          <span>{model.label}{agentModelAvailable(model) ? "" : `（${agentModelUnavailableReason(model)}）`}</span>
                          {model.id === effectiveModelId && <b aria-hidden="true">✓</b>}
                        </button>
                      ))}
                      <div className="model-menu-actions">
                        <button type="button" role="menuitem" onClick={() => void openModelSettings(false)}>
                          管理模型连接
                        </button>
                        {modelCatalogFailed && (
                          <button
                            type="button"
                            role="menuitem"
                            onClick={() => void refreshModelCatalog()}
                          >
                            重试读取模型配置
                          </button>
                        )}
                      </div>
                    </div>
                  )}
                </div>
              <ComposerPrimaryButton
                className="send-button composer-send-button"
                action={composerPrimary}
                onInvoke={(invoke) => void invokeComposerPrimary(invoke)}
                canStopWhileTyping={cardPauseButton.canPause}
                onStopWhileTyping={() => {
                  manualStopFlagRef.current = true;
                  pauseCurrentTurn("composer");
                }}
                disabled={composerPrimaryBlocked !== null}
                disabledHint={composerPrimaryBlocked ?? undefined}
              />
              </div>
            </div>
            {/*
              暂停请求的阶段**如实**显示，挂在工具条**外面**（工具条是三列网格，
              多一个子元素会被挤到第二行）：本端已停止接收 ≠ 服务端已暂停，
              `acknowledged` 只说明请求被接受，仍要看任务状态。
            */}
            {pauseRequestState && (
              <span
                className="composer-pause-note"
                role="status"
                data-phase={pauseRequestState.phase}
                hidden={
                  pauseRequestState.phase === "local-stopped" ||
                  pauseRequestState.phase === "acknowledged"
                }
              >
                {pauseRequestState.detail}
              </span>
            )}
              </>
            )}
          </form>
        </div>
        </div>{/* /.composer-dock：工具栏与输入框到此为止，中间没有第三个子节点 */}
        {/*
          「开发验收模式」是**诊断**文案：它只对开发者有意义，普通用户看到只会
          困惑"我是不是不该用"。所以它只在开发构建里出现（`import.meta.env.DEV`，
          与探测面板共用同一个开关）。
          「写入为何还没开放」则是用户该知道的真实状态，任何构建下都要说。
        */}
        {(developmentWrite || !canWrite) && (
          <p className="wps-capability-note">
            {developmentWrite && import.meta.env.DEV
              ? "开发验收模式：仅在独立测试工作簿中确认写入与撤销。"
              : `当前仍可查询；写入将在满足条件后开放：${writeStatusReason}`}
          </p>
        )}
        {import.meta.env.DEV && scopeSource === "workbook" && !readonlySourceSelection && (
          import.meta.env.VITE_ENABLE_LEGACY_PROBES === "true"
            ? <WpsInputReadProbe indexes={() => resolveSelectedSheetIndexes?.() ?? selectedSheetIndexes} disabled={busy} />
            : <WpsSelectionProbePanel disabled={busy} />
        )}
        {import.meta.env.VITE_ENABLE_LEGACY_PROBES === "true" && (import.meta.env.DEV || import.meta.env.VITE_ENABLE_RECOVERY_PROBE === "true") && <RecoveryProbeControl identity={(checkpointWorkbookPath ? wpsWorkbookIdentity(checkpointWorkbookPath) : null)} disabled={busy} />}
        {/*
          A1-E1 验收入口：让本工作簿的下一次规划任务的第一条 Python 结果引用在
          "已登记、尚未首次写入"处失效。可见性与文案都来自共享层（Excel 端读同一份），
          本端只负责把 WPS 的宿主名与工作簿身份填进去；失效本身发生在服务端解析引用
          的那一刻，界面无法伪造"已过期"。
        */}
        <ResultRefFaultControl
          visible={import.meta.env.VITE_ENABLE_LEGACY_PROBES === "true" && resultRefFaultVisible(
            import.meta.env.DEV || import.meta.env.VITE_ENABLE_RECOVERY_PROBE === "true"
          )}
          disabled={busy}
          target={resultRefFaultTargetOfPanel}
          load={getResultRefFaultStatus}
          arm={armResultRefFault}
          cancel={cancelResultRefFault}
        />
      </footer>

      {newConversationConfirmOpen && (
        <div className="tool-dialog-backdrop" onMouseDown={() => setNewConversationConfirmOpen(false)}>
          <section
            className="tool-dialog history-delete-dialog"
            role="dialog"
            aria-modal="true"
            aria-labelledby="new-conversation-confirm-title"
            onMouseDown={(event) => event.stopPropagation()}
          >
            <div className="tool-dialog-title-row">
              <strong id="new-conversation-confirm-title">放弃待确认的写入计划？</strong>
              <button type="button" aria-label="关闭" onClick={() => setNewConversationConfirmOpen(false)}>×</button>
            </div>
            <p>当前对话还有一份尚未执行的写入计划。新建对话会放弃这份计划，但不会修改工作簿。</p>
            <div className="tool-dialog-actions">
              <button type="button" onClick={() => setNewConversationConfirmOpen(false)}>继续当前对话</button>
              <button className="danger-button" type="button" onClick={completeNewConversation}>放弃计划并新建</button>
            </div>
          </section>
        </div>
      )}

      {saveToolCandidate && (
        <SaveToolDialog
          toolName={toolName}
          toolDescription={toolDescription}
          eligibility={saveEligibility}
          approveFixedContent={approveFixedContent}
          approveDestructive={approveDestructive}
          onToolNameChange={setToolName}
          onToolDescriptionChange={setToolDescription}
          onApproveFixedContentChange={setApproveFixedContent}
          onApproveDestructiveChange={setApproveDestructive}
          onCancel={cancelSaveTool}
          onConfirm={confirmSaveToolForWps}
          blockedReason={saveToolInvalidationReason()}
          subtitle="验证后可从「我的工具」重复使用"
          note="只保存 WPS 白名单操作，不会保存 API Key，也不会执行系统命令。"
        />
      )}

      {petVisible && !(historyOpen && wpsLookup.history.length) && <PetCompanion busy={busy} onHide={() => setPetVisible(false)} />}
      <WpsModelSettingsPanel
        open={modelSettingsOpen}
        models={models}
        currentModelId={effectiveModelId}
        management={modelManagement}
        onClose={closeModelSettings}
        onAddConnection={() => void openModelSettings(true)}
      />
      <ThemePanel open={themeOpen} onClose={() => setThemeOpen(false)} {...theme} />
      <RuleManager isOpen={ruleManagerOpen} onClose={() => setRuleManagerOpen(false)} />
    </section>
  );
}
