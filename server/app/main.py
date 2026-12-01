from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import re
import sqlite3
import uuid
import time
from collections import deque
from contextlib import asynccontextmanager
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, AsyncIterator

from anyio import CancelScope
from dotenv import load_dotenv
from fastapi import FastAPI, HTTPException, Request, Response
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from pydantic import BaseModel

from .capabilities import capabilities, capability_float, capability_int, capability_int_list
from .capabilities import model_timeout_seconds
from .intent import check_intent, check_message_understanding
from .request_cancellation import until_disconnected
from .folder_workbooks import (
    FolderCatalog,
    FolderExecuteRequest,
    FolderQueryRequest,
    FolderRefreshRequest,
    FolderScanRequest,
    FolderSnapshotRequest,
    create_folder_snapshot,
    cleanup_folder_backups,
    cleanup_folder_task_artifacts,
    delete_folder_backup,
    execute_folder_plan,
    folder_execution_context,
    folder_resume_checkpoint_summary,
    folder_session_root,
    inspect_managed_folder_recovery,
    export_folder_backup,
    list_folder_backups,
    open_folder_backup_directory,
    resume_folder_plan,
    set_folder_backup_pinned,
    query_folder_data,
    refresh_folder,
    restore_managed_folder_backup,
    scan_folder_by_path,
    select_and_scan_folder,
    collect_legacy_folder_backups,
    undo_folder_execution,
)
from .folder_admission import check_folder_admission
from .models import (
    OfficeCopyContinueRequest,
    WpsCopyContinueRequest,
    FolderAdmissionRequest,
    FolderAdmissionResponse,
    AnalysisPlan,
    AnswerResponse,
    AssistantResponse,
    DataToolResult,
    FolderBackupCleanupRequest,
    FolderBackupCleanupResponse,
    FolderBackupDeleteRequest,
    FolderBackupDeleteResponse,
    FolderBackupExportRequest,
    FolderBackupExportResponse,
    FolderBackupOpenRequest,
    FolderBackupOpenResponse,
    FolderBackupPinRequest,
    FolderBackupPinResponse,
    FolderBackupsResponse,
    FolderExecuteResponse,
    FolderExecutionResumeRequest,
    FolderLegacyCollectRequest,
    FolderLegacyCollectResponse,
    FolderManagedRecoveryRequest,
    FolderManagedRecoveryResponse,
    FolderUndoRequest,
    FolderUndoResponse,
    IntentCheckRequest,
    IntentCheckResponse,
    MessageUnderstandingRequest,
    MessageUnderstandingResponse,
    ManagedFolderRecoveryDirectoriesResponse,
    ManagedFolderRecoveryDirectory,
    ModelSettingsResponse,
    ModelCatalogResponse,
    OfficeActionCompleteRequest,
    OfficeActionReconcileRequest,
    OfficeActionStartRequest,
    OfficeExecutionDispositionRequest,
    OfficeExecutionDispositionState,
    OfficeExecutionFinishRequest,
    OfficeExecutionRegisterRequest,
    OfficeExecutionResumeRequest,
    OfficeExecutionReviewRequest,
    OfficeExecutionReviewState,
    OfficeExecutionStateResponse,
    OfficeExecutionSuspendRequest,
    WpsActionCompleteRequest,
    WpsActionReconcileRequest,
    WpsActionStartRequest,
    WpsExecutionDispositionRequest,
    WpsExecutionFinishRequest,
    WpsExecutionRegisterRequest,
    WpsExecutionResumeRequest,
    WpsExecutionStateResponse,
    WpsExecutionSuspendRequest,
    WpsRecoveryActionDescriptor,
    WpsRecoveryDescriptor,
    PendingExecutionCandidate,
    PendingExecutionsResponse,
    ExecutionRecoveryPackage,
    ExecutionRecoveryPackageMaterial,
    ExecutionRecoveryPackageWriteRequest,
    recovery_package_plan_fingerprint,
    PlanRequest,
    PlanningContinuation,
    PlanningContinueRequest,
    PlanningPauseAck,
    PlanningSourceInvalidationRequest,
    PlanningSourceInvalidationResult,
    PlanValidateRequest,
    QueryIncompleteReason,
    QueryTruncation,
    TestModelConnectionResponse,
    TestModelConnectionRequest,
    SetFormulaModelRequest,
    TaskProgressEvent,
    TurnRequest,
    TurnResponse,
    UpdateModelSettingsRequest,
    UpsertModelConnectionRequest,
    WorkbookSnapshot,
)
from .llm import (
    delete_managed_connection,
    draft_model_connection,
    DuplicateModelConnectionError,
    LLMConnectError,
    LLMHTTPStatusError,
    LLMResponseError,
    LLMTimeoutError,
    LLMTransportError,
    LLMUsageLimitError,
    model_catalog,
    model_settings_view,
    model_status,
    ModelConnectionNotFoundError,
    ModelConnectionStoreError,
    ModelNotAvailableError,
    ModelNotConfiguredError,
    resolve_model_config,
    selected_model_config,
    set_formula_model_id,
    test_model_connection,
    upsert_managed_connection,
    update_model_api_key,
)
from .folder_mutex import FolderWriteBusyError
from .task_ledger import (
    ExpiredOperationError,
    FolderOperationLedger,
    FolderOperationRecord,
    ManagedDirectoryRecord,
    OfficeExecutionRecord,
    PlanningTaskRecord,
)
from .excel_agent import AgentBudgetPause
from .planner import create_plan
from .plan_chat import chat_modify_plan
from .rule_generator import (
    GenerateFormulaRequest,
    GenerateFormulaResponse,
    generate_formula,
)
from .turn_state import TurnStateError, turn_registry
from .excel_window_layout import excel_window_layout, WindowLayoutError
from .models import ExcelSavedReviewFormatRequest, ExcelSavedReviewFormat, ExcelReviewLayoutPrepareRequest, ExcelReviewLayoutTicket, ExcelReviewLayoutResult, ExcelReviewLayoutArrangeRequest, ExcelReviewPaneMeasurement, ExcelReviewCopyCloseRequest, ExcelReviewCopyCloseResult, ExcelReviewCopySuspendResult, ExcelReviewCopySelectResult
from .models import (
    BridgeBindingRequest,
    BridgePollResponse,
    BridgePendingCall,
    BridgeReceiptRequest,
    BridgeReceiptResponse,
    BridgeRegisterRequest,
    BridgeRegisterResponse,
    BridgeResultRequest,
    BridgeResultResponse,
    DevResultRefFaultArmRequest,
    DevResultRefFaultStatus,
    DevSourceChangedFaultArmRequest,
    DevSourceChangedFaultStatus,
    HostWriteAuditEntry,
    HostWritesObservation,
    HostWritesRequest,
    HostWritesResponse,
    HostWritesTotals,
    PythonCodeRequest,
    PythonCodeResponse,
)
from .task_bridge import BridgeError, register_bridge_result, task_tool_bridge
from .planning_source_guard import SourceChangedDuringPlanning
from .local_results import local_results
from .python_code_artifacts import python_code_artifacts
from . import dev_result_ref_fault, dev_source_changed_fault, planning_context
from .ledger_privacy import ledger_recovery_descriptor
from . import execution_recovery
from .execution_recovery import (
    RecoveryPackageConflict,
    RecoveryPackageCorrupt,
    RecoveryPackageError,
    RecoveryPackageExpired,
    RecoveryPackageMissing,
    RecoveryPackagePersistenceError,
    RecoveryPackageQuota,
)

load_dotenv("server/.env")
logger = logging.getLogger(__name__)

@asynccontextmanager
async def _app_lifespan(_app: FastAPI):
    try:
        await run_in_threadpool(
            _folder_operation_ledger.compact_terminal_operations,
            capability_int("taskRecovery", "operationRetentionDays"),
        )
    except Exception:
        logger.exception("启动时无法压缩已过期的文件夹任务记录")
    try:
        await run_in_threadpool(_scan_registered_work_directories)
    except Exception:
        logger.exception("启动时无法扫描已登记工作目录的恢复元数据")
    yield


app = FastAPI(
    title="Excel Bro Local Service",
    version="0.1.0",
    description="Local planning and analysis service for the Excel Bro add-in.",
    lifespan=_app_lifespan,
)

_EXCEL_DEV_PORT = capability_int("devServers", "excelPort")
WPS_DEV_PORT_CANDIDATES = capability_int_list("devServers", "wpsPortCandidates")
if _EXCEL_DEV_PORT in WPS_DEV_PORT_CANDIDATES:
    # 同一个回环端口被两端同时声明 ⇒ 先起的一方占住端口，另一方只能启动失败或漂移。
    # 这是配置错误，不是运行期可以"看着办"的情况：直接拒绝启动。
    raise RuntimeError(
        "开发端口冲突：devServers.wpsPortCandidates 不能包含 devServers.excelPort"
    )

# Excel 任务窗格是 https://localhost:3000（Vite 严格端口），WPS 开发页是
# http://127.0.0.1:<候选端口>。两组都必须是**精确**回环来源：既不做通配，
# 也不因"同机"就放行别的端口 —— 来源是"谁在调用"的身份，不是可达性开关。
EXCEL_ORIGINS = [
    f"https://localhost:{_EXCEL_DEV_PORT}",
    f"https://127.0.0.1:{_EXCEL_DEV_PORT}",
    f"http://localhost:{_EXCEL_DEV_PORT}",
    f"http://127.0.0.1:{_EXCEL_DEV_PORT}",
]
# WPS 端口的**唯一**来源是 config/capabilities.json 的 devServers.wpsPortCandidates：
# 启动器（scripts/start_wps_dev.mjs）从同一份配置里按声明顺序挑一个真正能绑定的端口，
# 所以"登记地址 / Vite 实际监听 / 后端允许来源"三者天然同源。改端口只改配置一处。
WPS_DEV_ORIGINS = [
    f"http://{host}:{port}"
    for port in WPS_DEV_PORT_CANDIDATES
    for host in ("localhost", "127.0.0.1")
]

ALLOWED_ORIGINS = [*EXCEL_ORIGINS, *WPS_DEV_ORIGINS]

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=["DELETE", "GET", "POST", "PUT"],
    allow_headers=["Content-Type"],
)

# Deliberately separate from /plan: volatile authorized rows may only reach a
# local service and are never included in the model/history/checkpoint DTOs.
from .python_data_api import create_python_data_router
app.include_router(create_python_data_router(ALLOWED_ORIGINS))

from .worksheet_checkpoint_api import create_worksheet_checkpoint_router
app.include_router(create_worksheet_checkpoint_router(ALLOWED_ORIGINS))

from .wps_native_session_api import create_wps_native_session_router
app.include_router(create_wps_native_session_router(WPS_DEV_ORIGINS))



def _review_layout_origin(request: Request) -> str:
    # This desktop action is narrower than the general planning API: localhost
    # only, explicit Excel task-pane Origin, no no-Origin CLI / folder / WPS use.
    origin = request.headers.get("origin", "")
    if (not request.client or request.client.host not in {"127.0.0.1", "::1"}
        or request.url.hostname not in {"127.0.0.1", "localhost", "::1"}
        or origin not in EXCEL_ORIGINS
        or request.headers.get("content-type", "").split(";", 1)[0].strip().lower() != "application/json"):
        raise HTTPException(403, detail={"code": "LAYOUT_FORBIDDEN", "message": "仅允许本机 Excel 任务窗格请求窗口排列。", "retryable": False})
    return origin


from .excel_review_strip_api import create_review_strip_router
app.include_router(create_review_strip_router(excel_window_layout, _review_layout_origin))


@app.post("/api/office/review-layout/prepare", response_model=ExcelReviewLayoutTicket)
async def prepare_excel_review_layout(payload: ExcelReviewLayoutPrepareRequest, request: Request):
    origin = _review_layout_origin(request)
    try:
        token = await run_in_threadpool(excel_window_layout.prepare, payload, origin)
        return ExcelReviewLayoutTicket(token=token, layoutVersion=3)
    except Exception as exc:
        code = exc.code if isinstance(exc, WindowLayoutError) else "LAYOUT_UNAVAILABLE"
        raise HTTPException(409, detail={"code": code, "message": "无法确认原表窗口；请先激活原表，或手动并排查看。", "retryable": False}) from None


@app.post("/api/office/review-layout/measure", response_model=ExcelReviewPaneMeasurement)
async def measure_excel_review_pane(payload: ExcelReviewLayoutPrepareRequest, request: Request):
    _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.measure, payload)
    except Exception as exc:
        code = exc.code if isinstance(exc, WindowLayoutError) else "LAYOUT_UNAVAILABLE"
        raise HTTPException(409, detail={"code": code, "message": "无法确认本次审阅窗口宽度，请手动调整 AI 分隔线。", "retryable": False}) from None


@app.post('/api/office/review-layout/source-format', response_model=ExcelSavedReviewFormat)
@app.post('/api/office/review-layout/live-format', response_model=ExcelSavedReviewFormat)
async def saved_excel_review_format(payload: ExcelSavedReviewFormatRequest, request: Request):
    _review_layout_origin(request)
    try:
        if request.url.path.endswith('/live-format'):
            return await run_in_threadpool(excel_window_layout.saved_review_format, payload, live=True)
        return await run_in_threadpool(excel_window_layout.saved_review_format, payload)
    except Exception as exc:
        code = exc.code if isinstance(exc, WindowLayoutError) else 'FORMAT_UNAVAILABLE'
        from .excel_review_format_diagnostic import safe_format_diagnostic
        diagnostic = safe_format_diagnostic(exc, str(uuid.uuid4())).model_dump()
        # Do not use logger.exception: COM/OSError strings can contain paths/data.
        logger.warning('excel_saved_format_refused code=%s diagnostic=%s', code,
                       json.dumps(diagnostic, ensure_ascii=True, separators=(',', ':')))
        raise HTTPException(409, detail={'code': code, 'message': '执行前保存格式未核实。',
                                        'retryable': False, 'diagnostic': diagnostic}) from None


@app.post("/api/office/review-layout/arrange", response_model=ExcelReviewLayoutResult)
async def arrange_excel_review_layout(payload: ExcelReviewLayoutArrangeRequest, request: Request):
    origin = _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.arrange, payload.token, origin)
    except Exception as exc:
        code = exc.code if isinstance(exc, WindowLayoutError) else "LAYOUT_UNAVAILABLE"
        raise HTTPException(409, detail={"code": code, "message": "自动窗口排列未完成；请手动并排查看。原表未因此写入。", "retryable": False}) from None




@app.post("/api/office/review-layout/suspend", response_model=ExcelReviewCopySuspendResult, response_model_exclude_none=True)
async def suspend_excel_review_copy(payload: ExcelReviewLayoutPrepareRequest, request: Request):
    _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.view_copy, payload, "suspend")
    except Exception as exc:
        from .excel_review_layout_diagnostic import SUSPEND_CODES, safe_layout_diagnostic
        code = exc.code if isinstance(exc, WindowLayoutError) and exc.code in SUSPEND_CODES else 'LAYOUT_SUSPEND_UNAVAILABLE'
        diagnostic = safe_layout_diagnostic(exc, str(uuid.uuid4())).model_dump()
        logger.warning('excel_review_suspend_refused code=%s diagnostic=%s', code, json.dumps(diagnostic))
        raise HTTPException(409, detail={'code': code, 'message': '未能收起比对窗口，副本仍保留。',
                                        'diagnostic': diagnostic}) from None


@app.post("/api/office/review-layout/select-sheet", response_model=ExcelReviewCopySelectResult, response_model_exclude_none=True)
async def select_excel_review_copy_sheet(payload: ExcelReviewLayoutPrepareRequest, request: Request):
    _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.select_copy_sheet, payload)
    except Exception as exc:
        from .excel_review_layout_diagnostic import CODES, safe_layout_diagnostic
        code = exc.code if isinstance(exc, WindowLayoutError) and exc.code in CODES else 'LAYOUT_SELECT_UNAVAILABLE'
        diagnostic = safe_layout_diagnostic(exc, str(uuid.uuid4())).model_dump()
        logger.warning('excel_review_select_refused code=%s diagnostic=%s', code,
                       json.dumps(diagnostic, ensure_ascii=True, separators=(',', ':')))
        raise HTTPException(409, detail={'code': code, 'message': '未能核实对应子表或视野，副本仍保留。',
                                        'diagnostic': diagnostic}) from None


@app.post("/api/office/review-layout/resume", response_model=ExcelReviewLayoutResult)
async def resume_excel_review_copy(payload: ExcelReviewLayoutPrepareRequest, request: Request):
    _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.view_copy, payload, "resume")
    except Exception:
        raise HTTPException(409, detail={"code": "LAYOUT_RESUME_UNAVAILABLE", "message": "未能重新排列已有副本，请核对窗口。"}) from None


@app.post("/api/office/review-layout/close", response_model=ExcelReviewCopyCloseResult)
async def close_excel_review_copy(payload: ExcelReviewCopyCloseRequest, request: Request):
    """Ask the host to close this review's copy. Never reports on the original's write.

    A transport-level failure degrades to ``failed`` (manual close), never to an
    error that the pane could read as "the writeback failed".
    """
    _review_layout_origin(request)
    try:
        return await run_in_threadpool(excel_window_layout.close_copy, payload)
    except Exception:
        return ExcelReviewCopyCloseResult(status="failed", layoutVersion=4, copyClosed=False)


def _bridge_local_guard(request: Request) -> None:
    """任务工具桥只允许本机加载项访问。

    比一般规划接口更窄：必须是回环客户端、回环 Host、显式 JSON；浏览器
    来源必须命中 Origin 白名单（两端任务窗格都在白名单内），无 Origin 的
    本机脚本沿用「不是浏览器跨站面」的既有放行口径。桥承载的是本地查询
    请求与值回执，绝不能因 CORS 或可猜 taskId 而放行。
    """
    origin = request.headers.get("origin")
    # 无体方法（GET/HEAD）根本没有 JSON 声明可言：对它们也要求 content-type，
    # 端点就会永远 403 —— 那会让"查一下入口状态"这件事做不到。只放松这一条，
    # 回环与来源判据一字未动。
    bodyless = request.method in {"GET", "HEAD"}
    if (
        not request.client
        or request.client.host not in {"127.0.0.1", "::1"}
        or request.url.hostname not in {"127.0.0.1", "localhost", "::1"}
        or (origin is not None and origin not in ALLOWED_ORIGINS)
        or (
            not bodyless
            and request.headers.get("content-type", "").split(";", 1)[0].strip().lower()
            != "application/json"
        )
    ):
        raise HTTPException(
            403,
            detail={
                "code": "BRIDGE_FORBIDDEN",
                "message": "仅允许本机加载项访问任务工具桥。",
                "retryable": False,
            },
        )


@app.post("/api/sdk/tool-bridge/poll", response_model=BridgePollResponse)
async def sdk_tool_bridge_poll(payload: BridgeBindingRequest, request: Request):
    _bridge_local_guard(request)
    session = task_tool_bridge.session(payload.taskId)
    if session is None or session.cancel_reason is not None or not session.binding.matches(
        host_id=payload.hostId,
        workbook_name=payload.workbookName,
        workbook_identity=payload.workbookIdentity,
    ):
        return BridgePollResponse(calls=[], generation=session.generation if session else 0)
    calls = [BridgePendingCall(**call) for call in session.pending_calls]
    return BridgePollResponse(calls=calls, generation=session.generation)


@app.post("/api/sdk/tool-bridge/receipt", response_model=BridgeReceiptResponse)
async def sdk_tool_bridge_receipt(payload: BridgeReceiptRequest, request: Request):
    _bridge_local_guard(request)
    session = task_tool_bridge.session(payload.taskId)
    if session is None:
        return BridgeReceiptResponse(status="rejected", code="late")
    try:
        outcome = session.deliver(
            operation_id=payload.operationId,
            request_fingerprint=payload.requestFingerprint,
            host_id=payload.hostId,
            workbook_name=payload.workbookName,
            workbook_identity=payload.workbookIdentity,
            source_fingerprint=payload.sourceFingerprint,
            result=payload.receipt.result,
            error_code=payload.receipt.errorCode,
            datasets=payload.receipt.datasets,
        )
    except BridgeError as error:
        return BridgeReceiptResponse(status="rejected", code=error.code)
    return BridgeReceiptResponse(status=outcome["status"])


@app.post("/api/sdk/tool-bridge/register", response_model=BridgeRegisterResponse)
async def sdk_tool_bridge_register(payload: BridgeRegisterRequest, request: Request):
    """登记本机已算好的结果。

    与 ``result`` 端点不同，登记是**轮内**动作：必须存在**活跃且归属一致**的
    会话。只凭可猜的 ``taskId`` 不能替别人登记值。
    """
    _bridge_local_guard(request)
    session = task_tool_bridge.session(payload.taskId)
    if (
        session is None
        or session.cancel_reason is not None
        or not session.binding.matches(
            host_id=payload.hostId,
            workbook_name=payload.workbookName,
            workbook_identity=payload.workbookIdentity,
        )
    ):
        raise HTTPException(
            403,
            detail={
                "code": "BRIDGE_NOT_OWNED",
                "message": "本次任务没有活跃且归属一致的会话，不能登记本地结果。",
                "retryable": False,
            },
        )
    try:
        handle = register_bridge_result(
            payload.taskId, payload.result, payload.sourceFingerprint
        )
    except BridgeError as error:
        raise HTTPException(
            409,
            detail={
                "code": "BRIDGE_NOT_OWNED",
                "message": "本次任务没有生效的授权，不能登记本地结果。",
                "retryable": False,
            },
        ) from error
    except ValueError as error:
        raise HTTPException(
            422,
            detail={
                "code": "BRIDGE_RESULT_INVALID",
                "message": "本地结果未通过校验，请检查结果大小与取值类型。",
                "retryable": False,
            },
        ) from error
    item = local_results.resolve(payload.taskId, handle)
    assert item is not None
    return BridgeRegisterResponse(
        resultRef=item.handle,
        structure={
            "headers": list(item.headers),
            "rowCount": item.row_count,
            "columnCount": item.column_count,
            "complete": bool(item.complete),
        },
    )


@app.post("/api/sdk/tool-bridge/result", response_model=BridgeResultResponse)
async def sdk_tool_bridge_result(payload: BridgeResultRequest, request: Request):
    """按引用取回结果值（本地结果卡的渲染路径）。

    **跨轮读取**：此时会话可能已经关闭，因此校验的是**授权归属**（claim）
    而不是活跃会话；授权变化 / 换簿 / 同名不同工作簿一律拒绝。
    """
    _bridge_local_guard(request)
    item = local_results.resolve_owned(
        payload.taskId,
        payload.resultRef,
        host_id=payload.hostId,
        workbook_name=payload.workbookName,
        workbook_identity=payload.workbookIdentity,
    )
    if item is None:
        raise HTTPException(
            404,
            detail={
                "code": "BRIDGE_RESULT_UNAVAILABLE",
                "message": "本地结果不存在或已过期，请重新查询。",
                "retryable": False,
            },
        )
    response = JSONResponse(
        content=BridgeResultResponse(
            resultRef=item.handle,
            title=item.title,
            headers=list(item.headers),
            rows=[list(row) for row in item.rows],
            sourceSheets=list(item.source_sheets),
            warnings=list(item.warnings),
            complete=bool(item.complete),
            incomplete=[
                QueryIncompleteReason.model_validate(reason)
                for reason in item.incomplete
            ],
            truncated=bool(item.truncated),
            truncation=(
                QueryTruncation.model_validate(item.truncation)
                if item.truncation is not None
                else None
            ),
            calculation=item.calculation,
            scannedRows=item.scanned_rows,
        ).model_dump(mode="json")
    )
    response.headers["Cache-Control"] = "no-store"
    return response


_DEV_FAULT_UNAVAILABLE = "DEV_FAULT_UNAVAILABLE"


def _require_result_ref_fault() -> None:
    """开发验收入口的唯一开关。默认关闭时端点表现为**不存在**。"""
    if not dev_result_ref_fault.enabled():
        raise service_error(
            404,
            _DEV_FAULT_UNAVAILABLE,
            "当前服务没有开启结果引用过期验收入口。",
            retryable=False,
        )


@app.post("/api/dev/result-ref-fault/arm", response_model=DevResultRefFaultStatus)
async def dev_result_ref_fault_arm(
    payload: DevResultRefFaultArmRequest, request: Request
):
    """显式启用一次：该工作簿的下一次规划任务的第一个 Python 结果引用将失效。

    请求里**没有**任务与引用字段（``extra="forbid"``）—— 绑定由服务端在
    "任务真正开始"和"结果真正登记"两处可信路径上完成，模型无从指定别的对象。
    """
    _bridge_local_guard(request)
    _require_result_ref_fault()
    try:
        return DevResultRefFaultStatus(**dev_result_ref_fault.arm(
            host_id=payload.hostId,
            workbook_name=payload.workbookName,
            workbook_identity=payload.workbookIdentity,
        ))
    except dev_result_ref_fault.FaultDisabled as error:
        raise service_error(
            409, "DEV_FAULT_NOT_ARMED", str(error), retryable=False
        ) from error


@app.post("/api/dev/result-ref-fault/cancel", response_model=DevResultRefFaultStatus)
async def dev_result_ref_fault_cancel(request: Request):
    _bridge_local_guard(request)
    _require_result_ref_fault()
    return DevResultRefFaultStatus(**dev_result_ref_fault.cancel())


@app.get("/api/dev/result-ref-fault", response_model=DevResultRefFaultStatus)
async def dev_result_ref_fault_status(request: Request):
    _bridge_local_guard(request)
    _require_result_ref_fault()
    return DevResultRefFaultStatus(**dev_result_ref_fault.status())


def _require_source_changed_fault() -> None:
    """开发验收入口的唯一开关。默认关闭时端点表现为**不存在**。"""
    if not dev_source_changed_fault.enabled():
        raise service_error(
            404,
            _DEV_FAULT_UNAVAILABLE,
            "当前服务没有开启来源变化验收入口。",
            retryable=False,
        )


@app.post(
    "/api/dev/source-changed-fault/arm", response_model=DevSourceChangedFaultStatus
)
async def dev_source_changed_fault_arm(
    payload: DevSourceChangedFaultArmRequest, request: Request
):
    """显式启用一次并绑定到**这一本**工作簿。

    请求里没有任务字段（``extra="forbid"``）：注入发生在桥的 ``request`` 里，
    归属由服务端在开桥那一刻按 taskId 绑定，模型无从指定别的任务。
    """
    _bridge_local_guard(request)
    _require_source_changed_fault()
    try:
        return DevSourceChangedFaultStatus(**dev_source_changed_fault.arm(
            host_id=payload.hostId,
            workbook_name=payload.workbookName,
            workbook_identity=payload.workbookIdentity,
        ))
    except dev_source_changed_fault.FaultDisabled as error:
        raise service_error(
            409, "DEV_FAULT_NOT_ARMED", str(error), retryable=False
        ) from error


@app.post(
    "/api/dev/source-changed-fault/cancel", response_model=DevSourceChangedFaultStatus
)
async def dev_source_changed_fault_cancel(request: Request):
    _bridge_local_guard(request)
    _require_source_changed_fault()
    return DevSourceChangedFaultStatus(**dev_source_changed_fault.cancel())


@app.get(
    "/api/dev/source-changed-fault", response_model=DevSourceChangedFaultStatus
)
async def dev_source_changed_fault_status(request: Request):
    _bridge_local_guard(request)
    _require_source_changed_fault()
    return DevSourceChangedFaultStatus(**dev_source_changed_fault.status())


@app.post("/api/sdk/python-code", response_model=PythonCodeResponse)
async def sdk_python_code(payload: PythonCodeRequest, request: Request):
    """按 ``codeId`` 取回本次任务生成过的 Python 代码正文。

    为什么单独一个端点：代码正文进事件就会随 ``planning_task_events`` 落进
    SQLite，而仓库的硬边界是"生成的代码不进入持久化现场"。因此事件只带
    ``codeId`` / 阶段 / 版本 / 字符数，正文留在进程内登记表里，由界面在使用时
    按需取回。这也是"重连后能如实显示正文未保留"的依据——取不回就照实说。

    取回失败一律 404 且不区分原因：登记表过期、被容量淘汰、任务对不上都在
    这里塌成"没有这段代码"，避免端点被当成跨任务探测工具。
    """
    _bridge_local_guard(request)
    item = python_code_artifacts.get(payload.codeId, task_id=payload.taskId)
    if item is None:
        raise HTTPException(
            404,
            detail={
                "code": "PYTHON_CODE_UNAVAILABLE",
                "message": "这段代码没有被保留，请以当前回复中的进度为准。",
                "retryable": False,
            },
        )
    response = JSONResponse(
        content=PythonCodeResponse(
            codeId=item.code_id,
            attemptId=item.attempt_id,
            code=item.code,
            chars=len(item.code),
        ).model_dump(mode="json")
    )
    response.headers["Cache-Control"] = "no-store"
    return response


@app.middleware("http")
async def guard_state_changing_origins(request: Request, call_next):
    """拦截跨站静默调用。

    本地 API 无鉴权，任何本机进程都能直接调用；CORS 只限制浏览器「读取」
    响应，并不阻止「发出」请求。恶意网页可用简单请求让服务改配置、删连接、
    弹文件夹对话框等。浏览器发起的跨源请求必定带 Origin，这里对状态变更
    方法校验 Origin 白名单；不带 Origin 的（curl、本机脚本、安装器健康检查）
    放行——它们不是浏览器跨站攻击面。
    """
    if request.method in {"POST", "PUT", "DELETE"}:
        origin = request.headers.get("origin")
        if origin is not None and origin not in ALLOWED_ORIGINS:
            return JSONResponse(
                status_code=403,
                content={
                    "detail": {
                        "code": "FORBIDDEN_ORIGIN",
                        "message": "请求来源不被允许",
                        "retryable": False,
                    }
                },
            )
    return await call_next(request)

@app.middleware("http")
async def allow_private_network_preflight(request: Request, call_next):
    """回应 Private Network Access 预检。

    任务窗格是 https://localhost:3000，本地服务是 http://127.0.0.1:8765，
    属于「安全上下文访问私有网络」。新版 Chromium/WebView2 会在预检里带
    Access-Control-Request-Private-Network，缺少对应的响应头就直接拦掉请求，
    并把失败报成「No 'Access-Control-Allow-Origin' header」——极具误导性，
    实际请求根本没发出去。

    PNA 的目的正是阻止公网页面访问本机服务，所以这里只对 Origin 白名单回应，
    不能无条件放开：不在白名单的来源拿不到这个头，保留原有防护。
    """
    response = await call_next(request)
    if (
        request.method == "OPTIONS"
        and request.headers.get("access-control-request-private-network") == "true"
        and request.headers.get("origin") in ALLOWED_ORIGINS
    ):
        response.headers["Access-Control-Allow-Private-Network"] = "true"
    return response


_diagnostic_events: deque[dict[str, object]] = deque(maxlen=500)


@app.middleware("http")
async def record_request_metrics(request, call_next):
    started = time.perf_counter()
    try:
        response = await call_next(request)
    except Exception as error:
        # 未捕获异常必须也进诊断日志。以前只在 call_next 正常返回后记录，500
        # 请求因此对 /api/diagnostics 完全隐形；而未捕获异常的响应又不带 CORS
        # 头，浏览器只会报「No Access-Control-Allow-Origin」+ Failed to fetch。
        # 两者叠加的结果是真正的错误在前后端都看不见，只能去翻 uvicorn 终端。
        _diagnostic_events.append(
            {
                "timestamp": datetime.now().astimezone().isoformat(),
                "method": request.method,
                "path": request.url.path,
                "status": 500,
                "durationMs": round((time.perf_counter() - started) * 1000, 2),
                "error": f"{type(error).__name__}: {error}"[:300],
            }
        )
        raise
    duration_ms = round((time.perf_counter() - started) * 1000, 2)
    response.headers["X-Excel-Bro-Duration-Ms"] = str(duration_ms)
    _diagnostic_events.append(
        {
            "timestamp": datetime.now().astimezone().isoformat(),
            "method": request.method,
            "path": request.url.path,
            "status": response.status_code,
            "durationMs": duration_ms,
        }
    )
    return response


@app.get("/api/diagnostics")
async def diagnostics() -> dict[str, object]:
    return {
        "generatedAt": datetime.now().astimezone().isoformat(),
        "events": list(_diagnostic_events),
    }


def service_error(
    status_code: int,
    code: str,
    message: str,
    *,
    retryable: bool,
) -> HTTPException:
    return HTTPException(
        status_code=status_code,
        detail={
            "code": code,
            "message": message,
            "retryable": retryable,
        },
    )


def _map_turn_error(error: Exception) -> tuple[int, str, str, bool]:
    """Map planning/model exceptions to (status, code, message, retryable).

    JSON 端点 raise service_error 用它，流式端点把它序列化成流内 error 事件，
    确保两条路径的错误语义完全一致。返回 None 表示不是可识别的轮次错误。
    """
    from .llm.errors import MODEL_USAGE_MESSAGES

    if isinstance(error, LLMUsageLimitError):
        return (502, error.code, str(error), False)
    if isinstance(error, SourceChangedDuringPlanning):
        # 409：现场与本次任务的前提冲突（来源已经不是规划时那一版）。
        # `retryable=False` 是这句话的一部分：原样重试只会再撞一次同一份新数据，
        # 必须**按最新数据重新发起**才是正确动作。
        return (409, error.code, str(error), False)
    if isinstance(error, LLMHTTPStatusError) and error.usage_code:
        return (502, error.usage_code, MODEL_USAGE_MESSAGES[error.usage_code], False)
    if isinstance(error, LLMTimeoutError):
        return (504, "MODEL_TIMEOUT", "模型响应超时，可以重试当前对话轮次。", True)
    if isinstance(error, LLMConnectError):
        return (
            502,
            "MODEL_UNREACHABLE",
            "无法连接模型服务，请检查网络和 AI_BASE_URL。",
            True,
        )
    if isinstance(error, LLMHTTPStatusError):
        status = error.status_code
        if status == 429:
            # Quota failures were classified above. Do not claim a retry count:
            # the compatible client and SDK have different retry policies.
            return (
                503,
                "MODEL_OVERLOADED",
                "模型服务当前繁忙或触发临时限流，请稍候再重试。",
                True,
            )
        if status >= 500:
            return (
                502,
                "MODEL_HTTP_ERROR",
                "模型服务暂时不可用（服务端错误），请稍候重试。",
                True,
            )
        # 401/402/403/404 等可行动的状态码由 LLMHTTPStatusError 自己给中文提示。
        return (502, "MODEL_HTTP_ERROR", str(error), False)
    if isinstance(error, (LLMTransportError, LLMResponseError)):
        return (502, "MODEL_CONNECTION_ERROR", str(error), True)
    if isinstance(error, TurnStateError):
        return (409, error.code, str(error), False)
    if isinstance(error, ModelNotConfiguredError):
        return (409, "MODEL_NOT_CONFIGURED", str(error), False)
    if isinstance(error, ModelNotAvailableError):
        return (409, "MODEL_NOT_AVAILABLE", str(error), False)
    if isinstance(error, ValueError):
        return (422, "INVALID_REQUEST", str(error), False)
    raise error


@app.get("/health")
async def health() -> dict[str, str | bool | None]:
    try:
        return {
            "status": "ok",
            **model_status(),
        }
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error


@app.get("/api/models", response_model=ModelCatalogResponse)
async def models() -> dict[str, object]:
    try:
        return model_catalog()
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error


@app.get("/api/settings/model", response_model=ModelSettingsResponse)
async def get_model_settings() -> ModelSettingsResponse:
    try:
        return ModelSettingsResponse.model_validate(model_settings_view())
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error


@app.put("/api/settings/model", response_model=ModelSettingsResponse)
async def save_model_settings(
    request: UpdateModelSettingsRequest,
) -> ModelSettingsResponse:
    try:
        return ModelSettingsResponse.model_validate(
            await run_in_threadpool(update_model_api_key, request.apiKey)
        )
    except OSError as error:
        raise service_error(
            500,
            "MODEL_SETTINGS_WRITE_FAILED",
            "无法保存 API Key，请检查本地配置文件是否可写。",
            retryable=False,
        ) from error


@app.post(
    "/api/settings/model/connections",
    response_model=ModelSettingsResponse,
)
async def save_model_connection(
    request: UpsertModelConnectionRequest,
) -> ModelSettingsResponse:
    try:
        result = await run_in_threadpool(
            upsert_managed_connection,
            connection_id=request.id,
            label=request.label,
            base_url=request.baseUrl,
            model=request.modelId,
            api_key=request.apiKey,
            clear_api_key=request.clearApiKey,
            supports_vision=request.supportsVision,
            protocol=request.protocol,
        )
        return ModelSettingsResponse.model_validate(result)
    except ModelConnectionNotFoundError as error:
        raise service_error(
            404,
            "MODEL_CONNECTION_NOT_FOUND",
            str(error),
            retryable=False,
        ) from error
    except DuplicateModelConnectionError as error:
        raise service_error(
            409,
            "MODEL_CONNECTION_DUPLICATE",
            str(error),
            retryable=False,
        ) from error
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error
    except OSError as error:
        raise service_error(
            500,
            "MODEL_SETTINGS_WRITE_FAILED",
            "无法保存模型连接，请检查本地配置目录是否可写。",
            retryable=False,
        ) from error


@app.put(
    "/api/settings/model/formula",
    response_model=ModelSettingsResponse,
)
async def save_formula_model(
    request: SetFormulaModelRequest,
) -> ModelSettingsResponse:
    """设置 /function 公式专用模型（空串=跟随全局选择）。"""
    try:
        result = await run_in_threadpool(set_formula_model_id, request.modelId)
        return ModelSettingsResponse.model_validate(result)
    except ValueError as error:
        raise service_error(
            400,
            "FORMULA_MODEL_INVALID",
            str(error),
            retryable=False,
        ) from error
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error
    except OSError as error:
        raise service_error(
            500,
            "MODEL_SETTINGS_WRITE_FAILED",
            "无法保存公式模型选择，请检查本地配置目录是否可写。",
            retryable=False,
        ) from error


@app.post(
    "/api/settings/model/connections/test",
    response_model=TestModelConnectionResponse,
)
async def check_model_connection(
    request: TestModelConnectionRequest,
) -> TestModelConnectionResponse:
    try:
        connection = draft_model_connection(
            connection_id=request.id,
            base_url=request.baseUrl,
            model=request.modelId,
            api_key=request.apiKey,
            clear_api_key=request.clearApiKey,
            supports_vision=request.supportsVision,
            protocol=request.protocol,
        )
        await test_model_connection(connection)
        return TestModelConnectionResponse(ok=True, message="连接测试通过，模型已正常回复。")
    except ModelNotAvailableError as error:
        raise service_error(400, "MODEL_CONNECTION_INCOMPATIBLE", str(error), retryable=False) from error
    except ModelConnectionNotFoundError as error:
        raise service_error(
            404,
            "MODEL_CONNECTION_NOT_FOUND",
            str(error),
            retryable=False,
        ) from error
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error
    except LLMTimeoutError as error:
        raise service_error(
            504,
            "MODEL_CONNECTION_TEST_TIMEOUT",
            "测试连接超时，请检查服务地址或稍后重试。",
            retryable=True,
        ) from error
    except LLMConnectError as error:
        raise service_error(
            502,
            "MODEL_CONNECTION_TEST_UNREACHABLE",
            "无法连接模型服务，请检查服务地址和网络。",
            retryable=True,
        ) from error
    except LLMHTTPStatusError as error:
        if error.usage_code:
            status, code, message, retryable = _map_turn_error(error)
            raise service_error(status, code, message, retryable=retryable) from error
        message = (
            "模型服务拒绝了测试请求，请检查 API Key、模型 ID 和服务地址。"
        )
        raise service_error(
            502,
            "MODEL_CONNECTION_TEST_REJECTED",
            f"{message}（HTTP {error.status_code}）",
            retryable=error.retryable,
        ) from error
    except (LLMResponseError, LLMTransportError) as error:
        if isinstance(error, LLMUsageLimitError):
            status, code, message, retryable = _map_turn_error(error)
            raise service_error(status, code, message, retryable=retryable) from error
        raise service_error(
            502,
            "MODEL_CONNECTION_TEST_FAILED",
            str(error),
            retryable=True,
        ) from error


@app.delete(
    "/api/settings/model/connections/{connection_id}",
    response_model=ModelSettingsResponse,
)
async def remove_model_connection(
    connection_id: str,
) -> ModelSettingsResponse:
    try:
        result = await run_in_threadpool(
            delete_managed_connection,
            connection_id,
        )
        return ModelSettingsResponse.model_validate(result)
    except ModelConnectionNotFoundError as error:
        raise service_error(
            404,
            "MODEL_CONNECTION_NOT_FOUND",
            str(error),
            retryable=False,
        ) from error
    except ModelConnectionStoreError as error:
        raise service_error(
            500,
            "MODEL_CONNECTION_STORE_INVALID",
            str(error),
            retryable=False,
        ) from error
    except OSError as error:
        raise service_error(
            500,
            "MODEL_SETTINGS_WRITE_FAILED",
            "无法删除模型连接，请检查本地配置目录是否可写。",
            retryable=False,
        ) from error


@app.get("/api/capabilities")
async def get_capabilities() -> dict[str, object]:
    return capabilities()


def _respect_read_only_goal(request: PlanRequest, response: AssistantResponse) -> AssistantResponse:
    if request.planningGoal == "read_only" and response.kind in ("plan", "local_plan_rule"):
        summary = response.plan.summary if response.kind == "plan" else response.summary
        return AnswerResponse(message=f"{summary[:3600]}\n\n本轮按只读请求处理，工作簿未写入。".strip(),
                              provider=response.provider)
    return response


@app.post("/api/turn", response_model=TurnResponse)
async def turn(request: TurnRequest, http_request: Request = None) -> TurnResponse:
    turn_id = request.turnId or f"turn-{uuid.uuid4().hex}"
    try:
        if isinstance(request, IntentCheckRequest):
            turn_registry.ensure_decision_allowed(turn_id)
            response = await until_disconnected(check_intent(
                request,
                config=resolve_model_config(request.modelId),
            ), http_request)
            turn_registry.record_decision(turn_id, response)
        else:
            state = turn_registry.touch(turn_id)
            if state.planning_goal is not None:
                request = request.model_copy(update={"planningGoal": state.planning_goal})
            async with state.completion_lock:
                cached = turn_registry.cached_completion(turn_id, request)
                if cached is not None:
                    return _respect_read_only_goal(request, cached).model_copy(update={"turnId": turn_id})
                response = await create_plan(
                    request, tool_cache=state.tool_cache
                )
                response = _respect_read_only_goal(request, response)
                turn_registry.record_completion(turn_id, request, response)
        return response.model_copy(update={"turnId": turn_id})
    except (
        LLMTimeoutError,
        LLMConnectError,
        LLMHTTPStatusError,
        LLMTransportError,
        LLMResponseError,
        ModelNotConfiguredError,
        ModelNotAvailableError,
        TurnStateError,
        SourceChangedDuringPlanning,
        ValueError,
    ) as error:
        status, code, message, retryable = _map_turn_error(error)
        raise service_error(status, code, message, retryable=retryable) from error


def _sse_frame(event: str, data: dict[str, Any]) -> str:
    return f"event: {event}\ndata: {json.dumps(data, ensure_ascii=False)}\n\n"


def _withhold_python_code(event: dict[str, Any]) -> dict[str, Any]:
    """把代码正文与实时思考流正文从**要落盘的那份**事件里摘掉，只留身份与状态。

    代码与模型思考过程都不进持久化现场（只在实时 SSE 期间供当前连接展示，不作为
    恢复契约或已验证事实）。账本里只留状态与字符规模，重连/恢复轮次按
    `codeRetained` / `textRetained` 如实呈现。
    """
    result = event
    code = result.get("pythonCode")
    if isinstance(code, dict):
        stripped_code = {
            key: value
            for key, value in code.items()
            if key not in ("code", "delta")
        }
        stripped_code["codeRetained"] = False
        result = {**result, "pythonCode": stripped_code}
    thinking = result.get("thinking")
    if isinstance(thinking, dict):
        stripped_thinking = {
            key: value
            for key, value in thinking.items()
            if key not in ("text", "delta")
        }
        stripped_thinking["textRetained"] = False
        result = {**result, "thinking": stripped_thinking}
    return result


def _log_task_progress(event: TaskProgressEvent) -> None:
    logger.info(
        "task_progress operation_id=%s execution_id=%s sequence=%s "
        "step_id=%s phase=%s status=%s tool=%s action=%s",
        event.operationId,
        event.executionId or "-",
        event.sequence,
        event.stepId,
        event.phase,
        event.status,
        event.toolName or "-",
        event.actionType or "-",
    )


@dataclass
class _FolderOperationState:
    request_fingerprint: str
    created_at: float
    condition: asyncio.Condition = field(default_factory=asyncio.Condition)
    events: list[dict[str, Any]] = field(default_factory=list)
    sequence: int = 0
    status: str = "running"
    result: dict[str, Any] | None = None
    error: dict[str, Any] | None = None
    task: asyncio.Task[None] | None = None


_folder_operations: dict[str, _FolderOperationState] = {}
_folder_operations_lock = asyncio.Lock()
_folder_operation_ledger = FolderOperationLedger()
_active_planning_tasks: set[str] = set()
_planning_task_handles: dict[str, asyncio.Task[AssistantResponse]] = {}
_planning_stop_requests: set[str] = set()
_active_planning_tasks_lock = asyncio.Lock()
_MANUAL_PLANNING_PAUSE_REASON = "已暂停本轮规划，当前进度已保存。"


def _scan_registered_work_directories() -> list[ManagedDirectoryRecord]:
    scanned: list[ManagedDirectoryRecord] = []
    for registered in _folder_operation_ledger.managed_directories():
        path = Path(registered.path)
        try:
            inspection = inspect_managed_folder_recovery(path)
        except (OSError, ValueError) as error:
            status = "unavailable" if not path.exists() else "unsafe"
            scanned.append(
                _folder_operation_ledger.record_directory_scan(
                    registered.directory_id,
                    status=status,
                    recovery_count=registered.recovery_count,
                    attention_count=max(registered.attention_count, 1),
                    operation_count=registered.operation_count,
                    error=str(error),
                )
            )
            continue
        scanned.append(
            _folder_operation_ledger.record_directory_scan(
                registered.directory_id,
                status="active",
                recovery_count=int(inspection["recoveryCount"]),
                attention_count=int(inspection["attentionCount"]),
                operation_count=int(inspection["operationCount"]),
                error=(
                    "；".join(str(item) for item in inspection["warnings"])[:2000]
                    if inspection["warnings"]
                    else None
                ),
            )
        )
    return scanned


def _register_work_directory(folder_path: str) -> ManagedDirectoryRecord:
    return _folder_operation_ledger.register_directory(
        folder_path,
        max_entries=capability_int("taskRecovery", "maxRegisteredDirectories"),
    )


def _managed_directory_view(
    record: ManagedDirectoryRecord,
) -> ManagedFolderRecoveryDirectory:
    return ManagedFolderRecoveryDirectory(
        directoryId=record.directory_id,
        folderName=Path(record.path).name or record.path,
        folderPath=record.path,
        status=record.status,
        recoveryCount=record.recovery_count,
        attentionCount=record.attention_count,
        operationCount=record.operation_count,
        lastScannedAt=(
            datetime.fromtimestamp(record.last_scanned_at).astimezone().isoformat()
            if record.last_scanned_at is not None
            else None
        ),
        statusReason=record.last_error,
    )


def _folder_state_from_record(record: FolderOperationRecord) -> _FolderOperationState:
    return _FolderOperationState(
        request_fingerprint=record.request_fingerprint,
        created_at=record.created_at,
        events=_folder_operation_ledger.events(record.operation_id),
        sequence=record.last_sequence,
        status=record.status,
        result=record.result,
        error=record.error,
    )


def _task_state_error(error: Exception) -> HTTPException:
    logger.exception("持久任务记录不可用")
    code = getattr(error, "sqlite_errorcode", 0)
    if isinstance(error, sqlite3.DatabaseError) and isinstance(code, int) and (code & 255) in (
        sqlite3.SQLITE_CORRUPT, sqlite3.SQLITE_NOTADB
    ):
        return service_error(503, "TASK_STATE_CORRUPT",
            "本地任务数据库损坏，无法登记或读取规划任务。请先备份并修复任务数据库，再核对任务状态。",
            retryable=False)
    return service_error(
        503,
        "TASK_STATE_UNAVAILABLE",
        "无法安全保存或读取任务状态，已停止执行以避免重复写入。",
        retryable=False,
    )


def _folder_request_fingerprint(request: FolderExecuteRequest) -> str:
    payload = request.model_dump(
        mode="json", exclude={"operationId", "afterSequence"}
    )
    encoded = json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _folder_stream_error(error: Exception) -> dict[str, Any]:
    return {
        "status": 422,
        "code": "FOLDER_EXECUTION_ERROR",
        "message": str(error),
        "retryable": True,
    }


async def _record_folder_progress(
    operation_id: str,
    state: _FolderOperationState,
    event: dict[str, object],
) -> None:
    next_sequence = state.sequence + 1
    payload = {
        "schemaVersion": 1,
        "operationId": operation_id,
        "sequence": next_sequence,
        "phase": event.get("phase", "executing"),
        "stepId": event.get("stepId", f"folder-{next_sequence}"),
        "status": event.get("status", "progress"),
        "title": event.get("title", "正在执行文件夹操作"),
        "summary": event.get("summary"),
        "detail": event.get("detail"),
        "current": event.get("current"),
        "total": event.get("total"),
        "unit": event.get("unit"),
        "actionIndex": event.get("actionIndex"),
        "actionCount": event.get("actionCount"),
        "actionType": event.get("actionType"),
        "toolName": event.get("toolName"),
        "facts": event.get("facts"),
        "target": event.get("target"),
        "trace": event.get("trace"),
        "executionId": event.get("executionId"),
        "timestamp": datetime.now().astimezone().isoformat(),
    }
    validated_event = TaskProgressEvent.model_validate(payload)
    _log_task_progress(validated_event)
    validated = validated_event.model_dump(mode="json")
    execution_id = event.get("executionId")
    _folder_operation_ledger.append_event(
        operation_id,
        next_sequence,
        _withhold_python_code(validated),
        execution_id=execution_id if isinstance(execution_id, str) else None,
    )
    async with state.condition:
        state.sequence = next_sequence
        state.events.append(validated)
        state.condition.notify_all()


async def _run_folder_operation(
    operation_id: str,
    state: _FolderOperationState,
    request: FolderExecuteRequest,
) -> None:
    loop = asyncio.get_running_loop()

    # 当前正在进行的那个步骤。异常中止时必须给它一个真实终态：以前只发一条
    # 新的 ``folder.failed``，被打断的步骤（``folder.action.2`` 之类）永远停在
    # "进行中"，界面上只能靠"出现了失败卡"去猜它没做成。
    # 有终态的事件会把它清空 —— 步骤之间出错时不能把**已完成**的步骤改判成失败。
    in_flight: dict[str, object] = {"stepId": None, "title": ""}
    terminal_statuses = {"completed", "warning", "failed", "cancelled"}

    def on_progress(event: dict[str, object]) -> None:
        step_id = event.get("stepId")
        if isinstance(step_id, str) and step_id:
            if event.get("status") in terminal_statuses:
                if in_flight.get("stepId") == step_id:
                    in_flight["stepId"] = None
                    in_flight["title"] = ""
            else:
                in_flight["stepId"] = step_id
                in_flight["title"] = str(event.get("title") or "")
        future = asyncio.run_coroutine_threadsafe(
            _record_folder_progress(operation_id, state, event), loop
        )
        future.result(timeout=10)

    def on_checkpoint(checkpoint: dict[str, object]) -> None:
        _folder_operation_ledger.commit_checkpoint(
            operation_id,
            kind=str(checkpoint.get("kind") or "folder_publish"),
            payload=checkpoint,
        )

    try:
        checkpoint_supported = (
            len(request.plan.actions) == 1
            and request.plan.actions[0].type == "splitGroupAggregate"
        )
        if checkpoint_supported:
            result = await run_in_threadpool(
                execute_folder_plan, request, on_progress, on_checkpoint
            )
        else:
            result = await run_in_threadpool(execute_folder_plan, request, on_progress)
    except Exception as error:
        expected_error = isinstance(error, (OSError, ValueError, RuntimeError))
        if not expected_error:
            logger.exception(
                "文件夹执行出现未预期异常 operation_id=%s", operation_id
            )
        public_message = (
            str(error)
            if expected_error
            else "文件夹执行发生未预期错误，请查看诊断日志。"
        )
        # 先给被打断的那一步收尾，再报整体失败：顺序反了会让人以为"整体失败了
        # 但每一步都还在跑"。
        try:
            interrupted = in_flight.get("stepId")
            if isinstance(interrupted, str) and interrupted:
                await _record_folder_progress(
                    operation_id,
                    state,
                    {
                        "phase": "executing",
                        "stepId": interrupted,
                        "status": "failed",
                        "title": "这一步没有完成",
                        "summary": public_message[:1000],
                    },
                )
        except Exception:
            logger.exception(
                "文件夹执行失败后无法保存中断步骤 operation_id=%s", operation_id
            )
        try:
            await _record_folder_progress(
                operation_id,
                state,
                {
                    "phase": "executing",
                    "stepId": "folder.failed",
                    "status": "failed",
                    "title": "文件夹操作执行失败",
                    "summary": public_message[:1000],
                },
            )
        except Exception:
            logger.exception(
                "文件夹执行失败后无法持久保存进度 operation_id=%s", operation_id
            )
        error_payload = {
            "status": 409 if expected_error else 500,
            "code": (
                "FOLDER_EXECUTION_REQUIRES_RECONCILIATION"
                if expected_error
                else "INTERNAL_ERROR"
            ),
            "message": (
                f"{public_message} 为避免重复写入，请先核对任务状态。"
                if expected_error
                else public_message
            ),
            "retryable": False,
        }
        try:
            _folder_operation_ledger.finish(
                operation_id,
                status="needs_reconciliation",
                error=error_payload,
            )
        except Exception:
            logger.exception(
                "文件夹执行失败后无法持久提交状态 operation_id=%s", operation_id
            )
        async with state.condition:
            state.error = error_payload
            state.status = "needs_reconciliation"
            state.condition.notify_all()
        return

    result_payload = result.model_dump(mode="json")
    execution_id = result_payload.get("executionId")
    undo = result_payload.get("undo")
    undo_id = undo.get("undoId") if isinstance(undo, dict) else None
    try:
        _folder_operation_ledger.finish(
            operation_id,
            status="completed",
            result=result_payload,
            execution_id=execution_id if isinstance(execution_id, str) else None,
            undo_id=undo_id if isinstance(undo_id, str) else None,
        )
    except Exception:
        logger.exception(
            "文件夹写入完成但无法持久提交完成状态 operation_id=%s", operation_id
        )
        persisted: FolderOperationRecord | None = None
        try:
            persisted = _folder_operation_ledger.get(operation_id)
        except Exception:
            logger.exception(
                "文件夹写入完成后无法复核持久状态 operation_id=%s", operation_id
            )
        if persisted is not None and persisted.status == "completed":
            async with state.condition:
                state.result = persisted.result or result_payload
                state.status = "completed"
                state.condition.notify_all()
            return
        error_payload = {
            "status": 503,
            "code": "TASK_STATE_UNAVAILABLE",
            "message": "文件可能已经写入，但完成状态未能安全保存。请先核对任务，系统不会自动重试。",
            "retryable": False,
        }
        try:
            _folder_operation_ledger.finish(
                operation_id,
                status="needs_reconciliation",
                error=error_payload,
            )
        except Exception:
            logger.exception(
                "无法把状态提交失败的文件夹任务标记为待核对 operation_id=%s",
                operation_id,
            )
        async with state.condition:
            state.error = error_payload
            state.status = "needs_reconciliation"
            state.condition.notify_all()
        return

    try:
        await run_in_threadpool(
            cleanup_folder_task_artifacts,
            folder_session_root(request.sessionId),
            operation_id,
        )
    except Exception:
        logger.warning(
            "已完成任务的暂存产物仍待清理 operation_id=%s",
            operation_id,
            exc_info=True,
        )

    async with state.condition:
        state.result = result_payload
        state.status = "completed"
        state.condition.notify_all()


async def _run_folder_resume(
    operation_id: str,
    state: _FolderOperationState,
    record: FolderOperationRecord,
    checkpoint_payload: dict[str, Any],
) -> None:
    loop = asyncio.get_running_loop()

    # 同 ``_run_folder_operation``：断点续跑被打断时，正在进行的步骤也要有终态。
    in_flight: dict[str, object] = {"stepId": None, "title": ""}
    terminal_statuses = {"completed", "warning", "failed", "cancelled"}

    def on_progress(event: dict[str, object]) -> None:
        step_id = event.get("stepId")
        if isinstance(step_id, str) and step_id:
            if event.get("status") in terminal_statuses:
                if in_flight.get("stepId") == step_id:
                    in_flight["stepId"] = None
                    in_flight["title"] = ""
            else:
                in_flight["stepId"] = step_id
                in_flight["title"] = str(event.get("title") or "")
        future = asyncio.run_coroutine_threadsafe(
            _record_folder_progress(operation_id, state, event), loop
        )
        future.result(timeout=10)

    def on_checkpoint(checkpoint: dict[str, object]) -> None:
        _folder_operation_ledger.commit_checkpoint(
            operation_id,
            kind=str(checkpoint.get("kind") or "folder_publish"),
            payload=checkpoint,
        )

    try:
        if record.authorization is None:
            raise ValueError("任务缺少原授权现场，不能续跑")
        result = await run_in_threadpool(
            resume_folder_plan,
            operation_id,
            record.authorization,
            checkpoint_payload,
            on_progress,
            on_checkpoint,
        )
        result_payload = result.model_dump(mode="json")
        undo = result_payload.get("undo")
        undo_id = undo.get("undoId") if isinstance(undo, dict) else None
        _folder_operation_ledger.finish(
            operation_id,
            status="completed",
            result=result_payload,
            execution_id=result.executionId,
            undo_id=undo_id if isinstance(undo_id, str) else None,
        )
    except Exception as error:
        expected_error = isinstance(error, (OSError, ValueError, RuntimeError))
        if not expected_error:
            logger.exception("断点续跑出现未预期异常 operation_id=%s", operation_id)
        message = str(error) if expected_error else "断点续跑发生未预期错误，请查看诊断日志。"
        try:
            interrupted = in_flight.get("stepId")
            if isinstance(interrupted, str) and interrupted:
                await _record_folder_progress(
                    operation_id,
                    state,
                    {
                        "phase": "saving",
                        "stepId": interrupted,
                        "status": "failed",
                        "title": "这一步没有完成",
                        "summary": message[:1000],
                    },
                )
        except Exception:
            logger.exception(
                "断点续跑失败后无法保存中断步骤 operation_id=%s", operation_id
            )
        try:
            await _record_folder_progress(
                operation_id,
                state,
                {
                    "phase": "saving",
                    "stepId": "folder.resume.failed",
                    "status": "failed",
                    "title": "断点续跑已安全停止",
                    "summary": message[:1000],
                },
            )
        except Exception:
            logger.exception("断点续跑失败后无法保存进度 operation_id=%s", operation_id)
        error_payload = {
            "status": 409 if expected_error else 500,
            "code": "FOLDER_RESUME_CONFLICT" if expected_error else "INTERNAL_ERROR",
            "message": message,
            "retryable": False,
        }
        try:
            _folder_operation_ledger.finish(
                operation_id, status="needs_reconciliation", error=error_payload
            )
        except Exception:
            logger.exception("断点续跑失败后无法提交状态 operation_id=%s", operation_id)
        async with state.condition:
            state.error = error_payload
            state.status = "needs_reconciliation"
            state.condition.notify_all()
        return


    try:
        if record.authorization is not None and isinstance(
            record.authorization.get("root"), str
        ):
            await run_in_threadpool(
                cleanup_folder_task_artifacts,
                str(record.authorization["root"]),
                operation_id,
            )
    except Exception:
        logger.warning(
            "已完成续跑任务的暂存产物仍待清理 operation_id=%s",
            operation_id,
            exc_info=True,
        )

    async with state.condition:
        state.result = result_payload
        state.error = None
        state.status = "completed"
        state.condition.notify_all()


def _prune_folder_operations(now: float) -> None:
    ttl = capability_int("progress", "folderOperationTtlSeconds")
    expired = [
        operation_id
        for operation_id, state in _folder_operations.items()
        if state.status != "running" and now - state.created_at > ttl
    ]
    for operation_id in expired:
        _folder_operations.pop(operation_id, None)


def _planning_request_fingerprint(request: PlanRequest) -> str:
    encoded = request.model_dump_json(
        exclude={"turnId"}, exclude_none=True
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


_OFFICE_RECOVERABLE_ACTION_TYPES = {
    "writeValues",
    "writeFormulas",
    "setFill",
    "setFont",
    "setNumberFormat",
    # 只改格式的三个动作：端上 `recoverableActionRange` 与 `captureRangeFormat`
    # 都已覆盖，`classifyOfficeActionState` 也补齐了它们的判定。之前漏在这里，
    # 表现是"能执行、能撤销，但重启后拒绝登记断点"。
    # `autofit` 仍不在名单：结果由宿主按内容计算，没有确定性期望值可比对。
    "setBorders",
    "setAlignment",
    "resizeRange",
}

# WPS 开放的写入动作（写值与公式 + 三个格式动作）。
#
# 与 `config/capabilities.json` 的 `wpsWrite.allowedActions` **必须同改** ——
# 端上还有一道 `assertAllowedAction`，两边不一致时服务端放行的计划会在客户端被拒；
# 反过来，服务端放宽到端上没接通的动作（曾经把 setFill / setNumberFormat /
# setBorders / autofit 也列在这里）会让"能登记"读起来像"能执行"。漂移由
# `server/tests/test_wps_execution_api.py::test_wps_action_whitelist_matches_capabilities` 钉住。
_WPS_RECOVERABLE_ACTION_TYPES = {
    "writeValues", "sortRange",
    "writeFormulas",
    "clearRange",
    "setFont",
    "setAlignment",
    "resizeRange",
    "setFill", "setNumberFormat", "setBorders",
}

# 恢复描述里**可以带来源值证据**的动作类型。
#
# 与 `apps/wps-addin/src/wpsPlanExecutor.ts` 的 `isResumableValueAction` 是同一条
# 判据的两端：`writeFormulas` 的恢复点结构与 `writeValues` 同构（行×列矩阵），差别
# 只在"矩阵里装的是公式文本"；写后身份按**公式文本**算，不按计算值。
#
# 为什么单独一份而不是复用上面那张表：上面回答的是"这个动作能不能跨重启续跑"，
# 这里回答的是"这个动作的续跑要不要来源值证据"。格式动作能续跑，但它的恢复点是
# **属性快照**，语义上没有"来源值"，所以不在这一份里。
#
# 端上产出 `resumeContext` 而这里不认识，症状是**整份公式计划登记不了**：
# 2026-11-01 真机三条 `writeFormulas` 被"不支持该动作组合"一句拒掉，看不出分支。
# 漂移由 `server/tests/test_wps_formula_resume.py::test_resume_source_action_types_match_the_ts_criterion`
# 钉住（TS 侧唯一出处 `isResumableValueAction`）。
_WPS_RESUME_SOURCE_ACTION_TYPES = {"writeValues", "writeFormulas"}

# 每个格式动作**可以声明**的属性名。
#
# 与 `apps/wps-addin/src/wpsFormatCapability.ts` 的已实现恢复属性白名单同口径：
# `underline`（哨兵误用布尔）/ `columnWidth`（量化漂移）
# 尚未实现可恢复执行，因此**不在**这里 —— 模型若带了它们，执行器在预览阶段就拒绝整份
# 计划；这份表是服务端一侧的第二道闸，防止有人绕过端上投影直接登记。
_WPS_FORMAT_ACTION_PROPERTIES: dict[str, frozenset[str]] = {
    "setFont": frozenset({"bold", "italic", "name", "size", "color"}),
    "setAlignment": frozenset({"horizontalAlignment", "verticalAlignment", "wrapText"}),
    "resizeRange": frozenset({"rowHeight"}),
    "setFill": frozenset({"fillColor", "fillPattern"}),
    "setNumberFormat": frozenset({"numberFormat"}),
    "setBorders": frozenset({"borderTop", "borderBottom", "borderLeft", "borderRight"}),
}


def _office_request_fingerprint(request: OfficeExecutionRegisterRequest) -> str:
    excluded = {"operationId", "confirmed"}
    if not request.reviewOnly:
        excluded.add("reviewOnly")  # Preserve fingerprints for existing resumable records.
    payload = request.model_dump(mode="json", exclude=excluded)
    encoded = json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _validate_office_recovery_plan(request: OfficeExecutionRegisterRequest) -> None:
    authorized = {name.casefold() for name in request.authorizedSheetNames}
    if request.reviewOnly and (
        not request.plan.actions or any(action.type != "writeValues" for action in request.plan.actions)
        or request.plan.localResultRef or request.plan.calculatedResultEvidence
        or request.allowedExternalFiles or not request.plan.targetWorksheetEvidence
        or not request.plan.pendingTargetEvidence
    ):
        raise service_error(422, "OFFICE_REVIEW_ONLY_PLAN_INVALID", "仅审阅登记需要原计划的固定值及完整的写前目标绑定。", retryable=False)
    # 读写重叠看的是**实际来源依赖**（端上的确定性读取/工具执行记录），不是指纹
    # 覆盖范围：指纹范围取的是本次授权范围，含写入目标，拿它判重叠会把所有正常
    # 计划都拒掉。没有"本机读过谁"的可信记账时退回指纹范围 —— 也就是既有的保守
    # 拒绝条件：依赖不确定时宁可说"不支持断点恢复"，不猜。
    if request.plan.calculatedResultEvidence:
        for source in request.plan.calculatedResultEvidence.sources:
            if source.readEvidence and source.readEvidence.workbookIdentity != request.workbookIdentity:
                raise service_error(422,"OFFICE_RECOVERY_SOURCE_IDENTITY","整表输入与登记工作簿身份不一致。",retryable=False)
    dependency = request.plan.sourceDependencySheets
    source_sheets = {
        name.casefold()
        for name in (dependency if dependency else request.plan.sourceFingerprintSheets)
    }
    # 可信记账不许越过本次授权：端上读表时本来只能读授权范围，越界说明记账与授权
    # 对不上（或有人伪造），而伪造的依赖可以把真实重叠藏起来。宁可拒绝登记。
    for dependency_sheet in dependency:
        if dependency_sheet.casefold() not in authorized:
            raise service_error(
                403,
                "OFFICE_RECOVERY_SCOPE_MISMATCH",
                f"计划声明的实际来源依赖「{dependency_sheet}」不在本次授权范围内。",
                retryable=False,
            )
    # 公式来源证据必须带口径：指纹是"某几张表在某个时刻的值"，没有表集合就只是
    # 一串哈希。反过来（有依赖表没指纹）在这里不拒 —— 那可能是"公式不读任何来源"
    # （`=1+1`）或是端上本来就没登记，两种情况都由端上判据说得更准；
    # 服务端不复述公式文本扫描（那是 core 的判据，写第二份必然漂移）。
    if request.plan.sourceDependencyFingerprint and not dependency:
        raise service_error(
            422,
            "OFFICE_RECOVERY_SOURCE_EVIDENCE_INCOMPLETE",
            "计划带了公式来源指纹但没有记录它覆盖哪些来源表，无法核对来源；不登记断点恢复。",
            retryable=False,
        )
    for index, action in enumerate(request.plan.actions):
        if action.type not in _OFFICE_RECOVERABLE_ACTION_TYPES:
            raise service_error(
                422,
                "OFFICE_RECOVERY_UNSUPPORTED_ACTION",
                f"第 {index + 1} 步 {action.type} 暂不支持跨重启自动续跑。该计划仍可按普通模式执行，但不会声称能够断点恢复。",
                retryable=False,
            )
        if action.sheet.casefold() not in authorized:
            raise service_error(
                403,
                "OFFICE_RECOVERY_SCOPE_MISMATCH",
                f"第 {index + 1} 步目标工作表「{action.sheet}」不在本次授权范围内。",
                retryable=False,
            )
        if not request.reviewOnly and action.sheet.casefold() in source_sheets:
            raise service_error(
                422,
                "OFFICE_RECOVERY_SOURCE_TARGET_OVERLAP",
                f"第 {index + 1} 步会修改来源工作表，暂不能安全区分任务自身修改与恢复期间的外部修改。",
                retryable=False,
            )
        if action.type == "writeFormulas" and action.formulaR1C1:
            raise service_error(
                422,
                "OFFICE_RECOVERY_UNSUPPORTED_ACTION",
                "R1C1 铺满公式暂不支持跨重启效果核对。",
                retryable=False,
            )


def _office_state_payload(
    record: OfficeExecutionRecord, *, include_owner: bool = False
) -> OfficeExecutionStateResponse:
    authorized = record.authorization.get("authorizedSheetNames", [])
    review_only = record.authorization.get("reviewOnly") is True
    return OfficeExecutionStateResponse(
        reviewOnly=review_only,
        taskOrigin=record.authorization.get("taskOrigin"),
        taskId=record.task_id,
        parentOperationId=record.parent_operation_id,
        successorOperationId=record.successor_operation_id,
        operationId=record.operation_id,
        status=record.status,
        revision=record.revision,
        workbookIdentity=record.workbook_identity,
        plan=AnalysisPlan.model_validate(record.plan),
        authorizedSheetNames=[str(value) for value in authorized],
        allowedExternalFiles=[
            str(value) for value in record.authorization.get("allowedExternalFiles", [])
        ],
        nextActionIndex=record.next_action_index,
        inFlightActionIndex=record.in_flight_action_index,
        beforeSnapshot=record.before_snapshot,
        checkpoint=record.checkpoint,
        result=record.result,
        error=record.error,
        canResume=not review_only and not record.successor_operation_id and record.status in {"running", "failed", "needs_reconciliation"},
        requiresReconciliation=not review_only and record.in_flight_action_index is not None,
        ownerToken=(record.owner_token or None) if include_owner else None,
        # 处置留痕只读投影（2026-10-31）：重开窗格要靠它判断"这次执行的撤销入口是不是
        # 已经被用掉了"。以前接口不回这两列，界面只能凭"账本还没完成"重建入口 ——
        # 用户撤销过之后又收到一次同样的按钮，点了也只会被写后指纹挡下。
        disposition=OfficeExecutionDispositionState(
            undoneAt=record.undone_at, abandonedAt=record.abandoned_at
        ),
        review=_review_state_payload(record),
    )


def _review_state_payload(record: OfficeExecutionRecord) -> OfficeExecutionReviewState:
    """审阅状态的只读投影。`state=None` = 老记录，无法判断（不是"没审阅过"）。"""

    return OfficeExecutionReviewState(
        state=record.review_state,  # type: ignore[arg-type]
        decidedAt=record.review_state_at,
    )


def _review_state_for_finish(result: Any) -> str | None:
    """按完成回执里的**验证结论**给审阅初始状态。

    三态，不许折成布尔：验证通过 = `pending`（等用户决定）；验证没通过 = `blocked`
    （要人核对，但不能直接接受）；回执没带这份证据 = `None`（无法判断）。
    把 `None` 当 `pending` 会把一批旧客户端的执行批量推成待审阅；当 `confirmed`
    更是伪造用户操作。
    """

    verified = None
    if isinstance(result, dict):
        verification = result.get("verification")
        if isinstance(verification, dict):
            status = verification.get("status")
            if status in {"verified", "executed_unverified", "failed"}:
                verified = status == "verified"
    else:  # WpsExecutionResult
        verified = getattr(result, "verified", None)
    if verified is None:
        return None
    return "pending" if verified else "blocked"


def _wps_request_fingerprint(request: WpsExecutionRegisterRequest) -> str:
    payload = request.model_dump(mode="json", exclude={"operationId", "confirmed"})
    encoded = json.dumps(
        payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")
    ).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _validate_wps_recovery_descriptor(request: WpsExecutionRegisterRequest) -> None:
    authorized = {name.casefold() for name in request.authorizedSheetNames}
    context = request.descriptor.resumeContext
    if context is not None:
        from openpyxl.utils.cell import range_boundaries
        targets = {a.sheet.casefold() for a in request.descriptor.actions}
        # 来源证据**不限定**为值写入：`writeFormulas` 的依赖表证据与它同构（见
        # `_WPS_RESUME_SOURCE_ACTION_TYPES`）。这里只挡"语义上不存在来源证据"的组合
        # v3 数字格式独立绑定内容与格式证据，不与值/公式来源通道混用。
        for index, action in enumerate(request.descriptor.actions):
            format_context = context.version == 3 and action.type == "setNumberFormat" and action.cellCount == 1 and bool(action.contentFingerprint)
            if not format_context and action.type not in _WPS_RESUME_SOURCE_ACTION_TYPES:
                raise service_error(
                    422,
                    "WPS_RESUME_ACTION_UNSUPPORTED",
                    f"第 {index + 1} 步 {action.type} 不使用来源值证据，不能与续跑来源一起登记。",
                    retryable=False,
                )
        cells = 0
        if context.version == 4:
            for source in context.calculatedResultEvidence.sources:
                if source.readEvidence and source.readEvidence.workbookIdentity != request.workbookIdentity:
                    raise service_error(422,"WPS_RESUME_SOURCE_IDENTITY","整表输入与登记工作簿身份不一致。",retryable=False)
                left, top, right, bottom = range_boundaries(source.range.replace("$", ""))
                cells += (right-left+1)*(bottom-top+1)
                if source.sheetName.casefold() not in authorized or source.sheetName.casefold() in targets or right<left or bottom<top:
                    raise service_error(422,"WPS_RESUME_SOURCE_INVALID","计算来源越界或与写入目标重叠。",retryable=False)
            if any(a.type != "writeValues" for a in request.descriptor.actions):
                raise service_error(422,"WPS_RESUME_ACTION_UNSUPPORTED","计算结果恢复仅支持值写入。",retryable=False)
        # **一条拒绝原因一句话**（2026-11-01）：这四条以前被折叠进一个 `valid` 布尔，
        # 任一条不成立都报"续跑来源越界、形状不符或不支持该动作组合"。真机上公式计划
        # 命中的是第三条（动作组合），文案却把排查引向"来源越界/形状"，用户与日志都
        # 分辨不出该改哪一处。判据一个字没放宽，只是不再合并陈述。
        for index, source in enumerate(context.sources):
            try:
                c1, r1, c2, r2 = range_boundaries(source.range)
            except (ValueError, TypeError):
                raise service_error(
                    422,
                    "WPS_RESUME_SOURCE_RANGE_INVALID",
                    f"第 {index + 1} 块续跑来源的区域「{source.range}」无法解析。",
                    retryable=False,
                ) from None
            if (
                r2 - r1 + 1 != source.rowCount
                or c2 - c1 + 1 != source.columnCount
                or r2 > 1048576
                or c2 > 16384
            ):
                raise service_error(
                    422,
                    "WPS_RESUME_SOURCE_SHAPE_MISMATCH",
                    f"第 {index + 1} 块续跑来源声明的 {source.rowCount} 行 × {source.columnCount} 列"
                    f"与区域「{source.range}」的实际形状不一致。",
                    retryable=False,
                )
            if source.sheetName.casefold() not in authorized:
                raise service_error(
                    403,
                    "WPS_RESUME_SOURCE_OUT_OF_SCOPE",
                    f"第 {index + 1} 块续跑来源「{source.sheetName}」不在本次授权范围内。",
                    retryable=False,
                )
            if source.sheetName.casefold() in targets:
                raise service_error(
                    422,
                    "WPS_RESUME_SOURCE_TARGET_OVERLAP",
                    f"第 {index + 1} 块续跑来源「{source.sheetName}」同时是本次写入目标，"
                    "无法区分任务自身修改与恢复期间的外部修改。",
                    retryable=False,
                )
            cells += source.rowCount * source.columnCount
        if cells > capability_int("taskRecovery", "wpsResumeMaxSourceCells"):
            raise service_error(
                422,
                "WPS_RESUME_SOURCE_LIMIT",
                "续跑来源超过 WPS 来源证据单元格限额。",
                retryable=False,
            )
    if sum(action.cellCount for action in request.descriptor.actions) > capability_int("wpsWrite", "maxCells"):
        raise service_error(422, "WPS_RECOVERY_INVALID", "恢复目标超过 WPS 写入单元格限额。", retryable=False)
    for index, action in enumerate(request.descriptor.actions):
        if action.actionIndex != index or action.cellCount != action.rowCount * action.columnCount:
            raise service_error(422, "WPS_RECOVERY_INVALID", "恢复动作序号或矩形尺寸不一致。", retryable=False)
        if action.type not in _WPS_RECOVERABLE_ACTION_TYPES:
            raise service_error(
                422,
                "WPS_RECOVERY_UNSUPPORTED_ACTION",
                f"第 {index + 1} 步 {action.type} 暂不支持 WPS 跨重启自动续跑。",
                retryable=False,
            )
        if action.sheet.casefold() not in authorized:
            raise service_error(
                403,
                "WPS_RECOVERY_SCOPE_MISMATCH",
                f"第 {index + 1} 步目标工作表「{action.sheet}」不在本次授权范围内。",
                retryable=False,
            )
        if action.type == "clearRange" and action.applyTo != "contents":
            raise service_error(
                422,
                "WPS_RECOVERY_UNSUPPORTED_ACTION",
                "WPS 只支持清空明确区域的内容（applyTo=contents）。",
                retryable=False,
            )
        if action.type == "writeFormulas" and action.formulaR1C1:
            raise service_error(
                422,
                "WPS_RECOVERY_UNSUPPORTED_ACTION",
                "R1C1 铺满公式暂不支持 WPS 跨重启效果核对。",
                retryable=False,
            )
        _validate_wps_format_evidence(index, action)


def _validate_wps_format_evidence(
    index: int, action: WpsRecoveryActionDescriptor
) -> None:
    """格式动作的**属性级**校验（第三道闸；前两道在端上的投影与 `contracts.ts`）。

    值动作与格式动作的证据是**两个不可互换的命名空间**：

    * 值动作的指纹是值矩阵指纹（`matrixFingerprintV2` 的 `v2:`，或以长度开头的
      版本 1 旧指纹）—— 它只反映单元格内容。
    * 格式动作的指纹是**格式证据指纹**（`f1:`）—— 只由声明的属性与目标值加区域形状
      算出，不含单元格内容。

    为什么必须分开：格式动作**不改值**，值矩阵指纹在写前与写后完全一样，拿它登记
    等于"没有任何判据能区分写没写成"。`f1:` 前缀就是这条判据的可判定形式，服务端
    在这里把它钉住，而不是只信任端上的投影。

    `formatFields` 同时被逐名字核对：`setFont` 不得声明 `rowHeight`，任何动作都不得
    声明尚未实现可恢复执行的 `underline` / `columnWidth`（它们不在
    `_WPS_FORMAT_ACTION_PROPERTIES` 里，这里因此直接拒绝，而不是"忽略后照常登记"）。
    """
    declared = list(action.formatFields)
    allowed = _WPS_FORMAT_ACTION_PROPERTIES.get(action.type)
    if allowed is None:
        if declared:
            raise service_error(
                422,
                "WPS_RECOVERY_INVALID",
                f"第 {index + 1} 步 {action.type} 是值动作，不得声明格式属性。",
                retryable=False,
            )
        if action.previewFingerprint.startswith("f1:") or (
            action.expectedFingerprint or ""
        ).startswith("f1:"):
            raise service_error(
                422,
                "WPS_RECOVERY_INVALID",
                f"第 {index + 1} 步 {action.type} 是值动作，证据必须是值指纹。",
                retryable=False,
            )
        return
    if not declared:
        raise service_error(
            422,
            "WPS_RECOVERY_INVALID",
            f"第 {index + 1} 步 {action.type} 必须声明本次要改的格式属性。",
            retryable=False,
        )
    unsupported = [name for name in declared if name not in allowed]
    if unsupported:
        raise service_error(
            422,
            "WPS_RECOVERY_UNSUPPORTED_ACTION",
            "第 {} 步 {} 不支持属性「{}」。".format(
                index + 1, action.type, "、".join(unsupported)
            ),
            retryable=False,
        )
    target = action.expectedFingerprint or ""
    if not action.previewFingerprint.startswith("f1:") or not target.startswith("f1:"):
        raise service_error(
            422,
            "WPS_RECOVERY_INVALID",
            f"第 {index + 1} 步 {action.type} 的写前与写后证据必须是格式状态指纹。",
            retryable=False,
        )


def _wps_state_payload(
    record: OfficeExecutionRecord, *, include_owner: bool = False
) -> WpsExecutionStateResponse:
    authorized = record.authorization.get("authorizedSheetNames", [])
    descriptor = WpsRecoveryDescriptor.model_validate(record.plan)
    owner_active = record.status == "running" and record.updated_at + capability_int(
        "taskRecovery", "wpsOwnerLeaseSeconds"
    ) > time.time()
    return WpsExecutionStateResponse(
        taskOrigin=record.authorization.get("taskOrigin"),
        parentOperationId=record.parent_operation_id,
        successorOperationId=record.successor_operation_id,
        operationId=record.operation_id,
        status=record.status,
        revision=record.revision,
        workbookIdentity=record.workbook_identity,
        taskId=record.task_id or "",
        # 账本里存的是恢复描述，不是完整计划；下发状态因此也不含单元格矩阵。
        descriptor=descriptor,
        authorizedSheetNames=[str(value) for value in authorized],
        nextActionIndex=record.next_action_index,
        totalActions=len(descriptor.actions),
        inFlightActionIndex=record.in_flight_action_index,
        beforeSnapshot=record.before_snapshot,
        checkpoint=record.checkpoint,
        result=record.result,
        # 账本里存的 error 就是**当时的真实原因**（见 `suspend_wps_execution`），原样下发，
        # 不再写死成"WPS 写入中断"。写死会让恢复卡与状态查询都丢真实失败点。
        error=record.error,
        canResume=not record.successor_operation_id and not owner_active and record.status in {"running", "failed", "needs_reconciliation"},
        requiresReconciliation=record.in_flight_action_index is not None,
        ownerActive=owner_active,
        ownerToken=record.owner_token if include_owner else None,
        # 处置留痕只读投影（2026-10-31）：与 `_office_state_payload` 同一条纪律 —— 撤销/放弃
        # 之后账本 status 与游标都不变，跨重启续跑判据必须靠这两列识别"这次执行已经终态"。
        disposition=OfficeExecutionDispositionState(
            undoneAt=record.undone_at, abandonedAt=record.abandoned_at
        ),
        review=_review_state_payload(record),
    )


def _wps_conflict(error: Exception) -> HTTPException:
    if isinstance(error, ValueError):
        return service_error(422, "WPS_RECOVERY_INVALID", str(error), retryable=False)
    if isinstance(error, RuntimeError):
        return service_error(409, "WPS_RECOVERY_CONFLICT", str(error), retryable=True)
    return _task_state_error(error)


def _wps_record(operation_id: str) -> OfficeExecutionRecord:
    record = _folder_operation_ledger.office_execution(operation_id)
    if record is None or not record.workbook_identity.startswith("wps-path:"):
        raise RuntimeError("未找到这次 WPS 执行记录")
    # Old full-plan records cannot be resumed or disclosed via the new protocol.
    try:
        WpsRecoveryDescriptor.model_validate(record.plan)
        _wps_state_payload(record)
    except (ValueError, TypeError):
        # Never stringify validation errors containing a legacy plan/matrix.
        raise ValueError("旧执行记录不符合无矩阵恢复协议，不能下发或接管；请重新核对并预览。") from None
    return record


_WPS_IDENTITY_PATTERN = re.compile(r"^wps-path:[a-z]:[\\/][^\r\n]+\.xlsx$", re.IGNORECASE)
_OFFICE_IDENTITY_PATTERN = re.compile(r"^url:[^\s]+$")


def _pending_identity(namespace: str, value: str) -> str:
    """校验**发现**用的工作簿身份；不合法就是 422，绝不猜。

    身份是"重新发现未完成执行"的唯一钥匙，所以它的形状必须与登记时同一套口径：
    WPS = `wps-path:` + 已保存 `.xlsx` 的盘符路径；Excel = `url:` + document url。
    未保存簿（没有身份）、只有文件名、`.xls`、UNC 或别的命名空间一律拒绝 —— 退回
    "看着像就认"会让同名异路径的两个簿互相看见对方未写完的写入。
    """

    identity = (value or "").strip()
    maximum = capability_int("taskRecovery", "pendingDiscoveryMaxIdentityChars")
    pattern = _WPS_IDENTITY_PATTERN if namespace == "wps" else _OFFICE_IDENTITY_PATTERN
    if not identity or len(identity) > maximum or not pattern.match(identity):
        raise service_error(
            422,
            "PENDING_DISCOVERY_IDENTITY_INVALID",
            "工作簿身份不是已保存文件的稳定身份，不能用于发现未完成执行；"
            "请先保存工作簿（WPS 需为 .xlsx）再重新核对。",
            retryable=False,
        )
    return identity


def _pending_total_actions(namespace: str, record: OfficeExecutionRecord) -> int | None:
    """账本登记的动作总数；登记形状不可用时返回 `None`（该记录**不**进入发现）。

    WPS 的记录必须能按无矩阵协议读出来 —— 旧版整份计划的记录既不能安全接管，也不该
    出现在"可以继续"的名单里（状态端点同样会拒绝它）。Excel 的计划是完整
    `AnalysisPlan`，这里只取动作**数量**，不把任何动作内容带到响应里。
    """

    try:
        if namespace == "wps":
            return len(WpsRecoveryDescriptor.model_validate(record.plan).actions)
        actions = record.plan.get("actions")
        return len(actions) if isinstance(actions, list) and actions else None
    except (ValueError, TypeError):
        return None


def _pending_execution_candidates(
    namespace: str, records: list[OfficeExecutionRecord]
) -> list[PendingExecutionCandidate]:
    """把账本记录投影成**最小**发现元数据：定位、时间、进度。

    账本里还有 `owner_token`、计划/描述、检查点；这些**一个都不出现**在这里。发现只
    恢复"入口"，执行权必须通过认领接口取得。
    """

    now = time.time()
    lease = capability_int("taskRecovery", "wpsOwnerLeaseSeconds")
    candidates: list[PendingExecutionCandidate] = []
    for record in records:
        total = _pending_total_actions(namespace, record)
        if total is None or total < 1:
            continue
        if record.next_action_index > total:
            # 游标超出登记的动作数：形状自相矛盾，不猜到底是几步。
            continue
        owner_active = record.status == "running" and record.updated_at + lease > now
        # 已完成 + 审阅未收尾 = 待审阅候选。它和"待续写"是两件不同的事：前者一步都
        # 不能再写，只等用户决定；后者还有动作没跑完。合并成一种会让界面把已完成
        # 的执行摆出"继续剩余动作"。
        review_candidate = record.status == "completed" and record.review_state in {
            "pending",
            "blocked",
        }
        candidates.append(
            PendingExecutionCandidate(
                operationId=record.operation_id,
                # Office 的登记不带 `task_id`（那是 WPS 侧的加载项任务身份）。待审阅候选
                # 也会走到这里，而 `taskId` 在协议里是非空的定位字段 —— 缺了就把执行
                # 身份本身当任务身份：它是这次执行**唯一**的稳定标识，不是编一个新 ID。
                taskId=record.task_id or record.operation_id,
                status=record.status,
                kind="review" if review_candidate else "resume",
                reviewState=record.review_state if review_candidate else None,
                createdAt=max(1, int(round(record.created_at * 1000))),
                updatedAt=max(1, int(round(record.updated_at * 1000))),
                nextActionIndex=record.next_action_index,
                totalActions=total,
                inFlightActionIndex=record.in_flight_action_index,
                ownerActive=owner_active,
                requiresReconciliation=record.in_flight_action_index is not None,
                canResume=(
                    not review_candidate
                    and not owner_active
                    and record.status in {"running", "failed", "needs_reconciliation"}
                ),
            )
        )
    return candidates


async def _pending_executions(
    namespace: str, workbook_identity: str, limit: int | None
) -> PendingExecutionsResponse:
    identity = _pending_identity(namespace, workbook_identity)
    maximum = capability_int("taskRecovery", "pendingDiscoveryMaxCandidates")
    effective = maximum if limit is None else max(1, min(limit, maximum))
    try:
        records, truncated = await run_in_threadpool(
            _folder_operation_ledger.pending_office_executions, identity, limit=effective
        )
    except Exception as error:
        # 账本读不出来**不等于**没有未完成执行：调用方必须能把这两件事分开说。
        raise _task_state_error(error) from error
    return PendingExecutionsResponse(
        schemaVersion=1,
        namespace=namespace,
        workbookIdentity=identity,
        limit=effective,
        truncated=truncated,
        candidates=_pending_execution_candidates(namespace, records),
    )


def _wps_evidence(operation_id: str, action_index: int, evidence: Any, *, after: bool = False) -> dict[str, Any]:
    record = _wps_record(operation_id)
    actions = record.plan["actions"]
    if action_index >= len(actions):
        raise ValueError("WPS 动作位置超出登记范围")
    action = actions[action_index]
    payload = evidence.model_dump(mode="json", exclude_none=True)
    if (payload["sheetName"], payload["range"], payload["type"], payload["beforeFingerprint"]) != (
        action["sheet"], action["range"], action["type"], action["previewFingerprint"]
    ):
        raise ValueError("WPS 动作证据与登记的范围或写前状态不一致")
    if after and (not payload.get("afterFingerprint") or (
        action.get("expectedFingerprint") and payload["afterFingerprint"] != action["expectedFingerprint"]
    )):
        raise ValueError("WPS 写后证据与登记的目标指纹不一致")
    return payload


def _planning_pause_reason(
    record: PlanningTaskRecord,
    *,
    interrupted: bool,
    model_error: bool,
    budget_exhausted: bool,
) -> str:
    """按**真实暂停原因**给用户如实文案，不用一句`进度已安全保存`包打天下。

    2026-10-10 改造：提醒与预算分离后，暂停只剩三种真实原因（外加一种保存口径），
    它们的恢复能力互不相同，文案必须各自说清，尤其**不能**让"总预算耗尽"读起来
    像是"必然可以继续"。
    """
    if record.pause_reason:
        return record.pause_reason
    if model_error:
        return "模型连接中断，已保存当前进度。可切换模型后继续。"
    if interrupted:
        return "服务重启后已找回已保存的规划现场。"
    if budget_exhausted:
        return (
            "本轮有效运行总时长已用完，不再启动新的模型或工具调用。"
            "已完成的步骤与现场已保存，但恢复能力受当前引用是否仍然有效限制。"
        )
    return "本轮处理已暂停，当前进度已保存。"


def _stamp_planning_context(
    turn_id: str,
    request: PlanRequest,
    record: PlanningTaskRecord,
    payload: dict[str, Any],
) -> dict[str, Any] | None:
    """把 SDK 侧交来的进展投影盖章成受控记录。

    SDK 只知道"跑到哪个阶段、哪些工具成功了、拿到哪些结果引用"；
    任务身份、会话归属、版本、工作簿身份、授权成员、来源指纹**只能由这里给**。
    任何一项拿不到（例如未保存工作簿没有 `url:`/`wps-path:` 身份）就返回 `None`
    —— 宁可不提供"继续"，也不给一个核不实的现场。
    """
    workbook = request.workbook
    identity = workbook.workbookIdentity
    if not isinstance(identity, str) or not identity.strip():
        return None
    sheet_names = [sheet.name for sheet in workbook.worksheets]
    if not sheet_names:
        return None
    source_fingerprint = workbook.sourceFingerprint
    source_sheets = list(workbook.sourceFingerprintSheets or [])
    bridge = task_tool_bridge.session(turn_id)
    if not source_fingerprint and bridge is not None and bridge.binding.matches(
        host_id=request.hostId or "excel-office", workbook_name=workbook.name,
        workbook_identity=identity.strip(),
    ):
        source_fingerprint = bridge.accepted_source_fingerprint
        if source_fingerprint:
            source_sheets = sheet_names
    context = planning_context.build_context(
        turn_id=turn_id,
        executor_id=_folder_operation_ledger.executor_id,
        task_revision=record.revision,
        stage=str(payload.get("stage") or "before_model"),
        prompt=request.prompt,
        planning_goal=request.planningGoal,
        confirmations=list(payload.get("confirmations") or []),
        target_identity=identity.strip(),
        authorized_sheet_names=sheet_names,
        source_fingerprint=source_fingerprint,
        source_fingerprint_sheets=source_sheets,
        result_refs=list(payload.get("resultRefs") or []),
        completed_tools=[
            str(item.get("tool") if isinstance(item, dict) else item)
            for item in (payload.get("completedTools") or [])
        ],
        failed_tool=payload.get("failedTool"),
        saved_at=datetime.now().astimezone().isoformat(),
    )
    verdict = planning_context.validate(
        context, turn_id=turn_id, revision=record.revision
    )
    return verdict.record if verdict.ok else None


def _planning_continuation(record: PlanningTaskRecord) -> dict[str, Any]:
    """「继续分析」的唯一判据入口。

    三条必须同时成立：检查点符合共享契约、这个任务没有登记过任何写入执行、
    任务本身仍处于可继续的状态（由调用方再乘上预算与状态条件）。

    返回值里的 `record` 是通过契约校验的现场本体（供继续前重新核实使用），
    不进入任何载荷 —— 它含已确认口径文本，客户端只需要 `available/code/message/stage`。
    """
    if record.checkpoint is None:
        return {
            "available": False,
            "code": planning_context.CODE_MISSING,
            "message": planning_context.MESSAGES[planning_context.CODE_MISSING],
            "stage": None,
            "record": None,
            "sourceVerificationRequired": False,
        }
    verdict = planning_context.validate(
        record.checkpoint, turn_id=record.turn_id, revision=record.revision
    )
    if not verdict.ok or verdict.record is None:
        code = verdict.code or planning_context.CODE_INVALID
        return {
            "available": False,
            "code": code,
            "message": planning_context.MESSAGES.get(code, verdict.message()),
            "stage": None,
            "record": None,
            "sourceVerificationRequired": False,
        }
    if _folder_operation_ledger.has_execution_for_task(record.turn_id):
        # 已有写入（无论完成、部分还是未知）：不许用"重新分析"绕过执行核对。
        return {
            "available": False,
            "code": planning_context.CODE_HAS_EXECUTION,
            "message": planning_context.MESSAGES[planning_context.CODE_HAS_EXECUTION],
            "stage": verdict.record["stage"],
            "record": verdict.record,
            "sourceVerificationRequired": planning_context.source_verification_required(
                verdict.record
            ),
        }
    if (verdict.record.get("failedTool") or {}).get("errorCode") == "identity_unavailable":
        # Covers a crash after the failure checkpoint but before the final failed answer.
        # No claim, revision change, source read or material cleanup happens here.
        return {
            "available": False,
            "code": planning_context.CODE_IDENTITY_UNAVAILABLE,
            "message": planning_context.MESSAGES[planning_context.CODE_IDENTITY_UNAVAILABLE],
            "stage": verdict.record["stage"],
            "record": verdict.record,
            "sourceVerificationRequired": False,
        }
    return {
        "available": True,
        "code": None,
        "message": "",
        "stage": verdict.record["stage"],
        "record": verdict.record,
        "sourceVerificationRequired": planning_context.source_verification_required(
            verdict.record
        ),
    }


def _reverify_continuation_target(
    request: PlanningContinueRequest, context: dict[str, Any] | None
) -> str | None:
    """继续之前，用客户端**本轮重新核实**的证据核对检查点。

    **fail-closed**：缺证据不放行。以前的写法只在字段非 None 时比对，三项全省略
    就返回 None —— 那等于"不核实也能继续"，把整道闸变成装饰。现在证据字段是
    协议必填（见 `PlanningContinueRequest`），这里再对内容做判定：

    - 工作簿身份必须与原任务的**同一份**，否则 `TARGET_CHANGED`；
    - 授权成员必须与记录**完全相同**（收窄与扩大都不行），否则 `SCOPE_CHANGED`；
    - 来源核实是三态：`failed` ⇒ `EVIDENCE_UNREADABLE`；`not_collected` 只在原任务
      确实没读过来源时成立，否则 `SOURCE_UNVERIFIED`；`verified` 必须与记录指纹一致，
      不一致 ⇒ `SOURCE_CHANGED`。

    任何一项不过就拒绝，**不在这里"顺手"改成新范围**（那等于替用户扩大了授权）。
    """
    if not isinstance(context, dict):
        return planning_context.CODE_INVALID
    target = context.get("target") if isinstance(context.get("target"), dict) else {}
    authorization = (
        context.get("authorization")
        if isinstance(context.get("authorization"), dict)
        else {}
    )

    current_identity = (request.workbookIdentity or "").strip()
    recorded_identity = str(target.get("identity") or "").strip()
    if not current_identity:
        return planning_context.CODE_EVIDENCE_MISSING
    if current_identity != recorded_identity:
        return planning_context.CODE_TARGET_CHANGED

    current_sheets = {name.strip() for name in request.authorizedSheetNames if name.strip()}
    recorded_sheets = {
        str(name).strip()
        for name in (authorization.get("sheetNames") or [])
        if str(name).strip()
    }
    if not current_sheets:
        return planning_context.CODE_EVIDENCE_MISSING
    if not recorded_sheets:
        # 记录里没有授权成员：无法判断"范围是否变过"，不能当成一致。
        return planning_context.CODE_SCOPE_CHANGED
    if current_sheets != recorded_sheets:
        return planning_context.CODE_SCOPE_CHANGED

    if request.sourceVerification == "failed":
        return planning_context.CODE_EVIDENCE_UNREADABLE
    if request.sourceVerification == "not_collected":
        # "尚未采集"只有在原任务本身也没有来源依赖时才合法；否则就是漏了核实。
        if planning_context.source_verification_required(context):
            return planning_context.CODE_SOURCE_UNVERIFIED
        return None
    # verified：有记录指纹就必须一致；记录本身没有指纹时无可比对，只要求确实读过。
    recorded_fingerprint = context.get("sourceFingerprint")
    if isinstance(recorded_fingerprint, str) and recorded_fingerprint.strip():
        submitted = (request.sourceFingerprint or "").strip()
        if not submitted:
            return planning_context.CODE_EVIDENCE_MISSING
        if submitted != recorded_fingerprint.strip():
            return planning_context.CODE_SOURCE_CHANGED
    return None


def _planning_checkpoint_key(checkpoint: dict[str, Any]) -> str:
    # Identity of the existing checkpoint, including its task. No write grant.
    return hashlib.sha256(json.dumps(checkpoint, ensure_ascii=False, sort_keys=True,
                                    separators=(",", ":")).encode("utf-8")).hexdigest()


def _planning_pause_payload(
    record: PlanningTaskRecord,
    *,
    interrupted: bool = False,
) -> dict[str, Any]:
    maximum_extensions = capability_int("taskRecovery", "planningMaxExtensions")
    hard_seconds = capability_float("taskRecovery", "planningHardWallTimeSeconds")
    extension_seconds = capability_float("taskRecovery", "planningExtensionSeconds")
    manual_pause = record.pause_reason == _MANUAL_PLANNING_PAUSE_REASON
    within_hard_limit = record.active_elapsed_seconds < hard_seconds
    model_error = bool(
        record.error
        and str(record.error.get("code", "")).startswith("MODEL_")
        and bool(record.error.get("retryable", False))
    )
    # 总预算耗尽的判别点：累计活跃执行时间已达总时限，且暂停不是模型错误或
    # 服务重启中断造成的。这一种不给"按一下继续就能接着跑"的假承诺。
    budget_exhausted = (
        not model_error
        and not interrupted
        and record.active_elapsed_seconds >= hard_seconds
    )
    requires_extension = (
        record.status == "waiting_user" and not manual_pause and not model_error and not budget_exhausted
    )
    settings = model_settings_view()
    raw_connections = settings.get("connections", [])
    requires_vision = bool(record.request.get("images"))
    available_connections = [
        {
            "catalogModelId": str(connection.get("catalogModelId", "")),
            "label": str(connection.get("label", "")),
            "modelId": str(connection.get("modelId", "")),
            "supportsVision": connection.get("supportsVision") is True,
        }
        for connection in raw_connections
        if isinstance(connection, dict)
        and str(connection.get("catalogModelId", ""))
        and str(connection.get("catalogModelId", "")) != record.current_model_id
        and (not requires_vision or connection.get("supportsVision") is True)
    ]
    # 可继续 = 有可续跑的检查点现场 + 未达累计活跃执行总时限。
    #
    # 2026-10-10 改造：不再要求"批准预算 < 总时限"。初批预算现在**就是**总时限，
    # 因此"继续"的作用是**接续现场**（从检查点接着跑剩余步骤），而不是把预算从
    # 60 秒一点点加满。旧条件（``approved < hard``）会让所有暂停任务的继续按钮
    # 永远消失 —— 那正是要修的毛病。扩展次数上限只在真正需要追加预算时才有意义，
    # 这里不再拿它当"能不能继续"的判据。
    continuation = _planning_continuation(record)
    can_continue = (
        continuation["available"]
        and within_hard_limit
        and not budget_exhausted
        and record.status in {"running", "waiting_user"}
    )
    if model_error:
        pause_type = "model_error"
    elif interrupted:
        pause_type = "interrupted"
    elif budget_exhausted:
        pause_type = "budget_exhausted"
    else:
        pause_type = "budget"
    workbook = record.request.get("workbook")
    workbook_snapshot = workbook if isinstance(workbook, dict) else {}
    return {
        "kind": "planning_pause",
        "turnId": record.turn_id,
        "status": "interrupted" if interrupted else "waiting_user",
        "revision": record.revision,
        "lastSequence": record.last_sequence,
        "reason": _planning_pause_reason(
            record,
            interrupted=interrupted,
            model_error=model_error,
            budget_exhausted=budget_exhausted,
        ),
        "activeElapsedSeconds": record.active_elapsed_seconds,
        "approvedWallTimeSeconds": record.approved_wall_time_seconds,
        "extensionSeconds": 0.0 if manual_pause else min(
            extension_seconds,
            max(hard_seconds - record.approved_wall_time_seconds, 0.0),
        ),
        "extensionCount": record.extension_count,
        "maximumExtensions": maximum_extensions,
        "canContinue": can_continue,
        "requiresExtension": requires_extension,
        "pauseType": pause_type,
        "currentModelId": record.current_model_id,
        "modelSwitchCount": len(record.model_switches),
        "canSwitchModel": (model_error or interrupted)
        and record.checkpoint is not None
        and bool(available_connections),
        "availableModelConnections": available_connections,
        "sourceFingerprint": (continuation.get("record") or {}).get("sourceFingerprint")
        or workbook_snapshot.get("sourceFingerprint"),
        "sourceFingerprintSheets": (continuation.get("record") or {}).get("sourceFingerprintSheets")
        or workbook_snapshot.get("sourceFingerprintSheets", []),
        "sourceInvalidationKey": _planning_checkpoint_key(record.checkpoint)
        if continuation.get("record") and record.checkpoint else None,
        # 「继续分析」的事实来源：是否可继续、为什么不能、停在哪个阶段。
        # 这三项由共享契约 + 执行账本算出，客户端不得自行推断。
        "continuation": PlanningContinuation(
            available=continuation["available"],
            code=continuation["code"],
            message=continuation["message"],
            stage=continuation["stage"],
            sourceVerificationRequired=continuation["sourceVerificationRequired"],
        ).model_dump(mode="json"),
    }


def _persist_planning_pause(
    record: PlanningTaskRecord,
    checkpoint: dict[str, Any] | None,
    elapsed: float,
    *,
    reason: str,
) -> PlanningTaskRecord:
    if checkpoint is None:
        return _folder_operation_ledger.finish_planning_task(
            record.turn_id,
            status="failed",
            error={
                "status": 409,
                "code": planning_context.CODE_MISSING,
                "message": "本轮已停止，但没有可核对的规划现场，请重新发起需求。",
                "retryable": False,
            },
        )
    return _folder_operation_ledger.pause_planning_task(
        record.turn_id, checkpoint, active_elapsed_seconds=elapsed, reason=reason,
    )


async def _planning_task_stream(
    request: PlanRequest,
    record: PlanningTaskRecord,
    *,
    after_sequence: int = 0,
    activity_reserved: bool = False,
) -> AsyncIterator[str]:
    turn_id = record.turn_id
    state = turn_registry.touch(turn_id)
    task: asyncio.Task[AssistantResponse] | None = None
    current_record = record
    started_at: float | None = None

    def settle_explicit_pause() -> None:
        nonlocal current_record
        if (turn_id not in _planning_stop_requests or current_record.status != "running"
                or (task is not None and not task.cancelled())):
            return
        elapsed = record.active_elapsed_seconds
        if started_at is not None:
            elapsed += time.monotonic() - started_at
        current_record = _persist_planning_pause(
            current_record,
            current_record.checkpoint,
            max(elapsed, current_record.active_elapsed_seconds),
            reason=_MANUAL_PLANNING_PAUSE_REASON,
        )

    async with state.completion_lock:
        if not activity_reserved:
            async with _active_planning_tasks_lock:
                if turn_id in _active_planning_tasks:
                    yield _sse_frame(
                        "error",
                        {
                            "status": 409,
                            "code": "PLANNING_TASK_STILL_RUNNING",
                            "message": "该规划任务仍在处理中，请勿重复继续。",
                            "retryable": True,
                        },
                    )
                    return
                _active_planning_tasks.add(turn_id)
        try:
            persisted_events = _folder_operation_ledger.planning_events(turn_id)
            for event in persisted_events:
                if int(event.get("sequence", 0) or 0) > after_sequence:
                    yield _sse_frame("step", event)

            queue: asyncio.Queue[dict[str, Any]] = asyncio.Queue()
            event_sequence = record.last_sequence

            async def on_event(event: dict[str, Any]) -> None:
                nonlocal event_sequence, current_record
                event_sequence += 1
                payload = {
                    "schemaVersion": 1,
                    "operationId": turn_id,
                    "sequence": event_sequence,
                    "phase": event.get("phase", "planning"),
                    "stepId": event.get("stepId", f"planning-{event_sequence}"),
                    "status": event.get("status", "progress"),
                    "title": event.get("title", "正在处理"),
                    "summary": event.get("summary"),
                    "detail": event.get("detail"),
                    "current": event.get("current"),
                    "total": event.get("total"),
                    "unit": event.get("unit"),
                    "actionIndex": event.get("actionIndex"),
                    "actionCount": event.get("actionCount"),
                    "actionType": event.get("actionType"),
                    "toolName": event.get("toolName"),
                    "facts": event.get("facts"),
                    "target": event.get("target"),
                    "trace": event.get("trace"),
                    "bridgeTool": event.get("bridgeTool"),
                    "pythonResult": event.get("pythonResult"),
                    "pythonCode": event.get("pythonCode"),
                    "thinking": event.get("thinking"),
                    "timestamp": datetime.now().astimezone().isoformat(),
                }
                validated = TaskProgressEvent.model_validate(payload)
                _log_task_progress(validated)
                serialized = validated.model_dump(mode="json")
                current_record = _folder_operation_ledger.append_planning_event(
                    turn_id,
                    event_sequence,
                    _withhold_python_code(serialized),
                )
                await queue.put(serialized)

            async def on_checkpoint(checkpoint: dict[str, Any]) -> None:
                nonlocal current_record
                loop_state = checkpoint.get("loopState")
                elapsed = (
                    float(loop_state.get("activeElapsedSeconds", 0.0) or 0.0)
                    if isinstance(loop_state, dict)
                    else current_record.active_elapsed_seconds
                )
                stamped = _stamp_planning_context(
                    turn_id, request, current_record, checkpoint
                )
                if stamped is None:
                    # 现场核不实（未保存工作簿 / 身份不是命名空间 / 投影校验失败）：
                    # 绝不写一份"看起来能继续"的检查点。旧检查点保持原样，
                    # 状态端点会如实说"没有可继续的现场"。
                    logger.info(
                        "规划现场未写入（核不实） turn_id=%s stage=%s",
                        turn_id,
                        checkpoint.get("stage"),
                    )
                    return
                current_record = _folder_operation_ledger.save_planning_checkpoint(
                    turn_id,
                    stamped,
                    active_elapsed_seconds=elapsed,
                )

            started_at = time.monotonic()
            task = asyncio.create_task(
                create_plan(
                    request,
                    tool_cache=state.tool_cache,
                    on_event=on_event,
                    on_checkpoint=on_checkpoint,
                    resume_checkpoint=current_record.checkpoint,
                    resume_revision=current_record.revision,
                    approved_wall_time_seconds=current_record.approved_wall_time_seconds,
                    reminder_seconds=capability_float(
                        "taskRecovery", "planningReminderSeconds"
                    ),
                )
            )
            _planning_task_handles[turn_id] = task
            if turn_id in _planning_stop_requests:
                task.cancel()
            while True:
                drain = asyncio.ensure_future(queue.get())
                try:
                    done, _pending = await asyncio.wait(
                        {drain, task}, return_when=asyncio.FIRST_COMPLETED
                    )
                finally:
                    if not drain.done():
                        drain.cancel()
                if drain in done:
                    yield _sse_frame("step", drain.result())
                    continue
                break
            while not queue.empty():
                yield _sse_frame("step", queue.get_nowait())
            try:
                response = await task
            except asyncio.CancelledError:
                # A cancelled stream still propagates cancellation. Only a stopped
                # SDK child with an explicit pause request produces a pause frame.
                parent = asyncio.current_task()
                if (parent is not None and parent.cancelling()) or turn_id not in _planning_stop_requests:
                    raise
                settle_explicit_pause()
                if current_record.status == "waiting_user":
                    yield _sse_frame("paused", _planning_pause_payload(current_record))
                else:
                    yield _sse_frame("error", current_record.error)
                return
            except AgentBudgetPause as pause:
                loop_state = pause.checkpoint.get("loopState")
                elapsed = (
                    float(loop_state.get("activeElapsedSeconds", 0.0) or 0.0)
                    if isinstance(loop_state, dict)
                    else current_record.active_elapsed_seconds
                )
                # 暂停**不得**用原始循环检查点覆盖已经保存的受控现场：那份原始
                # 结构可能是旧格式或含消息缓存，覆盖后就等于拿它冒充"可继续"。
                paused_checkpoint = (
                    _stamp_planning_context(turn_id, request, current_record, pause.checkpoint)
                    or current_record.checkpoint
                )
                current_record = _persist_planning_pause(
                    current_record,
                    paused_checkpoint,
                    elapsed,
                    reason="本轮处理时间已用完，当前进度已安全保存。",
                )
                if current_record.status == "waiting_user":
                    yield _sse_frame("paused", _planning_pause_payload(current_record))
                else:
                    yield _sse_frame("error", current_record.error)
                return
            response = _respect_read_only_goal(request, response)
            result = response.model_copy(update={"turnId": turn_id})
            current_record = _folder_operation_ledger.finish_planning_task(
                turn_id,
                status="failed" if isinstance(result, AnswerResponse) and result.outcome == "failed" else "completed",
                # 账本持久化的是**版本化恢复描述**：明确写出值被省略、要取值走哪个
                # 结果引用。它**不是**一个可回放的 AssistantResponse。
                result=ledger_recovery_descriptor(result),
                error=({"status": 422, "code": "PLANNING_STOPPED", "message": result.message, "retryable": False}
                       if isinstance(result, AnswerResponse) and result.outcome == "failed" else None),
            )
            turn_registry.record_completion(turn_id, request, response)
            # 完整响应（含值）只经本机回环 SSE 交给本地客户端；账本副本是投影版。
            yield _sse_frame("result", result.model_dump(mode="json"))
        except (
            LLMTimeoutError,
            LLMConnectError,
            LLMHTTPStatusError,
            LLMTransportError,
            LLMResponseError,
            ModelNotConfiguredError,
            ModelNotAvailableError,
            TurnStateError,
            SourceChangedDuringPlanning,
            ValueError,
        ) as error:
            status, code, message, retryable = _map_turn_error(error)
            failure = {
                "status": status,
                "code": code,
                "message": message,
                "retryable": retryable,
            }
            try:
                current = _folder_operation_ledger.planning_task(turn_id)
                if current is not None and current.status == "running":
                    if current.checkpoint is not None and retryable and code.startswith("MODEL_"):
                        current_record = _folder_operation_ledger.pause_planning_task(
                            turn_id,
                            current.checkpoint,
                            active_elapsed_seconds=current.active_elapsed_seconds,
                            reason=(
                                f"模型连接中断：{message} 已保存完整规划现场；"
                                "可以重试当前连接，或明确选择一个已配置的备用模型。"
                            ),
                            error=failure,
                        )
                    else:
                        current_record = _folder_operation_ledger.finish_planning_task(
                            turn_id,
                            status="failed",
                            error=failure,
                        )
            except Exception:
                logger.exception("无法保存规划任务失败状态 turn_id=%s", turn_id)
            if current_record.status == "waiting_user":
                yield _sse_frame("paused", _planning_pause_payload(current_record))
                return
            yield _sse_frame(
                "error",
                failure,
            )
        except Exception:
            # SSE headers have already been sent, so an unexpected failure must be
            # represented in both the durable ledger and the event stream.  Without
            # this branch the client sees a broken connection while the task remains
            # incorrectly marked as running forever.
            logger.exception("规划任务发生未处理异常 turn_id=%s", turn_id)
            failure = {
                "status": 500,
                "code": "PLANNING_TASK_FAILED",
                "message": "规划任务未能安全保存当前状态，请重新发起任务。",
                "retryable": False,
            }
            try:
                current = _folder_operation_ledger.planning_task(turn_id)
                if current is not None and current.status == "running":
                    _folder_operation_ledger.finish_planning_task(
                        turn_id,
                        status="failed",
                        error=failure,
                    )
            except Exception:
                logger.exception("无法保存规划任务意外失败状态 turn_id=%s", turn_id)
            yield _sse_frame("error", failure)
        finally:
            # Closing an SSE response can finalize this async generator while the
            # model request is still running.  Do not release the active-task fence
            # until that child task has actually stopped; otherwise a reconnect can
            # resume the same checkpoint concurrently with the orphaned request.
            with CancelScope(shield=True):
                try:
                    if task is not None and not task.done():
                        if not task.cancelling():
                            task.cancel()
                        outcome, = await asyncio.gather(task, return_exceptions=True)
                        if isinstance(outcome, Exception):
                            logger.error(
                                "断开规划流时等待后台任务停止失败 turn_id=%s", turn_id, exc_info=outcome
                            )
                    settle_explicit_pause()
                finally:
                    async with _active_planning_tasks_lock:
                        _active_planning_tasks.discard(turn_id)
                        _planning_task_handles.pop(turn_id, None)
                        _planning_stop_requests.discard(turn_id)


@app.post("/api/turn/stream")
async def turn_stream(request: TurnRequest) -> StreamingResponse:
    """Persisted planning stream with safe budget-pause boundaries."""
    if isinstance(request, IntentCheckRequest):
        raise service_error(
            422,
            "INVALID_REQUEST",
            "流式端点仅用于规划请求，意图判断请调用 /api/turn。",
            retryable=False,
        )
    turn_id = request.turnId or f"turn-{uuid.uuid4().hex}"
    normalized_request = request.model_copy(update={"turnId": turn_id})
    intent_goal = turn_registry.touch(turn_id).planning_goal
    if intent_goal is not None:
        normalized_request = normalized_request.model_copy(update={"planningGoal": intent_goal})
    try:
        record, created = _folder_operation_ledger.register_planning_task(
            turn_id,
            _planning_request_fingerprint(normalized_request),
            normalized_request.model_dump(mode="json", exclude_none=True),
            # 2026-10-10 改造：初始批准预算 = 任务总活跃执行时限
            # （``planningHardWallTimeSeconds``），不再是 60 秒的提醒阈值。
            # 提醒（``planningReminderSeconds``）是**非阻塞**进度提示，在
            # ``run_excel_agent`` 里以 ``reminder_seconds`` 独立传入，不参与
            # 暂停判定，因此不会打断真实多步任务。
            approved_wall_time_seconds=capability_float(
                "taskRecovery", "planningHardWallTimeSeconds"
            ),
        )
    except Exception as error:
        raise _task_state_error(error) from error

    async def generate() -> AsyncIterator[str]:
        if not created:
            if record.status == "completed" and record.result is not None:
                yield _sse_frame("result", record.result)
                return
            if record.status == "waiting_user":
                yield _sse_frame("paused", _planning_pause_payload(record))
                return
            if record.status == "running":
                async with _active_planning_tasks_lock:
                    active = turn_id in _active_planning_tasks
                if active:
                    yield _sse_frame(
                        "error",
                        {
                            "status": 409,
                            "code": "PLANNING_TASK_STILL_RUNNING",
                            "message": "该规划任务仍在处理中。",
                            "retryable": True,
                        },
                    )
                else:
                    yield _sse_frame(
                        "paused", _planning_pause_payload(record, interrupted=True)
                    )
                return
            error = record.error or {}
            yield _sse_frame(
                "error",
                {
                    "status": error.get("status", 409),
                    "code": error.get("code", "PLANNING_TASK_STOPPED"),
                    "message": error.get("message", "规划任务已经停止。"),
                    "retryable": bool(error.get("retryable", False)),
                },
            )
            return
        async for item in _planning_task_stream(normalized_request, record):
            yield item

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.get("/api/turn/{turn_id}/status")
async def planning_task_status(turn_id: str) -> dict[str, Any]:
    try:
        record = _folder_operation_ledger.planning_task(turn_id)
    except Exception as error:
        raise _task_state_error(error) from error
    if record is None:
        raise service_error(
            404, "PLANNING_TASK_NOT_FOUND", "未找到该规划任务。", retryable=False
        )
    async with _active_planning_tasks_lock:
        active = turn_id in _active_planning_tasks
    if record.status == "completed":
        recovery = record.result if isinstance(record.result, dict) else None
        base = {
            "turnId": turn_id,
            "status": "completed",
            "revision": record.revision,
            "lastSequence": record.last_sequence,
            "canContinue": False,
        }
        if recovery is None:
            return {**base, "recovery": None}
        if recovery.get("valuesOmitted") is True:
            # 值被省略过：**只**给恢复描述，绝不给一个矩阵全空的假响应。
            return {**base, "recovery": recovery}
        # 没有值被省略 → 这条记录就是完整响应，按 `result` 回放（普通后端的
        # 完成结果取回走的正是这一支）。
        return {**base, "result": recovery.get("response")}
    if record.status in {"running", "waiting_user"}:
        interrupted = record.status == "running" and not active
        return {
            **_planning_pause_payload(record, interrupted=interrupted),
            "status": "running" if active else ("interrupted" if interrupted else "waiting_user"),
            "canContinue": False if active else _planning_pause_payload(record, interrupted=interrupted)["canContinue"],
        }
    return {
        "turnId": turn_id,
        "status": record.status,
        "revision": record.revision,
        "lastSequence": record.last_sequence,
        "error": record.error,
        "canContinue": False,
    }


@app.post("/api/turn/{turn_id}/pause", response_model=PlanningPauseAck)
async def pause_planning_task(turn_id: str) -> PlanningPauseAck:
    """Stop the original planner even when the client is only tailing its events.

    The active fence stays until cleanup finishes. Checkpoint availability is
    still decided by the status endpoint, never by this acknowledgement.
    """
    async with _active_planning_tasks_lock:
        record = _folder_operation_ledger.planning_task(turn_id)
        if record is None:
            raise service_error(404, "PLANNING_TASK_NOT_FOUND", "没有找到原任务。", retryable=False)
        task = _planning_task_handles.get(turn_id)
        requested = (
            record.status == "running"
            and turn_id in _active_planning_tasks
            and (turn_id in _planning_stop_requests or task is None or not task.done())
        )
        if requested:
            first_request = turn_id not in _planning_stop_requests
            _planning_stop_requests.add(turn_id)
            if first_request and task is not None and not task.done():
                task.cancel()
    return PlanningPauseAck(turnId=turn_id, pauseRequested=requested)


@app.get("/api/turn/{turn_id}/events")
async def planning_task_events(turn_id: str, afterSequence: int = 0) -> dict[str, Any]:
    """只读：补发这条规划任务**已经落盘**的进度事件，不重新规划。

    为什么需要它：「继续」在服务端仍在跑时会被 409（`PLANNING_TASK_STILL_RUNNING`）
    挡住 —— 那是对的（再发一次就是重复规划）。但客户端断线、或用户按过"暂停接收
    进度"之后，要把**正在跑**的那条任务接回来，唯一正当的入口就是读它已经保存的
    事件。这里因此只做查询：

      - 不调用模型、不重发需求、不创建任务、不写账本；
      - `afterSequence` 之后的**紧凑**事件列表（客户端按 `sequence` 自己去重）；
      - `active` 表示这条任务此刻是否真的还在本进程里跑。

    身份、授权、写回确认一条都不在这里放宽：它读的是既有账本内容，和状态端点是
    同一个权限面。
    """
    if afterSequence < 0:
        raise service_error(
            422, "PLANNING_SEQUENCE_INVALID", "afterSequence 不能为负数。", retryable=False
        )
    try:
        record = _folder_operation_ledger.planning_task(turn_id)
        persisted = _folder_operation_ledger.planning_events(turn_id)
    except Exception as error:
        raise _task_state_error(error) from error
    if record is None:
        raise service_error(
            404, "PLANNING_TASK_NOT_FOUND", "未找到该规划任务。", retryable=False
        )
    async with _active_planning_tasks_lock:
        active = turn_id in _active_planning_tasks
    return {
        "turnId": turn_id,
        "status": record.status,
        "active": active,
        "lastSequence": record.last_sequence,
        "events": [
            event
            for event in persisted
            if int(event.get("sequence", 0) or 0) > afterSequence
        ],
    }


_SOURCE_CHANGED_TASK_STOPPED = "来源数据已变化，本次任务已停止。"


@app.post("/api/turn/source-invalidated", response_model=PlanningSourceInvalidationResult)
async def invalidate_planning_source(
    payload: PlanningSourceInvalidationRequest, request: Request,
) -> PlanningSourceInvalidationResult:
    _bridge_local_guard(request)
    origins = EXCEL_ORIGINS if payload.hostId == "excel-office" else WPS_DEV_ORIGINS
    if request.headers.get("origin") not in origins:
        raise service_error(403, "BRIDGE_FORBIDDEN", "失效通知不属于本次宿主入口。", retryable=False)
    async with _active_planning_tasks_lock:
        record = _folder_operation_ledger.planning_task(payload.turnId)
        if record is None:
            raise service_error(404, "PLANNING_TASK_NOT_FOUND", "未找到原任务。", retryable=False)
        if payload.turnId in _active_planning_tasks:
            raise service_error(409, "PLANNING_TASK_STILL_RUNNING", "任务仍在处理，未修改其状态。", retryable=True)
        if (record.request.get("hostId") or "excel-office") != payload.hostId:
            raise service_error(409, "PLANNING_CONTEXT_TARGET_CHANGED", "通知与原任务宿主不一致。", retryable=False)
        verdict = planning_context.validate(record.checkpoint, turn_id=payload.turnId, revision=record.revision)
        if not verdict.ok or verdict.record is None:
            raise service_error(409, verdict.code or planning_context.CODE_INVALID, verdict.message(), retryable=False)
        context = verdict.record
        if _planning_checkpoint_key(record.checkpoint) != payload.checkpointKey:
            raise service_error(409, "PLANNING_CONTEXT_TASK_MISMATCH", "通知不属于本次暂停检查点。", retryable=False)
        if context.get("sourceFingerprint") != payload.checkpointSourceFingerprint:
            raise service_error(409, "PLANNING_CONTEXT_STALE_REVISION", "通知不属于原暂停检查点。", retryable=False)
        changed = _reverify_continuation_target(payload, context)
        if changed not in {None, planning_context.CODE_SOURCE_CHANGED, planning_context.CODE_EVIDENCE_UNREADABLE}:
            raise service_error(409, changed, planning_context.MESSAGES.get(changed, "未核实原任务归属。"), retryable=False)
        duplicate = (record.status == "failed" and record.error and record.error.get("code") == "SOURCE_CHANGED"
                     and record.revision == payload.expectedRevision + 1)
        if not duplicate and (record.status != "waiting_user" or record.revision != payload.expectedRevision):
            raise service_error(409, "PLANNING_CONTEXT_STALE_REVISION", "原任务状态已变化，未修改其状态。", retryable=False)
        if changed != planning_context.CODE_SOURCE_CHANGED:
            if duplicate:
                raise service_error(409, "PLANNING_CONTEXT_STALE_REVISION", "原任务已停止。", retryable=False)
            return PlanningSourceInvalidationResult(turnId=payload.turnId, status="waiting_user", revision=record.revision,
                invalidated=False, code="PLANNING_CONTEXT_EVIDENCE_UNREADABLE" if changed else "SOURCE_UNCHANGED",
                message="暂时无法读取来源，原任务保持暂停，可重试。" if changed else "来源未变化，原任务保持暂停。", retryable=True)
        try:
            record = _folder_operation_ledger.invalidate_planning_source(payload.turnId,
                expected_revision=payload.expectedRevision, expected_checkpoint=record.checkpoint,
                error={"status": 409, "code": "SOURCE_CHANGED", "message": _SOURCE_CHANGED_TASK_STOPPED, "retryable": False})
        except RuntimeError as error:
            raise service_error(409, "PLANNING_CONTEXT_STALE_REVISION", "原任务状态已变化，未修改其状态。", retryable=False) from error
    return PlanningSourceInvalidationResult(turnId=payload.turnId, status="failed", revision=record.revision,
        invalidated=True, code="SOURCE_CHANGED", message=_SOURCE_CHANGED_TASK_STOPPED, retryable=False)


@app.post("/api/turn/continue/stream")
async def planning_task_continue_stream(
    request: PlanningContinueRequest,
) -> StreamingResponse:
    async with _active_planning_tasks_lock:
        if request.turnId in _active_planning_tasks:
            raise service_error(
                409,
                "PLANNING_TASK_STILL_RUNNING",
                "该规划任务仍在处理中，不能重复继续。",
                retryable=True,
            )
    try:
        existing = _folder_operation_ledger.planning_task(request.turnId)
    except Exception as error:
        raise _task_state_error(error) from error
    if existing is None:
        raise service_error(
            404,
            "PLANNING_TASK_NOT_FOUND",
            "未找到该规划任务。",
            retryable=False,
        )
    # 「继续分析」的唯一闸门：共享契约 + 执行账本。**不看 checkpoint 非空**，
    # 因为"有检查点"完全可能是一份损坏的、别的任务的或已写入过的旧现场。
    continuation = _planning_continuation(existing)
    if not continuation["available"]:
        raise service_error(
            409,
            continuation["code"] or planning_context.CODE_MISSING,
            continuation["message"],
            retryable=False,
        )
    # 能继续 ≠ 现在可以继续：先核对客户端重新核实过的现场是否仍是同一份。
    changed = _reverify_continuation_target(request, continuation["record"])
    if changed is not None:
        raise service_error(
            409,
            changed,
            planning_context.MESSAGES.get(
                changed, "当前现场与原任务不一致，不能继续。"
            ),
            retryable=False,
        )
    extension_seconds = (
        capability_float("taskRecovery", "planningExtensionSeconds")
        if existing.status == "waiting_user"
        and existing.pause_reason != _MANUAL_PLANNING_PAUSE_REASON
        and not (
            existing.error
            and str(existing.error.get("code", "")).startswith("MODEL_")
            and bool(existing.error.get("retryable", False))
        )
        else 0.0
    )
    interrupted = existing.status == "running"
    selected_model_id = request.modelId
    if selected_model_id is not None:
        pause_payload = _planning_pause_payload(existing, interrupted=interrupted)
        if not pause_payload["canSwitchModel"]:
            raise service_error(
                409,
                "MODEL_SWITCH_NOT_ALLOWED",
                "只有因模型连接故障暂停，或执行器中断且现场完整的任务，才能切换备用模型。",
                retryable=False,
            )
        allowed_ids = {
            str(item.get("catalogModelId"))
            for item in pause_payload.get("availableModelConnections", [])
            if isinstance(item, dict)
        }
        if selected_model_id not in allowed_ids:
            raise service_error(
                409,
                "MODEL_SWITCH_NOT_ALLOWED",
                "所选备用模型未配置、能力不匹配或与当前模型相同。",
                retryable=False,
            )
        try:
            fallback_config = selected_model_config(selected_model_id)
        except ModelNotConfiguredError as error:
            raise service_error(
                409,
                "MODEL_NOT_CONFIGURED",
                str(error),
                retryable=False,
            ) from error
        except ModelNotAvailableError as error:
            raise service_error(
                409, "MODEL_SWITCH_NOT_ALLOWED", str(error), retryable=False
            ) from error
        if existing.request.get("images") and not fallback_config.supports_vision:
            raise service_error(
                409,
                "MODEL_SWITCH_CAPABILITY_MISMATCH",
                "所选备用模型不支持本任务所需的图片输入。",
                retryable=False,
            )
    try:
        async with _active_planning_tasks_lock:
            if request.turnId in _active_planning_tasks:
                raise service_error(
                    409,
                    "PLANNING_TASK_STILL_RUNNING",
                    "该规划任务仍在处理中，不能重复继续。",
                    retryable=True,
                )
            claimed, should_run = _folder_operation_ledger.claim_planning_continuation(
                request.turnId,
                expected_revision=request.expectedRevision,
                request_id=request.requestId,
                extension_seconds=extension_seconds,
                maximum_extensions=capability_int(
                    "taskRecovery", "planningMaxExtensions"
                ),
                hard_wall_time_seconds=capability_float(
                    "taskRecovery", "planningHardWallTimeSeconds"
                ),
                model_id=selected_model_id,
                model_switch_reason=(
                    (
                        "用户在执行器中断后明确选择备用模型接续断点"
                        if interrupted
                        else "用户在模型连接故障后明确选择备用模型"
                    )
                    if selected_model_id is not None
                    else None
                ),
            )
            if should_run:
                if selected_model_id is not None:
                    switch_event = TaskProgressEvent.model_validate(
                        {
                            "schemaVersion": 1,
                            "operationId": claimed.turn_id,
                            "sequence": claimed.last_sequence + 1,
                            "phase": "planning",
                            "stepId": f"planning.model.switch.{len(claimed.model_switches)}",
                            "status": "completed",
                            "title": "已切换到用户选择的备用模型",
                            "summary": "保留原任务范围、已完成工具结果和累计预算，从完整检查点继续。",
                            "facts": [
                                {
                                    "label": "备用连接",
                                    "value": selected_model_id,
                                    "style": "code",
                                }
                            ],
                            "timestamp": datetime.now().astimezone().isoformat(),
                        }
                    )
                    claimed = _folder_operation_ledger.append_planning_event(
                        claimed.turn_id,
                        claimed.last_sequence + 1,
                        switch_event.model_dump(mode="json"),
                    )
                plan_request = PlanRequest.model_validate(claimed.request).model_copy(
                    update={"modelId": claimed.current_model_id}
                )
                _active_planning_tasks.add(request.turnId)
    except RuntimeError as error:
        raise service_error(
            409, "PLANNING_CONTINUE_CONFLICT", str(error), retryable=True
        ) from error
    if not should_run:
        if claimed.status == "completed" and claimed.result is not None:
            async def completed() -> AsyncIterator[str]:
                yield _sse_frame("result", claimed.result or {})
            return StreamingResponse(completed(), media_type="text/event-stream")
        raise service_error(
            409,
            "PLANNING_TASK_STOPPED",
            "该规划任务已经停止，不能继续。",
            retryable=False,
        )
    return StreamingResponse(
        _planning_task_stream(
            plan_request,
            claimed,
            after_sequence=request.afterSequence,
            activity_reserved=True,
        ),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


def _office_conflict(error: Exception) -> HTTPException:
    if isinstance(error, ValueError):
        return service_error(422, "OFFICE_RECOVERY_INVALID", str(error), retryable=False)
    if isinstance(error, RuntimeError):
        return service_error(409, "OFFICE_RECOVERY_CONFLICT", str(error), retryable=True)
    return _task_state_error(error)


def _require_office_namespace(operation_id: str) -> None:
    record = _folder_operation_ledger.office_execution(operation_id)
    if record is None or not record.workbook_identity.startswith("url:"):
        raise RuntimeError("未找到这次 Office 执行记录，不能跨宿主接管")


@app.post(
    "/api/office/executions/register",
    response_model=OfficeExecutionStateResponse,
)
async def register_office_execution(
    request: OfficeExecutionRegisterRequest,
) -> OfficeExecutionStateResponse:
    _validate_office_recovery_plan(request)
    try:
        record, _created = await run_in_threadpool(
            _folder_operation_ledger.register_office_execution,
            request.operationId,
            _office_request_fingerprint(request),
            plan=request.plan.model_dump(mode="json"),
            authorization={
                "authorizedSheetNames": request.authorizedSheetNames,
                "allowedExternalFiles": request.allowedExternalFiles,
                **({"reviewOnly": True} if request.reviewOnly else {}),
                **({"taskOrigin":request.taskOrigin.model_dump()} if request.taskOrigin else {}),
            },
            workbook_identity=request.workbookIdentity,
            task_id=request.taskId,
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=record.status == "running" and (not request.reviewOnly or _created))


@app.get(
    "/api/office/executions/pending",
    response_model=PendingExecutionsResponse,
)
async def office_pending_executions(
    workbookIdentity: str = "", limit: int | None = None
) -> PendingExecutionsResponse:
    """Excel 端的未完成执行发现（与 WPS 同一份判据、同一张表）。

    客户端是否已接线是另一件事（本轮只接线 WPS，计划表如实记录）；能力本身两端同批就位，
    否则"丢了浏览器索引就再也找不到"这个缺口在 Excel 侧依然存在。

    **须声明在 `/api/office/executions/{operation_id}` 之前**：静态路径先匹配，否则
    `pending` 会被当成一个 operationId 去查、返回 404。
    """

    return await _pending_executions("office", workbookIdentity, limit)


@app.get(
    "/api/office/executions/{operation_id}",
    response_model=OfficeExecutionStateResponse,
)
async def office_execution_status(operation_id: str) -> OfficeExecutionStateResponse:
    try:
        record = await run_in_threadpool(
            _folder_operation_ledger.office_execution, operation_id
        )
    except Exception as error:
        raise _task_state_error(error) from error
    if record is None or not record.workbook_identity.startswith("url:"):
        raise service_error(
            404,
            "OFFICE_EXECUTION_NOT_FOUND",
            "未找到这次 Office 执行记录；查询不会创建新的写入任务。",
            retryable=False,
        )
    return _office_state_payload(record)


@app.post(
    "/api/office/executions/{operation_id}/actions/start",
    response_model=OfficeExecutionStateResponse,
)
async def start_office_action(
    operation_id: str, request: OfficeActionStartRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.begin_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            action_index=request.actionIndex,
            before_snapshot=request.beforeSnapshot,
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=True)


@app.post(
    "/api/office/executions/{operation_id}/actions/complete",
    response_model=OfficeExecutionStateResponse,
)
async def complete_office_action(
    operation_id: str, request: OfficeActionCompleteRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.complete_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            action_index=request.actionIndex,
            checkpoint=request.checkpoint,
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=True)


@app.post(
    "/api/office/executions/{operation_id}/suspend",
    response_model=OfficeExecutionStateResponse,
)
async def suspend_office_execution(
    operation_id: str, request: OfficeExecutionSuspendRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.suspend_office_execution,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            error={"code": request.code, "message": request.message},
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record)


@app.post(
    "/api/office/executions/{operation_id}/resume",
    response_model=OfficeExecutionStateResponse,
)
async def resume_office_execution(
    operation_id: str, request: OfficeExecutionResumeRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.claim_office_resume,
            operation_id,
            expected_revision=request.expectedRevision,
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=True)


@app.post(
    "/api/office/executions/{operation_id}/actions/reconcile",
    response_model=OfficeExecutionStateResponse,
)
async def reconcile_office_action(
    operation_id: str, request: OfficeActionReconcileRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.reconcile_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            action_index=request.actionIndex,
            outcome=request.outcome,
            checkpoint=request.checkpoint,
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=True)


@app.post(
    "/api/office/executions/{operation_id}/complete",
    response_model=OfficeExecutionStateResponse,
)
async def finish_office_execution(
    operation_id: str, request: OfficeExecutionFinishRequest
) -> OfficeExecutionStateResponse:
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.finish_office_execution,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            result=request.result,
            # 审阅初始状态与完成回执**同一条 UPDATE**：中间没有"已完成的执行 + 没有
            # 审阅事实"的窗口。回执没带验证结论时是 None（无法判断），不是 pending。
            review_state=_review_state_for_finish(request.result),
        )
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record)


_HOST_WRITE_IDENTITY_PREFIX = {"office": "url:", "wps": "wps-path:"}
#: 两端的**计量单位不同**，不许互相折算（`hostWriteCalls` 是什么，取决于这一段）。
_HOST_WRITE_UNIT = {"office": "excel_sync_batches", "wps": "wps_api_calls"}


def _host_write_record(namespace: str, operation_id: str):
    """按命名空间取执行记录：另一端的操作 ID 一律当成"不存在"。

    两端账本同一个表，靠 `workbook_identity` 前缀分开（`_require_office_namespace`
    与 `_wps_record` 是同一套判据）；审计端点不能成为跨宿主探测工具。
    """
    record = _folder_operation_ledger.office_execution(operation_id)
    if record is None:
        return None
    if not record.workbook_identity.startswith(_HOST_WRITE_IDENTITY_PREFIX[namespace]):
        return None
    return record


def _host_write_totals(entries: list[HostWriteAuditEntry]) -> HostWritesTotals:
    """与 `packages/core/src/hostWriteAudit.ts` 的 `summarizeHostWrites` **同一口径**：
    只做加法。`unknown` 单独计数，既不并进"已写入"，也不当成零写入。"""
    host_write_calls = 0
    written = before = after = unknown = verified = failed = 0
    for entry in entries:
        if entry.outcome != "failed_before_write":
            host_write_calls += entry.hostWriteCalls
        if entry.outcome == "written":
            written += 1
        elif entry.outcome == "failed_before_write":
            before += 1
        elif entry.outcome == "failed_after_write":
            after += 1
        else:
            unknown += 1
        if entry.readback == "verified":
            verified += 1
        elif entry.readback == "failed":
            failed += 1
    return HostWritesTotals(
        reportedActions=len(entries),
        hostWriteCalls=host_write_calls,
        actionsWritten=written,
        actionsFailedBeforeWrite=before,
        actionsFailedAfterWrite=after,
        actionsUnknown=unknown,
        readbackVerified=verified,
        readbackFailed=failed,
    )


def _host_write_boundary(record) -> int:
    """账本判定"**有可能已经写过**"的动作数 —— 这是"明确零"的可信执行边界。

    写入路径只有一个入口：`actions/start` 认领 → 宿主写 API。所以
    `next_action_index`（已完成的动作前缀）与 `in_flight_action_index`（认领了但
    还没交回执的那一个）合起来就是"真的可能被写过"的动作集合；没认领过的动作
    **不可能**碰过宿主。超过计划动作数说明账本被外部改坏，按计划数截断，不让它
    虚增。
    """
    plan = record.plan if isinstance(record.plan, dict) else {}
    actions = plan.get("actions")
    total = len(actions) if isinstance(actions, list) else 0
    attempted = max(int(record.next_action_index or 0), 0)
    if record.in_flight_action_index is not None:
        attempted = max(attempted, int(record.in_flight_action_index) + 1)
    return min(attempted, total) if total else attempted


def _host_write_observation(
    namespace: str, record, entries: list[HostWriteAuditEntry], last_reported_at
) -> HostWritesObservation:
    """把"收到的观测"与"账本执行边界"对起来，得出能说的话。

    三条不许混的语义：

    - **空数组不是零**：一条上报都没收到 ⇒ `observation=not_collected`、
      `callEvidence=none`。上报是 best-effort，丢了就什么都没收到；
    - **明确零**必须同时满足"边界内每个动作都有观测"且"每次观测都是 0 次调用、
      且没有 unknown/failed_after_write 这类说不清的条目"。缺一个就只能是
      `partial` + `unknown`；
    - **非零**只要有一次观测到 ≥1 次调用就成立（覆盖不全也成立，但 `observation`
      会同时标成 `partial`，两件事分别看）。
    """
    attempted = _host_write_boundary(record)
    reported = {entry.actionIndex for entry in entries}
    missing = len([index for index in range(attempted) if index not in reported])
    unexpected = len([index for index in reported if index >= attempted])
    calls = sum(
        entry.hostWriteCalls
        for entry in entries
        if entry.outcome != "failed_before_write"
    )
    undetermined = any(
        entry.outcome in {"unknown", "failed_after_write"} for entry in entries
    )
    if not entries:
        observation = "not_collected"
        call_evidence = "none"
    else:
        observation = "complete" if missing == 0 else "partial"
        if calls > 0:
            call_evidence = "nonzero"
        elif missing or unexpected or undetermined:
            call_evidence = "unknown"
        else:
            call_evidence = "zero"
    return HostWritesObservation(
        observation=observation,
        callEvidence=call_evidence,
        attemptedActions=attempted,
        reportedActions=len(reported),
        missingActions=missing,
        unexpectedReports=unexpected,
        unit=_HOST_WRITE_UNIT[namespace],
        lastReportedAt=last_reported_at,
    )


def _host_writes_response(namespace: str, record) -> HostWritesResponse:
    operation_id = record.operation_id
    rows = _folder_operation_ledger.office_host_writes(operation_id)
    entries: list[HostWriteAuditEntry] = []
    for row in rows:
        try:
            entries.append(HostWriteAuditEntry(**row))
        except TypeError:
            # 落库内容不合法（不应发生）：当作没有这条证据，而不是猜一个值。
            continue
    return HostWritesResponse(
        operationId=operation_id,
        entries=entries,
        totals=_host_write_totals(entries),
        observation=_host_write_observation(
            namespace,
            record,
            entries,
            _folder_operation_ledger.office_host_writes_last_recorded_at(operation_id),
        ),
    )


async def _record_host_writes(
    namespace: str, operation_id: str, request: HostWritesRequest
) -> HostWritesResponse:
    """端上补报一次宿主观测。**只追加**：不改执行状态、不推进 revision。

    这条通路是观测，不是恢复点：它失败只会少一条证据（端上是 best-effort），
    绝不能挡住写入或回执。真正能证明"写了"的仍是账本动作与回读，而不是这里。
    """
    record = await run_in_threadpool(_host_write_record, namespace, operation_id)
    if record is None:
        raise service_error(
            404,
            "EXECUTION_NOT_FOUND",
            "未找到这次执行记录；上报不会创建新的写入任务。",
            retryable=False,
        )
    if request.ownerToken is not None and request.ownerToken != record.owner_token:
        # 另一个执行者不许往别人的账本里写字（哪怕是计数）。
        raise service_error(
            409,
            "HOST_WRITES_REJECTED",
            "这次上报不属于当前执行者；未记录。",
            retryable=False,
        )
    await run_in_threadpool(
        _folder_operation_ledger.append_office_host_writes,
        operation_id,
        [entry.model_dump(mode="json", exclude_none=True) for entry in request.entries],
    )
    # 追加之后再读一次账本：上报与"账本刚推进完动作"可能交错，边界要按最新现场算。
    fresh = await run_in_threadpool(_host_write_record, namespace, operation_id)
    return await run_in_threadpool(
        _host_writes_response, namespace, fresh or record
    )


async def _host_writes_summary(namespace: str, operation_id: str) -> HostWritesResponse:
    record = await run_in_threadpool(_host_write_record, namespace, operation_id)
    if record is None:
        raise service_error(
            404,
            "EXECUTION_NOT_FOUND",
            "未找到这次执行记录。",
            retryable=False,
        )
    return await run_in_threadpool(_host_writes_response, namespace, record)


@app.post(
    "/api/office/executions/{operation_id}/host-writes",
    response_model=HostWritesResponse,
)
async def record_office_host_writes(
    operation_id: str, request: HostWritesRequest
) -> HostWritesResponse:
    return await _record_host_writes("office", operation_id, request)


@app.get(
    "/api/office/executions/{operation_id}/host-writes",
    response_model=HostWritesResponse,
)
async def office_host_writes(operation_id: str) -> HostWritesResponse:
    return await _host_writes_summary("office", operation_id)


@app.post(
    "/api/wps/executions/{operation_id}/host-writes",
    response_model=HostWritesResponse,
)
async def record_wps_host_writes(
    operation_id: str, request: HostWritesRequest
) -> HostWritesResponse:
    return await _record_host_writes("wps", operation_id, request)


@app.get(
    "/api/wps/executions/{operation_id}/host-writes",
    response_model=HostWritesResponse,
)
async def wps_host_writes(operation_id: str) -> HostWritesResponse:
    return await _host_writes_summary("wps", operation_id)


@app.post(
    "/api/wps/executions/register",
    response_model=WpsExecutionStateResponse,
)
async def register_wps_execution(
    request: WpsExecutionRegisterRequest,
) -> WpsExecutionStateResponse:
    _validate_wps_recovery_descriptor(request)
    try:
        record, _created = await run_in_threadpool(
            _folder_operation_ledger.register_office_execution,
            request.operationId,
            _wps_request_fingerprint(request),
            plan=request.descriptor.model_dump(mode="json"),
            authorization={
                "authorizedSheetNames": request.authorizedSheetNames,
                "allowedExternalFiles": [],
                **({"taskOrigin":request.taskOrigin.model_dump()} if request.taskOrigin else {}),
            },
            workbook_identity=request.workbookIdentity,
            identity_prefix="wps-path:",
            task_id=request.taskId,
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=_created and record.status == "running")


@app.get(
    "/api/wps/executions/pending",
    response_model=PendingExecutionsResponse,
)
async def wps_pending_executions(
    workbookIdentity: str = "", limit: int | None = None
) -> PendingExecutionsResponse:
    """按**当前工作簿稳定身份**发现未完成执行（只读）。

    这是"完整退出宿主后仍能找回恢复入口"的后端入口：浏览器 `localStorage` 的索引
    降级为缓存，丢了也能从这里重新找到这次执行。

    三条不许放宽的边界：

    - **精确身份**：完整字符串相等；同名异路径、只有文件名、未保存簿一律 422；
    - **只读**：不认领、不补记、不推进 revision、不写单元格（连 `updated_at` 都不改）；
    - **只给入口**：响应里没有执行权令牌、单元格内容、恢复包正文或完整计划。

    后续仍走 `GET /api/wps/executions/{id}` + 材料水合 + 身份/授权/来源/现场复核，
    本端点**不**复制任何恢复判据。
    """

    return await _pending_executions("wps", workbookIdentity, limit)


@app.get(
    "/api/wps/executions/{operation_id}",
    response_model=WpsExecutionStateResponse,
)
async def wps_execution_status(operation_id: str) -> WpsExecutionStateResponse:
    try:
        record = await run_in_threadpool(
            _folder_operation_ledger.office_execution, operation_id
        )
    except Exception as error:
        raise _task_state_error(error) from error
    if record is None or not record.workbook_identity.startswith("wps-path:"):
        raise service_error(
            404,
            "WPS_EXECUTION_NOT_FOUND",
            "未找到这次 WPS 执行记录；查询不会创建新的写入任务。",
            retryable=False,
        )
    try:
        return _wps_state_payload(await run_in_threadpool(_wps_record, operation_id))
    except Exception as error:
        raise _wps_conflict(error) from error


@app.post(
    "/api/wps/executions/{operation_id}/actions/start",
    response_model=WpsExecutionStateResponse,
)
async def start_wps_action(
    operation_id: str, request: WpsActionStartRequest
) -> WpsExecutionStateResponse:
    try:
        evidence = _wps_evidence(operation_id, request.actionIndex, request.beforeSnapshot)
        record = await run_in_threadpool(
            _folder_operation_ledger.begin_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            action_index=request.actionIndex,
            before_snapshot=evidence,
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=True)


@app.post(
    "/api/wps/executions/{operation_id}/actions/complete",
    response_model=WpsExecutionStateResponse,
)
async def complete_wps_action(
    operation_id: str, request: WpsActionCompleteRequest
) -> WpsExecutionStateResponse:
    try:
        evidence = _wps_evidence(operation_id, request.actionIndex, request.checkpoint, after=True)
        record = await run_in_threadpool(
            _folder_operation_ledger.complete_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            action_index=request.actionIndex,
            checkpoint=evidence,
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=True)


@app.post(
    "/api/wps/executions/{operation_id}/suspend",
    response_model=WpsExecutionStateResponse,
)
async def suspend_wps_execution(
    operation_id: str, request: WpsExecutionSuspendRequest
) -> WpsExecutionStateResponse:
    try:
        _wps_record(operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.suspend_office_execution,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            # 请求体里的 `code` / `message` 就是**当时的真实原因**，原样落账。
            # 这里曾写死成 `WPS_WRITE_INTERRUPTED` / "WPS 写入中断，需要核对现场。"，
            # 于是 2026-11-01 WPS 公式 B 首轮在账本里只剩一句通用文案：事后查不出
            # 最初失败点（`bindRecoveryProbe` 的可恢复性闸），也分不清零写入与写了一半。
            # 判据一个字没变（仍要求 status=running + revision + ownerToken），只是不再
            # 覆盖调用方已经说清楚的原因。
            error={"code": request.code, "message": request.message},
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record)


async def _record_execution_disposition(
    operation_id: str, request: Any, identity_prefix: str
) -> Response:
    """记下"用户放弃/撤销了这次执行"（幂等，只写一列时间戳）。

    语义必须精确，别的一概不做：**不**推进 `revision`、**不**改 `status`、**不**动动作
    游标或在途动作、**不**删恢复材料 —— 那会毁掉下一次真正续跑的依据。它回答的问题是
    "用户做过什么"，不是"任务走到哪了"。

    记录不存在 / 身份前缀不属于本宿主 ⇒ 404（`EXECUTION_DISPOSITION_NOT_FOUND`）：
    绝不为了"留个痕"补建一条账本，也绝不让 Excel 的路径替 WPS 的记录作证。
    """

    record = await run_in_threadpool(
        _folder_operation_ledger.office_execution, operation_id
    )
    if record is None or not record.workbook_identity.startswith(identity_prefix):
        raise service_error(
            404,
            "EXECUTION_DISPOSITION_NOT_FOUND",
            "未找到这次执行记录；处置留痕不会创建或改写任何账本。",
            retryable=False,
        )
    await run_in_threadpool(
        _folder_operation_ledger.record_office_disposition,
        operation_id,
        request.disposition,
    )
    return Response(status_code=204)


@app.post(
    "/api/office/executions/{operation_id}/disposition",
    status_code=204,
)
async def record_office_execution_disposition(
    operation_id: str, request: OfficeExecutionDispositionRequest
) -> Response:
    return await _record_execution_disposition(operation_id, request, "url:")


@app.post(
    "/api/wps/executions/{operation_id}/disposition",
    status_code=204,
)
async def record_wps_execution_disposition(
    operation_id: str, request: WpsExecutionDispositionRequest
) -> Response:
    return await _record_execution_disposition(operation_id, request, "wps-path:")


async def _apply_execution_review_decision(
    operation_id: str, request: OfficeExecutionReviewRequest, identity_prefix: str
) -> tuple[str, OfficeExecutionRecord | None]:
    """把一次审阅决定（确认 / 放弃 / 撤销）落成账本里的持久事实。

    **这一层不做任何宿主动作**：不重放计划、不写单元格、不动恢复材料、不推进
    `revision`、不改 `status`。它只回答"用户处理过这次审阅没有"，以及"是哪一种
    处理"。这一点必须守住 —— 审阅决定的入口在刷新后会被重建，一旦在这里重放
    写入，用户每刷新一次就会多执行一遍原计划。

    与 `/disposition` 的分界：`review_state` 说**审阅处理完了没有**（待审阅 →
    已确认 / 已放弃 / 已撤销），`abandoned_at`/`undone_at` 说**撤销入口是不是
    已经被用掉了**。两件事各有各的写入点，互不代写：放弃/撤销的真实恢复流程在
    宿主侧跑完之后才由 `onRestored` 上报处置留痕，那之前谁也证明不了"已经回退"。

    记录不存在 / 身份前缀不属于本宿主 ⇒ 404：绝不为"留个审阅状态"补建账本，
    也绝不让 Excel 的路径替 WPS 的记录作答。
    """

    record = await run_in_threadpool(
        _folder_operation_ledger.office_execution, operation_id
    )
    if record is None or not record.workbook_identity.startswith(identity_prefix):
        raise service_error(
            404,
            "EXECUTION_REVIEW_NOT_FOUND",
            "未找到这次执行记录；审阅状态不会创建任何账本。",
            retryable=False,
        )
    if request.workbookIdentity is not None and request.workbookIdentity != record.workbook_identity:
        raise service_error(409, "EXECUTION_REVIEW_IDENTITY_MISMATCH", "当前工作簿与审阅记录不一致，未结束审阅。", retryable=False)
    outcome, updated = await run_in_threadpool(
        _folder_operation_ledger.apply_office_review_decision,
        operation_id,
        request.decision,
    )
    if outcome == "missing":
        raise service_error(
            404,
            "EXECUTION_REVIEW_NOT_FOUND",
            "未找到这次执行记录；审阅状态不会创建任何账本。",
            retryable=False,
        )
    if outcome == "conflict":
        # 不是"失败重试"，是"另一次处理已经生效"。把当前状态一起回给调用方，
        # 让界面能直接显示"这次审阅已经被处理成 XX"，而不是笼统报错。
        raise service_error(
            409,
            "EXECUTION_REVIEW_CONFLICT",
            "这次审阅已经按另一种方式处理过，本次决定未生效。",
            retryable=False,
        )
    # `applied` 与 `duplicate` 都是成功：重复上报（重试、双窗格各报一次）幂等，
    # 且 `duplicate` 不改写 `review_state_at` —— 那一列记的是"首次成立"。
    return outcome, updated or record


@app.post(
    "/api/office/executions/{operation_id}/review",
    response_model=OfficeExecutionStateResponse,
)
async def decide_office_execution_review(
    operation_id: str, request: OfficeExecutionReviewRequest
) -> OfficeExecutionStateResponse:
    _, record = await _apply_execution_review_decision(
        operation_id, request, "url:"
    )
    return _office_state_payload(record, include_owner=True)


@app.post(
    "/api/wps/executions/{operation_id}/review",
    response_model=WpsExecutionStateResponse,
)
async def decide_wps_execution_review(
    operation_id: str, request: OfficeExecutionReviewRequest
) -> WpsExecutionStateResponse:
    _, record = await _apply_execution_review_decision(
        operation_id, request, "wps-path:"
    )
    return _wps_state_payload(record)


@app.post(
    "/api/wps/executions/{operation_id}/dismiss-discovery",
    status_code=204,
)
async def dismiss_wps_execution_discovery(operation_id: str) -> Response:
    """清除「这条恢复提示」（只写发现处置元数据，幂等）。

    语义必须精确，别的一概不做：

    - **不**把执行标成完成、**不**删恢复材料、**不**改动作游标或在途动作、**不**推进
      `revision` —— 那会毁掉下一次真正续跑的依据；
    - 只记下处置时间，于是后端发现不会在重开后把同一条提示无限复活；
    - 该执行日后真有新变化（`updated_at` 前进），这条提示会重新出现 —— 那是新事实，
      不该被一次旧处置长期遮住。

    记录不存在就是 404：绝不为了"让提示消失"补建一条账本。
    """

    try:
        record = await run_in_threadpool(
            _folder_operation_ledger.office_execution, operation_id
        )
        if record is None or not record.workbook_identity.startswith("wps-path:"):
            raise service_error(
                404,
                "WPS_EXECUTION_NOT_FOUND",
                "未找到这次 WPS 执行记录；清除提示不会创建或改写任何账本。",
                retryable=False,
            )
        await run_in_threadpool(
            _folder_operation_ledger.dismiss_office_execution_discovery, operation_id
        )
    except Exception as error:
        if isinstance(error, HTTPException):
            raise
        raise _wps_conflict(error) from error
    return Response(status_code=204)


@app.post(
    "/api/wps/executions/{operation_id}/resume",
    response_model=WpsExecutionStateResponse,
)
async def resume_wps_execution(
    operation_id: str, request: WpsExecutionResumeRequest
) -> WpsExecutionStateResponse:
    try:
        await run_in_threadpool(_wps_record, operation_id)
        record = await run_in_threadpool(
            _folder_operation_ledger.claim_office_resume,
            operation_id,
            expected_revision=request.expectedRevision,
            require_idle=True,
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=True)


@app.post(
    "/api/wps/executions/{operation_id}/actions/reconcile",
    response_model=WpsExecutionStateResponse,
)
async def reconcile_wps_action(
    operation_id: str, request: WpsActionReconcileRequest
) -> WpsExecutionStateResponse:
    try:
        _wps_record(operation_id)
        evidence = _wps_evidence(operation_id, request.actionIndex, request.checkpoint, after=True) if request.checkpoint else None
        record = await run_in_threadpool(
            _folder_operation_ledger.reconcile_office_action,
            operation_id,
            expected_revision=request.expectedRevision,
            action_index=request.actionIndex,
            outcome=request.outcome,
            checkpoint=evidence,
            require_idle=True,
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=True)


@app.post(
    "/api/wps/executions/{operation_id}/complete",
    response_model=WpsExecutionStateResponse,
)
async def finish_wps_execution(
    operation_id: str, request: WpsExecutionFinishRequest
) -> WpsExecutionStateResponse:
    try:
        previous = _wps_record(operation_id)
        if request.result.actionCount != len(previous.plan["actions"]) or (
            request.result.cellCount is not None and request.result.cellCount != sum(
                action["cellCount"] for action in previous.plan["actions"]
            )
        ):
            raise ValueError("完成回执的动作或单元格计数与登记不一致")
        record = await run_in_threadpool(
            _folder_operation_ledger.finish_office_execution,
            operation_id,
            expected_revision=request.expectedRevision,
            owner_token=request.ownerToken,
            result=request.result.model_dump(mode="json", exclude_none=True),
            # 见 Office 侧同一条：审阅状态与回执同事务写入。
            review_state=_review_state_for_finish(request.result),
        )
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record)


def _recovery_package_error(error: Exception) -> HTTPException:
    """恢复包的状态错误必须**可区分**：缺失 / 过期 / 损坏 / 冲突 / 配额各有代号。

    合并成一个"不可用"会让界面无从说明"是该早点回来、该重新规划，还是本机空间不够"。
    消息只描述状态，绝不拼接正文（含单元格原值）。
    """

    if isinstance(error, RecoveryPackageMissing):
        return service_error(404, "RECOVERY_PACKAGE_MISSING", str(error), retryable=False)
    if isinstance(error, RecoveryPackageExpired):
        return service_error(410, "RECOVERY_PACKAGE_EXPIRED", str(error), retryable=False)
    if isinstance(error, RecoveryPackageCorrupt):
        return service_error(409, "RECOVERY_PACKAGE_CORRUPT", str(error), retryable=False)
    if isinstance(error, RecoveryPackageConflict):
        return service_error(409, "RECOVERY_PACKAGE_CONFLICT", str(error), retryable=False)
    if isinstance(error, RecoveryPackageQuota):
        return service_error(507, "RECOVERY_PACKAGE_QUOTA", str(error), retryable=False)
    if isinstance(error, RecoveryPackagePersistenceError):
        return service_error(507, "RECOVERY_PACKAGE_PERSISTENCE", str(error), retryable=False)
    if isinstance(error, RecoveryPackageError):
        return service_error(422, "RECOVERY_PACKAGE_INVALID", str(error), retryable=False)
    return _task_state_error(error)


def _assert_recovery_package_matches(record: OfficeExecutionRecord, package: ExecutionRecoveryPackage) -> None:
    """恢复包必须与**账本登记的同一次执行**对得上，否则拒绝保存。

    没有这道闸，任何本机进程都能把一份"看着像"的材料挂到别的执行身份上，恢复时
    就成了拿 A 任务的写前值去核 B 任务的原表。
    """

    descriptor = WpsRecoveryDescriptor.model_validate(record.plan)
    if record.task_id is None or package.taskId != record.task_id:
        raise RecoveryPackageError("恢复包与账本登记的任务身份不一致")
    if package.workbookIdentity != record.workbook_identity:
        raise RecoveryPackageError("恢复包与账本登记的工作簿身份不一致")
    if package.targetWorksheetEvidence != descriptor.targetWorksheetEvidence:
        raise RecoveryPackageError("恢复包与账本登记的目标工作表身份不一致")
    registered = sorted(record.authorization.get("authorizedSheetNames") or [])
    if sorted(package.authorizedSheetNames) != registered:
        raise RecoveryPackageError("恢复包与账本登记的授权范围不一致")
    expected = recovery_package_plan_fingerprint(
        [action.model_dump(include={"actionIndex", "type", "sheet", "range", "rowCount",
                                    "columnCount", "cellCount", "previewFingerprint",
                                    "expectedFingerprint"}) for action in descriptor.actions]
    )
    if package.planFingerprint != expected or len(package.actions) != len(descriptor.actions):
        raise RecoveryPackageError("恢复包与账本登记的计划不是同一版")


@app.put(
    "/api/execution-recovery/{operation_id}",
    response_model=ExecutionRecoveryPackageMaterial,
)
async def save_execution_recovery_package(
    operation_id: str, request: ExecutionRecoveryPackageWriteRequest
) -> ExecutionRecoveryPackageMaterial:
    """写前落盘：把不可变的原始恢复材料保存到本机数据目录。

    正文原样保存、原样读回，摘要由服务端按收到的字节算（不依赖浏览器的 WebCrypto）。
    这里不碰账本进度 —— 进度仍由 `office_executions` 的 CAS 语义管理。
    """

    body = request.packageJson.encode("utf-8")
    if len(body) != request.size:
        raise service_error(422, "RECOVERY_PACKAGE_INVALID", "恢复包字节数与请求不一致。", retryable=False)
    if len(body) > capability_int("taskRecovery", "recoveryPackageMaxBytes"):
        raise service_error(507, "RECOVERY_PACKAGE_QUOTA", "恢复包超过单任务容量上限。", retryable=False)
    try:
        record = await run_in_threadpool(_wps_record, operation_id)
    except Exception as error:
        raise _wps_conflict(error) from error
    try:
        package = ExecutionRecoveryPackage.model_validate_json(request.packageJson)
    except Exception:
        # Pydantic 的错误文本会回显被校验的输入片段（含单元格原值），一律换成固定文案。
        raise service_error(422, "RECOVERY_PACKAGE_INVALID", "恢复包正文未通过校验。", retryable=False) from None
    try:
        _assert_recovery_package_matches(record, package)
    except RecoveryPackageError as error:
        raise service_error(422, "RECOVERY_PACKAGE_INVALID", str(error), retryable=False) from None
    # 首次到期时间由账本记住：重复 PUT、读回水合、保留期清理都不许把它往后推。
    # 没有登记过就用"此刻 + 保留期"登记一次，之后只读。
    try:
        reserved = await run_in_threadpool(
            _folder_operation_ledger.reserve_recovery_package_expiry,
            operation_id,
            execution_recovery.default_expiry(),
        )
    except Exception as error:
        # Ledger failures must become a structured response with CORS headers.
        # An uncaught 500 is otherwise hidden by the browser as "Failed to fetch".
        raise _recovery_package_error(error) from error
    if reserved is None:
        raise service_error(409, "WPS_RECOVERY_CONFLICT", "未找到这次 WPS 执行记录", retryable=False)
    try:
        material = await run_in_threadpool(
            execution_recovery.save, operation_id, request.packageJson, reserved
        )
    except Exception as error:
        raise _recovery_package_error(error) from error
    return ExecutionRecoveryPackageMaterial(**material)


@app.get(
    "/api/execution-recovery/{operation_id}",
    response_model=ExecutionRecoveryPackageMaterial,
)
async def load_execution_recovery_package(operation_id: str) -> ExecutionRecoveryPackageMaterial:
    """读回恢复包。只读：不延长有效期、不新建材料、不推进账本。"""

    try:
        record = await run_in_threadpool(_wps_record, operation_id)
    except Exception as error:
        raise _wps_conflict(error) from error
    try:
        embedded = await run_in_threadpool(_folder_operation_ledger.continuation_package,operation_id)
        if embedded:
            from datetime import datetime, timezone
            expiry = datetime.fromisoformat(embedded["recovery_package_expires_at"].replace("Z","+00:00"))
            if expiry <= datetime.now(timezone.utc):
                raise service_error(410,"RECOVERY_PACKAGE_EXPIRED","本机恢复包已超过保留期。",retryable=False)
            body = embedded["continuation_package_json"]
            material = {"operationId":operation_id,"packageJson":body,"digest":hashlib.sha256(body.encode("utf-8")).hexdigest(),
                "size":len(body.encode("utf-8")),"createdAt":datetime.fromtimestamp(embedded["created_at"],timezone.utc).isoformat(),"savedAt":datetime.fromtimestamp(embedded["created_at"],timezone.utc).isoformat(),
                "expiresAt":embedded["recovery_package_expires_at"]}
        else:
            material = await run_in_threadpool(execution_recovery.load, operation_id)
    except Exception as error:
        raise _recovery_package_error(error) from error
    try:
        _assert_recovery_package_matches(record, ExecutionRecoveryPackage.model_validate_json(material["packageJson"]))
    except Exception:
        raise service_error(409, "RECOVERY_PACKAGE_CORRUPT", "本机恢复材料与账本登记不一致。",
                            retryable=False) from None
    return ExecutionRecoveryPackageMaterial(**material)


@app.delete("/api/execution-recovery/{operation_id}", status_code=204)
async def delete_execution_recovery_package(operation_id: str) -> Response:
    """终态回收：任务真的结束（原表已回到执行前）后删掉本机恢复材料。

    **不是**执行成功后的清理：那时审阅、核对、放弃都还要用这份材料，提前删掉等于把
    "完整退出宿主仍可继续"刚刚修好的能力再砸掉一次。不存在即幂等成功。

    删之前先把"是哪一份"记进账本（U5，2026-10-30）：材料一删就没得算了，之后任何
    "当时那份材料是不是这一份"的回答都只能是推断。**顺序不能反** —— 先留痕、再删除；
    拿不到留痕就不删（返回 503，材料留着随保留期到期），绝不出现"材料没了还没证据"。
    这与 `disposition` 的口径正好相反：那边必须等宿主恢复**成功之后**才写（没恢复就不许
    说撤销了），这边必须在删除**之前**写（删完就无从取证）。两条别互相照抄。

    两个**不同**的事实，别混成一句"删掉了"：

    - `retired_at`（+ 指纹、字节数）：删前记下"要删的是这一份"，**只是记录**；
    - `removed_at`：`remove()` 报告**真的删掉了**之后才写，**才是删除确认**。
      所以"落账成功、删除失败"在账本里读得出来（前者有值、后者为空），
      而只有两者都有才能宣称"那一份确实被删掉了"。
    """

    try:
        record = await run_in_threadpool(_wps_record, operation_id)
    except Exception as error:
        raise _wps_conflict(error) from error
    embedded = await run_in_threadpool(_folder_operation_ledger.continuation_package, operation_id)
    if embedded:
        try:
            await run_in_threadpool(_folder_operation_ledger.remove_continuation_package, operation_id)
        except Exception as error:
            raise _wps_conflict(error) from error
        return Response(status_code=204)
    material = await run_in_threadpool(execution_recovery.raw_digest, operation_id)
    if material is not None:
        digest, size = material
        try:
            await run_in_threadpool(
                _folder_operation_ledger.record_recovery_package_retirement,
                operation_id,
                digest,
                size,
            )
        except Exception as error:
            logger.exception("恢复材料回收留痕不可用")
            raise service_error(
                503,
                "RECOVERY_PACKAGE_RETIREMENT_UNRECORDED",
                "无法留下这次材料回收的留痕，已停止删除；材料仍在，会随保留期到期清理。",
                retryable=True,
            ) from error
    try:
        removed = await run_in_threadpool(execution_recovery.remove, operation_id)
    except Exception as error:
        # 落账已经发生、删除失败：账本留下的是"记了要删的是哪一份"，`removed_at` 仍为空。
        # 这正是"两个事实"的意义 —— 不能因为 `retired_at` 有值就说删掉了。
        raise _recovery_package_error(error) from error
    if removed:
        try:
            await run_in_threadpool(
                _folder_operation_ledger.mark_recovery_package_removed, operation_id
            )
        except Exception as error:
            # 文件已经删了、回不来；不假装 204，也不假装"没删"：如实说"删了但没记下确认"。
            logger.exception("恢复材料删除确认不可用")
            raise service_error(
                503,
                "RECOVERY_PACKAGE_REMOVAL_UNRECORDED",
                "材料已删除，但未能记下删除确认；账本里这一行的删除确认时间为空，请按未确认处理。",
                retryable=True,
            ) from error
    return Response(status_code=204)


@app.post("/api/folders/select", response_model=FolderCatalog | None)
async def select_folder() -> FolderCatalog | None:
    catalog = await run_in_threadpool(select_and_scan_folder)
    if catalog is not None:
        try:
            await run_in_threadpool(_register_work_directory, catalog.folderPath)
        except Exception as error:
            raise _task_state_error(error) from error
    return catalog


@app.post("/api/folders/scan", response_model=FolderCatalog)
async def scan_folder_endpoint(request: FolderScanRequest) -> FolderCatalog:
    """按路径扫描文件夹（不弹对话框），供前端在会话丢失后静默重建。"""
    try:
        catalog = await run_in_threadpool(scan_folder_by_path, request.folderPath)
        await run_in_threadpool(_register_work_directory, catalog.folderPath)
        return catalog
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_DATA_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/refresh", response_model=FolderCatalog)
async def refresh_folder_endpoint(
    request: FolderRefreshRequest,
) -> FolderCatalog:
    try:
        return await run_in_threadpool(refresh_folder, request.sessionId)
    except ValueError as error:
        raise service_error(
            422, "FOLDER_DATA_ERROR", str(error), retryable=True
        ) from error


@app.get(
    "/api/folders/recovery/directories",
    response_model=ManagedFolderRecoveryDirectoriesResponse,
)
async def managed_folder_recovery_directories(
) -> ManagedFolderRecoveryDirectoriesResponse:
    try:
        records = await run_in_threadpool(_scan_registered_work_directories)
    except Exception as error:
        raise _task_state_error(error) from error
    return ManagedFolderRecoveryDirectoriesResponse(
        directories=[
            _managed_directory_view(record)
            for record in records
            if record.status != "removed"
        ]
    )


@app.delete("/api/folders/recovery/directories/{directory_id}")
async def remove_managed_folder_recovery_directory(
    directory_id: str,
) -> dict[str, object]:
    if len(directory_id) != 64 or any(
        character not in "0123456789abcdef" for character in directory_id
    ):
        raise service_error(
            422, "INVALID_REQUEST", "工作目录标识无效。", retryable=False
        )
    try:
        removed = await run_in_threadpool(
            _folder_operation_ledger.remove_directory, directory_id
        )
    except Exception as error:
        raise _task_state_error(error) from error
    if not removed:
        raise service_error(
            404,
            "MANAGED_DIRECTORY_NOT_FOUND",
            "未找到已登记的工作目录。",
            retryable=False,
        )
    return {"directoryId": directory_id, "removed": True}


@app.post(
    "/api/folders/recovery/restore",
    response_model=FolderManagedRecoveryResponse,
)
async def restore_managed_folder_recovery(
    request: FolderManagedRecoveryRequest,
) -> FolderManagedRecoveryResponse:
    try:
        directory = await run_in_threadpool(
            _folder_operation_ledger.managed_directory, request.directoryId
        )
    except Exception as error:
        raise _task_state_error(error) from error
    if directory is None or directory.status == "removed":
        raise service_error(
            404,
            "MANAGED_DIRECTORY_NOT_FOUND",
            "未找到已登记的工作目录，请重新选择原目录。",
            retryable=False,
        )
    if directory.status != "active":
        raise service_error(
            409,
            "MANAGED_DIRECTORY_UNAVAILABLE",
            directory.last_error or "原工作目录当前不可用，请重新选择并核对。",
            retryable=False,
        )

    recovery_fingerprint = hashlib.sha256(
        json.dumps(
            {
                "directoryId": request.directoryId,
                "undoId": request.undoId,
                "expectedRevision": request.expectedRevision,
                "direction": "restore_before",
            },
            sort_keys=True,
            separators=(",", ":"),
        ).encode("utf-8")
    ).hexdigest()
    try:
        operation, created = await run_in_threadpool(
            _folder_operation_ledger.register,
            request.operationId,
            recovery_fingerprint,
            work_directory=directory.path,
            plan_id=f"recovery:{request.undoId}",
        )
    except ExpiredOperationError as error:
        raise service_error(
            410,
            "OPERATION_EXPIRED",
            "这个恢复操作已超过保留期，不能用原标识重新执行。请刷新恢复列表后重新确认。",
            retryable=False,
        ) from error
    except Exception as error:
        raise _task_state_error(error) from error
    if operation.request_fingerprint != recovery_fingerprint:
        raise service_error(
            409,
            "OPERATION_ID_CONFLICT",
            "这个恢复操作标识已用于其他请求，请刷新恢复列表。",
            retryable=False,
        )
    if operation.status == "completed" and operation.result is not None:
        return FolderManagedRecoveryResponse.model_validate(operation.result)
    if not created and operation.status == "running":
        # 相同恢复身份允许可重入：若上一请求仍在执行，文件夹排他锁会返回 busy；
        # 若文件已恢复但完成事务未提交，效果核对会识别执行前指纹并补记完成状态。
        pass
    elif operation.status in {"failed", "needs_reconciliation"}:
        try:
            operation = await run_in_threadpool(
                _folder_operation_ledger.reopen_for_recovery,
                request.operationId,
                recovery_fingerprint,
            )
        except Exception as error:
            raise _task_state_error(error) from error
    elif operation.status != "running":
        raise service_error(
            409,
            "RECOVERY_OPERATION_CONFLICT",
            "恢复操作状态已变化，请刷新后核对。",
            retryable=False,
        )

    try:
        restored = await run_in_threadpool(
            restore_managed_folder_backup,
            Path(directory.path),
            undo_id=request.undoId,
            expected_revision=request.expectedRevision,
            recovery_operation_id=request.operationId,
        )
    except FolderWriteBusyError as error:
        raise service_error(
            409, "RECOVERY_OPERATION_BUSY", str(error), retryable=True
        ) from error
    except (OSError, ValueError, RuntimeError) as error:
        error_payload = {
            "status": 409,
            "code": "RECOVERY_REQUIRES_RECONCILIATION",
            "message": str(error),
            "retryable": False,
        }
        try:
            await run_in_threadpool(
                _folder_operation_ledger.finish,
                request.operationId,
                status="needs_reconciliation",
                error=error_payload,
                undo_id=request.undoId,
            )
        except Exception:
            logger.exception(
                "无法持久提交恢复待核对状态 operation_id=%s", request.operationId
            )
        raise service_error(
            409,
            "RECOVERY_REQUIRES_RECONCILIATION",
            str(error),
            retryable=False,
        ) from error

    response = FolderManagedRecoveryResponse(
        operationId=request.operationId,
        undoId=request.undoId,
        status="completed",
        filesRestored=restored.filesRestored,
        alreadyRestored=not restored.filesRestored,
    )
    payload = response.model_dump(mode="json")
    try:
        await run_in_threadpool(
            _folder_operation_ledger.finish,
            request.operationId,
            status="completed",
            result=payload,
            undo_id=request.undoId,
        )
    except Exception as error:
        try:
            persisted = await run_in_threadpool(
                _folder_operation_ledger.get, request.operationId
            )
        except Exception:
            persisted = None
        if (
            persisted is not None
            and persisted.status == "completed"
            and persisted.result is not None
        ):
            return FolderManagedRecoveryResponse.model_validate(persisted.result)
        raise _task_state_error(error) from error
    return response


@app.post("/api/folders/admission", response_model=FolderAdmissionResponse)
async def folder_admission(request: FolderAdmissionRequest) -> FolderAdmissionResponse:
    try:
        return await run_in_threadpool(check_folder_admission, request)
    except ValueError as error:
        raise service_error(422, "FOLDER_SESSION_LOST", "文件夹会话已失效，请重新选择文件夹", retryable=True) from error


@app.post("/api/folders/snapshot", response_model=WorkbookSnapshot)
async def folder_snapshot(request: FolderSnapshotRequest) -> WorkbookSnapshot:
    try:
        snapshot = await run_in_threadpool(create_folder_snapshot, request)
        return snapshot
    except ValueError as error:
        raise service_error(
            422, "FOLDER_DATA_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/execute", response_model=FolderExecuteResponse)
async def folder_execute(request: FolderExecuteRequest) -> FolderExecuteResponse:
    raise service_error(
        409,
        "IDEMPOTENT_EXECUTION_REQUIRED",
        "此兼容入口不再接受写入；请使用带稳定 operationId 的流式执行入口。",
        retryable=False,
    )


@app.post("/api/folders/execute/stream")
async def folder_execute_stream(request: FolderExecuteRequest) -> StreamingResponse:
    """流式执行文件夹计划；同一 operationId 只执行一次并可重连追赶事件。"""
    operation_id = request.operationId
    if operation_id is None:
        raise service_error(
            422,
            "INVALID_REQUEST",
            "文件夹流式执行缺少 operationId。",
            retryable=False,
        )
    request_fingerprint = _folder_request_fingerprint(request)
    async with _folder_operations_lock:
        _prune_folder_operations(time.time())
        state = _folder_operations.get(operation_id)
        if state is not None and state.request_fingerprint != request_fingerprint:
            raise service_error(
                409,
                "OPERATION_ID_CONFLICT",
                "这个 operationId 已用于另一份执行请求，请重新生成操作标识。",
                retryable=False,
            )
        if state is None:
            try:
                existing_record = _folder_operation_ledger.get(operation_id)
            except Exception as error:
                raise _task_state_error(error) from error
            if existing_record is None:
                try:
                    expired_fingerprint = _folder_operation_ledger.expired_fingerprint(
                        operation_id
                    )
                except Exception as error:
                    raise _task_state_error(error) from error
                if expired_fingerprint is not None:
                    raise service_error(
                        410,
                        "OPERATION_EXPIRED",
                        "这个执行任务已超过结果保留期；为避免重复写入，不会重新创建执行。",
                        retryable=False,
                    )
            if existing_record is not None:
                if existing_record.request_fingerprint != request_fingerprint:
                    raise service_error(
                        409,
                        "OPERATION_ID_CONFLICT",
                        "这个 operationId 已用于另一份执行请求，请重新生成操作标识。",
                        retryable=False,
                    )
                if existing_record.status in {"completed", "failed"}:
                    try:
                        state = _folder_state_from_record(existing_record)
                    except Exception as error:
                        raise _task_state_error(error) from error
                    _folder_operations[operation_id] = state
                else:
                    raise service_error(
                        409,
                        "OPERATION_REQUIRES_RECONCILIATION",
                        "上次执行没有留下可确认的完成状态。为避免重复写入，已停止自动重试，请先核对任务。",
                        retryable=False,
                    )
        if state is None:
            max_operations = capability_int(
                "progress", "folderMaxPendingOperations"
            )
            if len(_folder_operations) >= max_operations:
                completed = sorted(
                    (
                        (key, value)
                        for key, value in _folder_operations.items()
                        if value.status != "running"
                    ),
                    key=lambda item: item[1].created_at,
                )
                for key, _value in completed:
                    if len(_folder_operations) < max_operations:
                        break
                    _folder_operations.pop(key, None)
            if len(_folder_operations) >= max_operations:
                raise service_error(
                    429,
                    "TOO_MANY_OPERATIONS",
                    "当前文件夹执行任务过多，请稍后重试。",
                    retryable=True,
                )
            try:
                work_directory = str(folder_session_root(request.sessionId))
            except ValueError as error:
                raise service_error(
                    422, "FOLDER_DATA_ERROR", str(error), retryable=True
                ) from error
            try:
                record, created = _folder_operation_ledger.register(
                    operation_id,
                    request_fingerprint,
                    work_directory=work_directory,
                    session_id=request.sessionId,
                    plan_id=request.plan.id,
                )
            except ExpiredOperationError as error:
                raise service_error(
                    410,
                    "OPERATION_EXPIRED",
                    "这个执行任务已超过结果保留期；为避免重复写入，不会重新创建执行。",
                    retryable=False,
                ) from error
            except Exception as error:
                raise _task_state_error(error) from error
            if record.request_fingerprint != request_fingerprint:
                raise service_error(
                    409,
                    "OPERATION_ID_CONFLICT",
                    "这个 operationId 已用于另一份执行请求，请重新生成操作标识。",
                    retryable=False,
                )
            if created:
                checkpoint_supported = (
                    len(request.plan.actions) == 1
                    and request.plan.actions[0].type == "splitGroupAggregate"
                )
                if checkpoint_supported:
                    try:
                        authorization = folder_execution_context(request)
                        record = _folder_operation_ledger.save_execution_context(
                            operation_id,
                            request=request.model_dump(
                                mode="json", exclude={"afterSequence"}, exclude_none=True
                            ),
                            authorization=authorization,
                        )
                    except Exception as error:
                        raise _task_state_error(error) from error
                state = _FolderOperationState(
                    request_fingerprint=request_fingerprint,
                    created_at=record.created_at,
                )
                _folder_operations[operation_id] = state
                state.task = asyncio.create_task(
                    _run_folder_operation(operation_id, state, request)
                )
            elif record.status in {"completed", "failed"}:
                try:
                    state = _folder_state_from_record(record)
                except Exception as error:
                    raise _task_state_error(error) from error
                _folder_operations[operation_id] = state
            else:
                raise service_error(
                    409,
                    "OPERATION_REQUIRES_RECONCILIATION",
                    "上次执行没有留下可确认的完成状态。为避免重复写入，已停止自动重试，请先核对任务。",
                    retryable=False,
                )

    async def generate() -> AsyncIterator[str]:
        event_index = min(request.afterSequence, len(state.events))
        heartbeat_seconds = capability_int("progress", "heartbeatSeconds")
        while True:
            heartbeat = False
            async with state.condition:
                if event_index >= len(state.events) and state.status == "running":
                    try:
                        await asyncio.wait_for(
                            state.condition.wait(), timeout=heartbeat_seconds
                        )
                    except TimeoutError:
                        heartbeat = True
                pending = state.events[event_index:]
                event_index = len(state.events)
                status = state.status
                result = state.result
                error = state.error
            for event in pending:
                yield _sse_frame("progress", event)
            if status == "completed" and result is not None:
                yield _sse_frame("result", result)
                return
            if status in {"failed", "needs_reconciliation"} and error is not None:
                yield _sse_frame("error", error)
                return
            if heartbeat and not pending:
                yield ": heartbeat\n\n"

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.get("/api/folders/execute/status")
async def folder_execute_status(operationId: str) -> dict[str, Any]:
    """返回持久文件夹操作状态；查询本身绝不创建执行。"""
    async with _folder_operations_lock:
        _prune_folder_operations(time.time())
        state = _folder_operations.get(operationId)
        if state is None:
            try:
                record = _folder_operation_ledger.get(operationId)
            except Exception as error:
                raise _task_state_error(error) from error
            if record is None:
                try:
                    expired_fingerprint = _folder_operation_ledger.expired_fingerprint(
                        operationId
                    )
                except Exception as error:
                    raise _task_state_error(error) from error
                if expired_fingerprint is not None:
                    raise service_error(
                        410,
                        "OPERATION_EXPIRED",
                        "这个执行任务已超过结果保留期；查询不会创建新的执行。",
                        retryable=False,
                    )
                raise service_error(
                    404,
                    "OPERATION_NOT_FOUND",
                    "未找到该文件夹执行任务；查询不会创建新的执行。",
                    retryable=False,
                )
            try:
                state = _folder_state_from_record(record)
            except Exception as error:
                raise _task_state_error(error) from error
            if state.status == "running":
                state.status = "needs_reconciliation"
                state.error = {
                    "status": 409,
                    "code": "OPERATION_REQUIRES_RECONCILIATION",
                    "message": "执行现场已不在当前进程中，需要核对后才能继续。",
                    "retryable": False,
                }
        try:
            persisted = _folder_operation_ledger.get(operationId)
            checkpoint = _folder_operation_ledger.checkpoint(operationId)
        except Exception as error:
            raise _task_state_error(error) from error
        checkpoint_stage = (
            str(checkpoint.payload.get("stage")) if checkpoint is not None else None
        )
        resume_summary: dict[str, object] = {
            "canResume": False,
            "reason": None,
        }
        resume_candidate = (
            state.task is None
            and state.status in {"running", "needs_reconciliation"}
            and checkpoint_stage in {"publish_prepared", "publishing", "published"}
        )
        if resume_candidate and persisted is not None and checkpoint is not None:
            if persisted.authorization is None:
                resume_summary["reason"] = "任务缺少原授权现场"
            else:
                try:
                    resume_summary = folder_resume_checkpoint_summary(
                        operationId,
                        persisted.authorization,
                        checkpoint.payload,
                    )
                except Exception as error:
                    logger.warning(
                        "核对文件夹任务续跑条件失败 operation_id=%s: %s",
                        operationId,
                        error,
                    )
                    resume_summary = {
                        "canResume": False,
                        "reason": "恢复资料当前无法安全核对",
                    }
        return {
            "operationId": operationId,
            "status": state.status,
            "lastSequence": state.sequence,
            "result": state.result,
            "error": state.error,
            "revision": persisted.revision if persisted is not None else None,
            "canResume": bool(resume_summary.get("canResume")),
            "checkpointStage": checkpoint_stage,
            "resumeReason": resume_summary.get("reason"),
            "resumeFilesApplied": resume_summary.get("filesApplied"),
            "resumeFilesPending": resume_summary.get("filesPending"),
        }


@app.post("/api/folders/execute/resume/stream")
async def folder_execute_resume_stream(
    request: FolderExecutionResumeRequest,
) -> StreamingResponse:
    """Explicitly continue a durable folder publish from its last safe boundary."""

    operation_id = request.operationId
    async with _folder_operations_lock:
        active = _folder_operations.get(operation_id)
        if active is not None and active.task is not None and not active.task.done():
            raise service_error(
                409,
                "OPERATION_STILL_RUNNING",
                "该任务仍在当前进程中执行，不能同时发起续跑。",
                retryable=True,
            )
        try:
            existing = _folder_operation_ledger.get(operation_id)
            checkpoint = _folder_operation_ledger.checkpoint(operation_id)
        except Exception as error:
            raise _task_state_error(error) from error
        if existing is None:
            raise service_error(
                404, "OPERATION_NOT_FOUND", "未找到可续跑的任务。", retryable=False
            )
        if existing.status == "completed":
            state = _folder_state_from_record(existing)
            _folder_operations[operation_id] = state
        else:
            if existing.revision != request.expectedRevision:
                raise service_error(
                    409,
                    "RESUME_CLAIM_CONFLICT",
                    "任务状态已变化，请刷新后再决定是否继续。",
                    retryable=True,
                )
            if checkpoint is None:
                raise service_error(
                    409,
                    "CHECKPOINT_NOT_AVAILABLE",
                    "该任务没有留下可验证的安全断点，不能续跑。",
                    retryable=False,
                )
            if existing.authorization is None:
                raise service_error(
                    409,
                    "RESUME_CONTEXT_NOT_AVAILABLE",
                    "该任务缺少原授权现场，不能安全续跑。",
                    retryable=False,
                )
            try:
                resume_summary = folder_resume_checkpoint_summary(
                    operation_id,
                    existing.authorization,
                    checkpoint.payload,
                )
            except Exception as error:
                raise service_error(
                    409,
                    "RESUME_RECONCILIATION_FAILED",
                    f"恢复资料当前无法安全核对：{error}",
                    retryable=False,
                ) from error
            if not bool(resume_summary.get("canResume")):
                raise service_error(
                    409,
                    "RESUME_NOT_SAFE",
                    str(resume_summary.get("reason") or "当前文件状态不允许继续任务。"),
                    retryable=False,
                )
            try:
                claimed = _folder_operation_ledger.claim_for_resume(
                    operation_id, expected_revision=request.expectedRevision
                )
            except RuntimeError as error:
                raise service_error(
                    409, "RESUME_CLAIM_CONFLICT", str(error), retryable=True
                ) from error
            state = _folder_state_from_record(claimed)
            _folder_operations[operation_id] = state
            state.task = asyncio.create_task(
                _run_folder_resume(operation_id, state, claimed, checkpoint.payload)
            )

    async def generate() -> AsyncIterator[str]:
        event_index = min(request.afterSequence, len(state.events))
        heartbeat_seconds = capability_int("progress", "heartbeatSeconds")
        while True:
            heartbeat = False
            async with state.condition:
                if event_index >= len(state.events) and state.status == "running":
                    try:
                        await asyncio.wait_for(
                            state.condition.wait(), timeout=heartbeat_seconds
                        )
                    except TimeoutError:
                        heartbeat = True
                pending = state.events[event_index:]
                event_index = len(state.events)
                status = state.status
                result = state.result
                error = state.error
            for event in pending:
                yield _sse_frame("progress", event)
            if status == "completed" and result is not None:
                yield _sse_frame("result", result)
                return
            if status in {"failed", "needs_reconciliation"} and error is not None:
                yield _sse_frame("error", error)
                return
            if heartbeat and not pending:
                yield ": heartbeat\n\n"

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.post("/api/folders/undo", response_model=FolderUndoResponse)
async def folder_undo(request: FolderUndoRequest) -> FolderUndoResponse:
    try:
        return await run_in_threadpool(undo_folder_execution, request)
    except (OSError, ValueError, RuntimeError) as error:
        raise service_error(
            422, "FOLDER_UNDO_ERROR", str(error), retryable=True
        ) from error


@app.get("/api/folders/backups", response_model=FolderBackupsResponse)
async def folder_backups(
    sessionId: str | None = None, folderPath: str | None = None
) -> FolderBackupsResponse:
    """列备份。sessionId 与 folderPath 二选一：前者带撤销能力，后者只读。"""
    try:
        response = await run_in_threadpool(list_folder_backups, sessionId, folderPath)
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_ERROR", str(error), retryable=True
        ) from error
    try:
        await run_in_threadpool(_register_work_directory, response.folderPath)
    except Exception:
        # 目录索引只负责重启发现；索引暂时不可写时不应阻断普通备份查看和导出。
        logger.exception("打开备份管理时无法登记工作目录 path=%s", response.folderPath)
    return response


@app.post("/api/folders/backups/open", response_model=FolderBackupOpenResponse)
async def folder_backup_open(
    request: FolderBackupOpenRequest,
) -> FolderBackupOpenResponse:
    try:
        return await run_in_threadpool(
            open_folder_backup_directory, request.directoryToken
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_OPEN_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/backups/export", response_model=FolderBackupExportResponse)
async def folder_backup_export(
    request: FolderBackupExportRequest,
) -> FolderBackupExportResponse:
    try:
        return await run_in_threadpool(
            export_folder_backup,
            request.sessionId,
            request.undoId,
            backup_management_token=request.backupManagementToken,
            operation_id=request.operationId,
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/backups/delete", response_model=FolderBackupDeleteResponse)
async def folder_backup_delete(
    request: FolderBackupDeleteRequest,
) -> FolderBackupDeleteResponse:
    try:
        return await run_in_threadpool(
            delete_folder_backup,
            request.backupManagementToken,
            request.undoId,
            confirmed=request.confirmed,
            expected_revision=request.expectedRevision,
            expected_invalidated_undo_ids=request.expectedInvalidatedUndoIds,
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_DELETE_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/backups/pin", response_model=FolderBackupPinResponse)
async def folder_backup_pin(request: FolderBackupPinRequest) -> FolderBackupPinResponse:
    try:
        return await run_in_threadpool(
            set_folder_backup_pinned,
            request.backupManagementToken,
            request.undoId,
            pinned=request.pinned,
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_PIN_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/backups/cleanup", response_model=FolderBackupCleanupResponse)
async def folder_backup_cleanup(
    request: FolderBackupCleanupRequest,
) -> FolderBackupCleanupResponse:
    try:
        return await run_in_threadpool(
            cleanup_folder_backups,
            request.sessionId,
            backup_management_token=request.backupManagementToken,
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_ERROR", str(error), retryable=True
        ) from error


@app.post(
    "/api/folders/backups/legacy/collect",
    response_model=FolderLegacyCollectResponse,
)
async def folder_backup_collect_legacy(
    request: FolderLegacyCollectRequest,
) -> FolderLegacyCollectResponse:
    try:
        return await run_in_threadpool(
            collect_legacy_folder_backups,
            request.sessionId,
            confirmed=request.confirmed,
            backup_management_token=request.backupManagementToken,
        )
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_BACKUP_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/folders/query", response_model=DataToolResult)
async def folder_query(request: FolderQueryRequest) -> DataToolResult:
    try:
        return await run_in_threadpool(query_folder_data, request)
    except (OSError, ValueError) as error:
        raise service_error(
            422, "FOLDER_DATA_TOOL_ERROR", str(error), retryable=True
        ) from error


@app.post("/api/formulas/generate", response_model=GenerateFormulaResponse)
async def generate_native_formula(request: GenerateFormulaRequest) -> GenerateFormulaResponse:
    """/function 短链：根据描述和表格上下文生成原生 Excel 公式"""
    try:
        return await generate_formula(request)
    except ValueError as error:
        raise service_error(
            422, "FORMULA_GENERATION_ERROR", str(error), retryable=False
        ) from error
    except (
        LLMConnectError,
        LLMHTTPStatusError,
        LLMResponseError,
        LLMTimeoutError,
        LLMTransportError,
    ) as error:
        raise service_error(
            502, "MODEL_UNAVAILABLE", f"模型服务连接失败：{error}", retryable=True
        ) from error


@app.post(
    "/api/plan",
    response_model=AssistantResponse,
    response_model_exclude_none=True,
)
async def plan(request: PlanRequest) -> AssistantResponse:
    try:
        return _respect_read_only_goal(request, await create_plan(request))
    except (
        LLMConnectError,
        LLMHTTPStatusError,
        LLMResponseError,
        LLMTimeoutError,
        LLMTransportError,
    ) as error:
        raise HTTPException(status_code=502, detail=f"模型服务连接失败：{error}") from error
    except ValueError as error:
        raise service_error(
            422, "INVALID_REQUEST", str(error), retryable=False
        ) from error


@app.post("/api/plans/validate", response_model=AnalysisPlan)
async def validate_plan(request: PlanValidateRequest) -> AnalysisPlan:
    """校验并规范化一份手工编辑过的计划。

    保存编辑后的计划必须过这一关，返回的是**规范化之后**的计划（验收条件、
    去重后的 warnings 等都由 AnalysisPlan 的校验器重算）。前端不允许自己拼
    acceptanceCriteria —— 计划内容、liveness、指纹、验收条件这四样只要有两样
    对不上，就会出现「保存成功但执行时验证失败」这种最难查的沉默错。

    FastAPI 会在请求体不合法时直接返回 422 + Pydantic 的逐字段报错，正好是
    编辑器需要的反馈，所以这里不额外包装。
    """
    return request.plan


class PlanChatRequest(BaseModel):
    plan: AnalysisPlan
    message: str
    modelId: str | None = None


class PlanChatResponse(BaseModel):
    explanation: str
    modifiedPlan: AnalysisPlan


@app.post("/api/plans/chat-modify", response_model=PlanChatResponse)
async def plan_chat_modify(request: PlanChatRequest) -> PlanChatResponse:
    """AI 辅助修改计划。

    用户提供当前计划和自然语言描述，AI 返回修改建议和完整的新计划。
    """
    try:
        config = selected_model_config(request.modelId)
        explanation, modified_plan = await chat_modify_plan(
            current_plan=request.plan,
            user_message=request.message,
            connection=config,
            timeout=model_timeout_seconds(),
        )
        return PlanChatResponse(
            explanation=explanation,
            modifiedPlan=modified_plan
        )
    except (
        LLMTimeoutError,
        LLMConnectError,
        LLMHTTPStatusError,
        LLMTransportError,
        LLMResponseError,
    ) as error:
        status, code, message, retryable = _map_turn_error(error)
        raise service_error(status, code, message, retryable=retryable) from error
    except ValueError as error:
        raise service_error(
            422, "INVALID_PLAN_MODIFICATION", str(error), retryable=False
        ) from error


@app.post(
    "/api/intent/message",
    response_model=MessageUnderstandingResponse,
    response_model_exclude_none=True,
)
async def understand_message(request: MessageUnderstandingRequest, http_request: Request = None) -> MessageUnderstandingResponse:
    try:
        return await until_disconnected(check_message_understanding(
            request, config=selected_model_config(request.modelId)), http_request)
    except (ModelNotConfiguredError, ModelNotAvailableError, LLMTimeoutError, LLMConnectError,
            LLMHTTPStatusError, LLMTransportError, LLMResponseError) as error:
        status, code, message, retryable = _map_turn_error(error)
        raise service_error(status, code, message, retryable=retryable) from error


@app.post(
    "/api/intent",
    response_model=IntentCheckResponse,
    response_model_exclude_none=True,
)
async def intent(request: IntentCheckRequest, http_request: Request = None) -> IntentCheckResponse:
    try:
        return await until_disconnected(check_intent(
            request,
            config=selected_model_config(request.modelId),
        ), http_request)
    except (ModelNotConfiguredError, ModelNotAvailableError) as error:
        # 与 /api/turn、/api/turn/stream 走同一套映射：
        # 「没有可用模型」必须是可识别的稳定错误码，而不是泛化的 INVALID_REQUEST。
        # retryable 取映射结果（当前为 False —— 需要用户先去配置模型，
        # 原样重试不会成功；文案里已给出配置路径）。
        status, code, message, retryable = _map_turn_error(error)
        raise service_error(
            status, code, message, retryable=retryable
        ) from error
    except LLMTimeoutError as error:
        raise HTTPException(
            status_code=504,
            detail=(
                "模型意图识别超时。可以重试，或在 server/.env 中提高 "
                "AI_INTENT_TIMEOUT_SECONDS。"
            ),
        ) from error
    except LLMConnectError as error:
        raise HTTPException(
            status_code=502,
            detail="无法连接模型服务，请检查网络和 AI_BASE_URL。",
        ) from error
    except LLMHTTPStatusError as error:
        if error.usage_code:
            status, code, message, retryable = _map_turn_error(error)
            raise service_error(status, code, message, retryable=retryable) from error
        status = error.status_code
        if status == 429:
            raise HTTPException(
                status_code=503,
                detail=(
                    "模型服务当前繁忙（过载或限流），已自动重试多次仍未成功，"
                    "请稍候再重试。"
                ),
            ) from error
        if status >= 500:
            raise HTTPException(
                status_code=502,
                detail="模型服务暂时不可用（服务端错误），请稍候重试。",
            ) from error
        raise HTTPException(status_code=502, detail=str(error)) from error
    except (LLMTransportError, LLMResponseError) as error:
        if isinstance(error, LLMUsageLimitError):
            status, code, message, retryable = _map_turn_error(error)
            raise service_error(status, code, message, retryable=retryable) from error
        raise HTTPException(
            status_code=502,
            detail=f"模型意图识别连接失败：{error}",
        ) from error
    except ValueError as error:
        raise HTTPException(status_code=422, detail=str(error)) from error
    ManagedFolderRecoveryDirectoriesResponse,
    ManagedFolderRecoveryDirectory,


@app.post("/api/office/executions/{operation_id}/continue-copy", response_model=OfficeExecutionStateResponse)
async def continue_office_cell_copy(operation_id: str, request: OfficeCopyContinueRequest):
    registration = request.registration
    _validate_office_recovery_plan(registration)
    try:
        await run_in_threadpool(_require_office_namespace, operation_id)
        record, created = await run_in_threadpool(
            _folder_operation_ledger.handoff_cell_copy, operation_id,
            expected_revision=request.expectedRevision, successor_id=registration.operationId,
            request_fingerprint=_office_request_fingerprint(registration),
            plan=registration.plan.model_dump(mode="json"),
            authorization={"authorizedSheetNames":registration.authorizedSheetNames,"allowedExternalFiles":registration.allowedExternalFiles},
            workbook_identity=registration.workbookIdentity, no_write=request.noWrite)
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record, include_owner=created and record.status=="running")


@app.post("/api/wps/executions/{operation_id}/continue-copy", response_model=WpsExecutionStateResponse)
async def continue_wps_cell_copy(operation_id: str, request: WpsCopyContinueRequest):
    registration = request.registration
    _validate_wps_recovery_descriptor(registration)
    try:
        parent = _wps_record(operation_id)
        if parent.successor_operation_id:
            return _wps_state_payload(_wps_record(parent.successor_operation_id),include_owner=False)
        from dataclasses import replace
        try:
            package = ExecutionRecoveryPackage.model_validate_json(request.recoveryPackageJson)
        except Exception:
            raise RecoveryPackageError("后继恢复包格式无效；没有交接或写入。") from None
        if package.operationId != registration.operationId:
            raise RecoveryPackageError("后继恢复包执行身份不一致")
        _assert_recovery_package_matches(replace(parent,operation_id=registration.operationId,task_id=registration.taskId,
            plan=registration.descriptor.model_dump(mode="json",exclude_none=True),
            authorization={"authorizedSheetNames":registration.authorizedSheetNames}),package)
        record, created = await run_in_threadpool(
            _folder_operation_ledger.handoff_cell_copy, operation_id,
            expected_revision=request.expectedRevision, successor_id=registration.operationId,
            request_fingerprint=_wps_request_fingerprint(registration),
            plan=registration.descriptor.model_dump(mode="json", exclude_none=True),
            authorization={"authorizedSheetNames":registration.authorizedSheetNames},
            workbook_identity=registration.workbookIdentity, package_json=request.recoveryPackageJson,
            package_expiry=execution_recovery.default_expiry(), no_write=request.noWrite)
    except Exception as error:
        raise _wps_conflict(error) from error
    return _wps_state_payload(record, include_owner=created and record.status=="running")

@app.post("/api/{host}/executions/{operation_id}/restore-copy")
async def claim_copy_restore(host:str,operation_id:str,request:OfficeExecutionResumeRequest):
    try:
        if host=="office": _require_office_namespace(operation_id)
        elif host=="wps": _wps_record(operation_id)
        else: raise RuntimeError("宿主无效")
        record=await run_in_threadpool(_folder_operation_ledger.claim_copy_restore,operation_id,request.expectedRevision)
    except Exception as error:
        raise _office_conflict(error) from error
    return _office_state_payload(record,include_owner=True) if host=="office" else _wps_state_payload(record,include_owner=True)
