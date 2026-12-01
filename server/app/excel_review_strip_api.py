import json
import logging
import time

from fastapi import APIRouter, HTTPException, Request
from starlette.concurrency import run_in_threadpool

from .app_data import application_data_root
from .excel_review_strip import ExcelReviewStrip
from .excel_window_layout import WindowLayoutError
from .models import (ExcelReviewLayoutPrepareRequest, NativeReviewStripCommand, NativeReviewStripConfigure,
                     NativeReviewStripOpen, NativeReviewStripSession)

logger = logging.getLogger(__name__)


def record_failure(action: str, code: str, detail: dict | None = None) -> None:
    """把失败码落一行到本地日志。

    这类失败以前只有一行控制台日志：后端一重启、窗口一滚就没了，用户能提供的
    只剩界面上一句「未能载入」。失败必须留下可复查的证据 —— 折成泛化码时尤其
    需要阶段细节（`stage`/`step`/`error`/`hresult`/`rects`），否则「哪一步坏了」
    又只能靠猜。只写本机文件：不发响应、不带路径与标题。
    """
    try:
        directory = application_data_root() / 'logs'
        directory.mkdir(parents=True, exist_ok=True)
        record = {'utc': time.strftime('%Y-%m-%dT%H:%M:%S'), 'action': action, 'code': code}
        if detail:
            record['detail'] = detail
        line = json.dumps(record, ensure_ascii=False, default=str)
        with (directory / 'native-review-strip.jsonl').open('a', encoding='utf-8') as handle:
            handle.write(line + '\n')
    except Exception:  # noqa: BLE001 - 记日志失败不能改变响应
        logger.debug('native_review_strip log=unavailable', exc_info=True)


def _unclassified(exc: Exception) -> dict:
    """没归类的异常也要留下「是什么」。

    之前这类失败只留一个 `STRIP_UNAVAILABLE`：界面一句「未能载入」，日志一个泛化码，
    下一次仍然只能猜是哪一层坏了。只记类型名与有界数字 —— 不记消息、路径、标题。
    """
    hresult = getattr(exc, 'hresult', None)
    return {'error': type(exc).__name__, 'hresult': hresult if isinstance(hresult, int) else None}


def create_review_strip_router(layout, check_origin):
    router = APIRouter(prefix='/api/office/review-strip')
    strip = ExcelReviewStrip(layout)

    async def perform(request, action, method, *args):
        origin = check_origin(request)
        try:
            result = await run_in_threadpool(method, *args, origin)
            if action != 'state' or result['state'] != 'ready':
                logger.info('native_review_strip action=%s state=%s', action, result['state'])
            return result
        except Exception as exc:
            code = exc.code if isinstance(exc, WindowLayoutError) else 'STRIP_UNAVAILABLE'
            detail = exc.detail if isinstance(exc, WindowLayoutError) else _unclassified(exc)
            logger.warning('native_review_strip action=%s code=%s error=%s', action, code,
                           detail.get('error') if detail else None)
            record_failure(action, code, detail)
            raise HTTPException(409, detail={'code': code, 'message': '原生对比条未就绪，已保留审阅面板和副本。', 'retryable': False}) from None

    @router.post('/open', response_model=NativeReviewStripSession)
    async def open_strip(payload: NativeReviewStripOpen, request: Request):
        return await perform(request, 'open', strip.open, payload)

    @router.post('/state', response_model=NativeReviewStripSession)
    async def state(payload: NativeReviewStripCommand, request: Request):
        return await perform(request, 'state', lambda session, origin: strip.command(session, origin, 'state'), payload.session)

    @router.post('/configure', response_model=NativeReviewStripSession)
    async def configure(payload: NativeReviewStripConfigure, request: Request):
        return await perform(request, 'configure',
                             lambda session, sheets, selected, origin: strip.configure(session, origin, sheets, selected),
                             payload.session, payload.sheets, payload.selected)

    @router.post('/close', response_model=NativeReviewStripSession)
    async def close(payload: NativeReviewStripCommand, request: Request):
        return await perform(request, 'close', lambda session, origin: strip.command(session, origin, 'close'), payload.session)

    return router
