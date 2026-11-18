import logging

from fastapi import APIRouter, HTTPException, Request
from starlette.concurrency import run_in_threadpool

from .excel_review_strip import ExcelReviewStrip
from .excel_window_layout import WindowLayoutError
from .models import ExcelReviewLayoutPrepareRequest, NativeReviewStripCommand, NativeReviewStripSession

logger = logging.getLogger(__name__)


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
            logger.warning('native_review_strip action=%s code=%s', action, code)
            raise HTTPException(409, detail={'code': code, 'message': '原生对比条未就绪，已保留审阅面板和副本。', 'retryable': False}) from None

    @router.post('/open', response_model=NativeReviewStripSession)
    async def open_strip(payload: ExcelReviewLayoutPrepareRequest, request: Request):
        return await perform(request, 'open', strip.open, payload)

    @router.post('/state', response_model=NativeReviewStripSession)
    async def state(payload: NativeReviewStripCommand, request: Request):
        return await perform(request, 'state', lambda session, origin: strip.command(session, origin, 'state'), payload.session)

    @router.post('/close', response_model=NativeReviewStripSession)
    async def close(payload: NativeReviewStripCommand, request: Request):
        return await perform(request, 'close', lambda session, origin: strip.command(session, origin, 'close'), payload.session)

    return router
