"""Connection-owned WPS native session. No resumable tokens or disk records."""
from __future__ import annotations
import asyncio
import json
import logging
import os
import time
from uuid import uuid4
from typing import Any, Literal, Mapping
from fastapi import APIRouter, WebSocket, WebSocketDisconnect
from pydantic import ValidationError
from .models import WpsNativeSessionCommand
from .wps_native_session import NativeSessionError, StaSessionWorker, bind_native_scope
from .capabilities import capability_int, capabilities
logger=logging.getLogger(__name__)
_REVIEW_OPERATIONS = frozenset({'inspect','discard','mark','clearMarks','readPanelComparison','showPanelComparison',
    'hidePanelComparison','configureComparison','showComparison','readComparison','hideComparison','finishRecoveryReview'})


def resolve_wps_retention_flags(
    env: Mapping[str, str] | None = None,
    platform_name: str | None = None,
) -> tuple[bool, Any]:
    """Explicit EXCEL_BRO_WPS_RETAIN_FROZEN=0 always disables retention and card UI."""
    active_env = os.environ if env is None else env
    active_platform = os.name if platform_name is None else platform_name
    retain_frozen = active_env.get('EXCEL_BRO_WPS_RETAIN_FROZEN', '1') != '0'
    if not retain_frozen:
        return False, None
    recovery_factory = None
    if active_platform == 'nt' and active_env.get('EXCEL_BRO_WPS_RECOVERY_CARD') == '1':
        from .wps_recovery_card import WpsRecoveryCard
        recovery_factory = WpsRecoveryCard
    return True, recovery_factory


def create_wps_native_session_router(origins: list[str], worker_factory=None):
    router=APIRouter()
    workers={}
    retained={}
    retain_frozen, recovery_factory = resolve_wps_retention_flags()
    factory=worker_factory or (lambda:StaSessionWorker(bind_native_scope, recovery_factory,
                                                      retain_frozen=retain_frozen))

    def release_entry(key, owner):
        current=retained.get(key)
        if current and current[0] is owner:
            retained.pop(key,None)
            if workers.get(key[0]) is owner:
                workers.pop(key[0],None)
            if owner.alive.is_set(): owner.close_review()

    @router.websocket("/api/wps/native-session")
    async def native_session(ws:WebSocket):
        origin=ws.headers.get("origin","")
        if (not capabilities()['wpsNativeSession']['enabled'] or not ws.client or ws.client.host not in {"127.0.0.1","::1"}
            or ws.url.hostname not in {"127.0.0.1","localhost","::1"}
            or origin not in origins):
            await ws.close(code=1008);return
        worker=factory();bound_hash=None;review_owner=None
        diagnostic_id=getattr(worker,'diagnostic_id',None) or str(uuid4())
        await ws.accept()
        tasks=set();seen=set()
        async def run_command(command):
            nonlocal bound_hash,review_owner
            logger.info('wps_native_command session=%s request=%s operation=%s',
                        diagnostic_id,command.requestId,command.operation)
            try:
                if review_owner is not None:
                    if command.operation not in _REVIEW_OPERATIONS:
                        raise NativeSessionError('SESSION_RECOVERY_REVIEW_ONLY')
                    result=await asyncio.wrap_future(review_owner.submit_review(command.operation,command))
                    await ws.send_json({'requestId':command.requestId,'ok':True,'result':result})
                    return
                if command.operation=="authorize":
                    if bound_hash is not None:raise NativeSessionError("SESSION_ALREADY_AUTHORIZED")
                    requested_hash=command.scope.workbookPathHash
                    previous=workers.get(requested_hash)
                    if previous is not None and previous is not worker and getattr(previous,'owns_recovery',lambda:False)():
                        raise NativeSessionError('SESSION_RECOVERY_PENDING')
                    if previous is not None and previous is not worker:previous.revoke()
                    bound_hash=requested_hash
                    logger.info('wps_native_scope session=%s workbookPathHash=%s',diagnostic_id,bound_hash)
                    workers[bound_hash]=worker
                    payload=command.scope
                elif command.operation == 'recoveryStatus':
                    now=time.monotonic()
                    for key, (owner, added) in tuple(retained.items()):
                        if now - added > capability_int('wpsNativeSession','recoverySummarySeconds') and not owner.alive.is_set():
                            del retained[key]
                            if workers.get(key[0]) is owner: workers.pop(key[0],None)
                    entry=retained.get((command.recovery.workbookPathHash,command.recovery.executionId))
                    state=entry[0].recovery_status if entry else None
                    # 没有具体状态时也必须回答"有没有续写入口"：面板不许靠猜来要不要叫用户去点卡。
                    result=state or {'state':'waiting_native' if entry and entry[0].alive.is_set() else 'unavailable',
                                     'resumeEntryAvailable':False}
                    await ws.send_json({'requestId':command.requestId,'ok':True,'result':result})
                    return
                elif command.operation == 'withdrawRecovery':
                    lookup = command.recovery
                    owner = workers.get(lookup.workbookPathHash)
                    if owner is None or owner.execution_id != lookup.executionId:
                        result = {'state': 'inactive'}
                    else:
                        result = await asyncio.wrap_future(owner.withdraw_recovery(command))
                    await ws.send_json({'requestId': command.requestId, 'ok': True, 'result': result})
                    return
                elif command.operation == 'attachReview':
                    entry=retained.get((command.recovery.workbookPathHash,command.recovery.executionId))
                    if bound_hash is not None or not entry:
                        raise NativeSessionError('SESSION_RECOVERY_REVIEW_UNAUTHORIZED')
                    owner=entry[0]
                    result=await asyncio.wrap_future(owner.submit_review('attachReview',command))
                    review_owner=owner
                    await ws.send_json({'requestId':command.requestId,'ok':True,'result':result})
                    return
                else:payload=command
                result=await asyncio.wrap_future(worker.submit(command.operation,payload))
                await ws.send_json({"requestId":command.requestId,"ok":True,"result":result})
            except NativeSessionError as exc:
                await ws.send_json({"requestId":command.requestId,"ok":False,"code":exc.code})
            except Exception:
                await ws.send_json({"requestId":command.requestId,"ok":False,"code":"SESSION_NATIVE_UNAVAILABLE"})
        try:
            while True:
                text=await ws.receive_text()
                if len(text.encode('utf-8'))>capability_int('wpsNativeSession','maxCommandBytes'):
                    await ws.close(code=1009);break
                try: command=WpsNativeSessionCommand.model_validate_json(text)
                except ValidationError:
                    await ws.close(code=1008);break
                if command.requestId in seen or len(seen)>=capability_int('wpsNativeSession','maxCommands'):
                    await ws.close(code=1008);break
                seen.add(command.requestId)
                if len(tasks)>=capability_int('wpsNativeSession','maxPendingCommands'):
                    await ws.close(code=1008);break
                # Receive remains live while COM works, so disconnect revokes
                # the Event immediately instead of waiting behind a queued write.
                task=asyncio.create_task(run_command(command));tasks.add(task)
                task.add_done_callback(tasks.discard)
        except WebSocketDisconnect:pass
        finally:
            if review_owner is not None: review_owner.close_review()
            if hasattr(worker,'disconnect'):
                handed_off=worker.disconnect()
            else:
                worker.revoke()
                handed_off=False
            logger.info('wps_native_session connection_closed authorization_revoked=true native_checkpoint_retained=%s session=%s',handed_off,diagnostic_id)
            if bound_hash is not None and workers.get(bound_hash) is worker:
                if handed_off:
                    key=(bound_hash,worker.execution_id)
                    retained[key]=(worker,time.monotonic())
                    asyncio.get_running_loop().call_later(capability_int('wpsNativeSession','recoverySummarySeconds'),release_entry,key,worker)
                else: workers.pop(bound_hash,None)
            for task in tasks:task.cancel()
            if tasks:await asyncio.gather(*tasks,return_exceptions=True)
    return router
