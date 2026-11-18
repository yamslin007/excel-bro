"""Connection-owned WPS native session. No resumable tokens or disk records."""
from __future__ import annotations
import asyncio
import json
import logging
from uuid import uuid4
from typing import Literal
from fastapi import APIRouter, WebSocket, WebSocketDisconnect
from pydantic import ValidationError
from .models import WpsNativeSessionCommand
from .wps_native_session import NativeSessionError, StaSessionWorker, bind_native_scope
from .capabilities import capability_int, capabilities
logger=logging.getLogger(__name__)


def create_wps_native_session_router(origins: list[str], worker_factory=None):
    router=APIRouter()
    workers={}
    factory=worker_factory or (lambda:StaSessionWorker(bind_native_scope))

    @router.websocket("/api/wps/native-session")
    async def native_session(ws:WebSocket):
        origin=ws.headers.get("origin","")
        if (not capabilities()['wpsNativeSession']['enabled'] or not ws.client or ws.client.host not in {"127.0.0.1","::1"}
            or ws.url.hostname not in {"127.0.0.1","localhost","::1"}
            or origin not in origins):
            await ws.close(code=1008);return
        worker=factory();bound_hash=None
        diagnostic_id=getattr(worker,'diagnostic_id',None) or str(uuid4())
        await ws.accept()
        tasks=set();seen=set()
        async def run_command(command):
            nonlocal bound_hash
            logger.info('wps_native_command session=%s request=%s operation=%s',
                        diagnostic_id,command.requestId,command.operation)
            try:
                if command.operation=="authorize":
                    if bound_hash is not None:raise NativeSessionError("SESSION_ALREADY_AUTHORIZED")
                    bound_hash=command.scope.workbookPathHash
                    logger.info('wps_native_scope session=%s workbookPathHash=%s',diagnostic_id,bound_hash)
                    previous=workers.get(bound_hash)
                    if previous is not None and previous is not worker:previous.revoke()
                    workers[bound_hash]=worker
                    payload=command.scope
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
            worker.revoke()
            logger.info('wps_native_session connection_closed authorization_revoked=true session=%s',diagnostic_id)
            if bound_hash is not None and workers.get(bound_hash) is worker:workers.pop(bound_hash,None)
            for task in tasks:task.cancel()
            if tasks:await asyncio.gather(*tasks,return_exceptions=True)
    return router
