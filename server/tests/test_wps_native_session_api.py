from concurrent.futures import Future
from types import SimpleNamespace
import threading
from uuid import uuid4
import pytest
from fastapi import FastAPI
from fastapi.testclient import TestClient
from starlette.websockets import WebSocketDisconnect
from server.app.wps_native_session_api import create_wps_native_session_router
from server.app.wps_native_session import NativeSessionError

ORIGIN='http://127.0.0.1:3987'
URL='ws://127.0.0.1/api/wps/native-session'
SCOPE={'workbookPathHash':'a'*64,'sheets':[{'index':1,'name':'Selected'}]}

class Worker:
    def __init__(self):self.live=True;self.operations=[];self.block=None;self.revoked=threading.Event()
    def submit(self,op,payload):
        future=Future();self.operations.append(op)
        if not self.live:future.set_exception(NativeSessionError('SESSION_EXPIRED'))
        elif op=='commit' and self.block is not None:self.block=future
        else:future.set_result({'state':'authorized' if op=='authorize' else 'verified','persistence':'session'})
        return future
    def revoke(self):self.live=False;self.revoked.set()

def client_and_workers():
    workers=[]
    def factory():
        worker=Worker();workers.append(worker);return worker
    app=FastAPI();app.include_router(create_wps_native_session_router([ORIGIN],factory))
    return TestClient(app,base_url='http://127.0.0.1',client=('127.0.0.1',50000)),workers

def send(ws,operation,**kwargs):
    ws.send_json({'requestId':str(uuid4()),'operation':operation,**kwargs})
    return ws.receive_json()

def test_origin_and_peer_are_strict():
    client,workers=client_and_workers()
    for origin in ('https://evil.example','null',''):
        with pytest.raises(WebSocketDisconnect):
            with client.websocket_connect(URL,headers={'Origin':origin}):pass
    assert workers==[]

def test_closed_page_revokes_its_worker_and_new_page_cannot_use_it():
    client,workers=client_and_workers()
    with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as first:
        assert send(first,'authorize',scope=SCOPE)['ok']
    assert workers[0].revoked.wait(1)
    with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as fresh:
        assert send(fresh,'authorize',scope=SCOPE)['ok']
    assert workers[1] is not workers[0] and not workers[0].live

def test_refresh_reauthorizing_same_book_invalidates_old_connection():
    client,workers=client_and_workers()
    with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as old:
        assert send(old,'authorize',scope=SCOPE)['ok']
        with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as fresh:
            assert send(fresh,'authorize',scope=SCOPE)['ok']
            result=send(old,'commit')
            assert not result['ok'] and result['code']=='SESSION_EXPIRED'

def test_disconnect_is_observed_while_a_native_operation_is_pending():
    client,workers=client_and_workers()
    with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        assert send(ws,'authorize',scope=SCOPE)['ok']
        workers[0].block=Future()
        ws.send_json({'requestId':str(uuid4()),'operation':'commit'})
        ws.close()
    assert workers[0].revoked.wait(1)
    assert not workers[0].live

def test_unknown_fields_close_before_native_call():
    client,workers=client_and_workers()
    with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
        with pytest.raises(WebSocketDisconnect):send(ws,'authorize',scope=SCOPE,hwnd=1)
    assert workers[0].operations==[]


@pytest.mark.parametrize('operation,fields', [
    ('claimFrozenWrite', {}), ('commit', {'generation': 1}),
])
def test_internal_native_handoff_is_not_a_public_socket_command(operation, fields):
    client, workers = client_and_workers()
    with client.websocket_connect(URL, headers={'Origin': ORIGIN}) as ws:
        assert send(ws, 'authorize', scope=SCOPE)['ok']
        with pytest.raises(WebSocketDisconnect):
            send(ws, operation, **fields)
    assert workers[0].operations == ['authorize']


def test_command_and_hashed_scope_logs_are_correlated_without_logging_sheet_names(caplog):
    import logging
    client,_=client_and_workers();request_id=str(uuid4())
    with caplog.at_level(logging.INFO):
        with client.websocket_connect(URL,headers={'Origin':ORIGIN}) as ws:
            ws.send_json({'requestId':request_id,'operation':'authorize','scope':SCOPE})
            assert ws.receive_json()['ok']
    lines=[r.message for r in caplog.records if r.name=='server.app.wps_native_session_api']
    command=next(s for s in lines if s.startswith('wps_native_command '))
    scope=next(s for s in lines if s.startswith('wps_native_scope '))
    assert request_id in command and command.split('session=')[1].split()[0] in scope
    assert 'workbookPathHash='+'a'*64 in scope
    assert not any('Selected' in s or 'C1' in s for s in lines)
