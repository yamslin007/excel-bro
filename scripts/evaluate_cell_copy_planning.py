"""REAL SDK/model choices + real bridge/compiler + native-API fixture.

No prearranged tool sequence; no second HTTP server; no user workbook writes.
Credentials are read through the normal managed connection resolver, never logged.
"""
from __future__ import annotations
import argparse
import asyncio
from datetime import datetime, timezone
import importlib
import hashlib
import json
import os
from pathlib import Path
import sqlite3
import subprocess
import sys
import tempfile
import uuid

root = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("--source", type=Path, default=root)
parser.add_argument("--host", choices=("excel-office", "wps-et"), required=True)
parser.add_argument("--case", choices=("original", "renamed"), default="original")
parser.add_argument("--label", default="after")
parser.add_argument("--host-bundle", type=Path, default=root/"outputs/cell-copy-fix-20261107/host.mjs")
parser.add_argument("--candidate-manifest", type=Path)
args = parser.parse_args()
candidate_digest = None
if args.candidate_manifest:
    manifest = json.loads(args.candidate_manifest.read_text(encoding="utf-8"))
    candidate_digest = hashlib.sha256(json.dumps(manifest["files"], ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
    assert candidate_digest == manifest["treeSha256"]
    for entry in manifest["files"]:
        path = args.source / entry["path"]
        assert path.resolve().is_relative_to(args.source.resolve()) and not path.is_symlink()
        assert (hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else None) == entry["sha256"], entry["path"]
sys.path.insert(0, str(args.source.resolve()))
run = root / "outputs/a1-native-run-20261106-02"
os.environ["EXCEL_BRO_CONFIG_DIR"] = str(run / "state")
os.environ["CLAUDE_AGENT_SDK_STATE_DIR"] = tempfile.mkdtemp(prefix="excel-bro-cell-copy-sdk-")

from server.app import claude_sdk_agent
from server.app.models import PlanRequest, DataToolResult
from server.app.planner import create_plan
from server.app.llm.config import selected_model_config
from server.app.task_bridge import task_tool_bridge

with sqlite3.connect((run / "state/tasks/state.sqlite3").resolve().as_uri()+"?mode=ro", uri=True) as c:
    c.execute("PRAGMA query_only=ON")
    previous = json.loads(c.execute("SELECT request_json FROM planning_tasks WHERE turn_id=?",
        ("turn-1a98f28f1f90484a9955a39b14127c84",)).fetchone()[0])
model_id = previous["modelId"]
task_id = "cell-copy-live-"+uuid.uuid4().hex
names = ("综合票房", "汇总表") if args.case == "original" else ("Input Data", "Output Cells")
prompt = ("把「综合票房」的B2、B3、B4三格值分别写到「汇总表」的B2、B3、B4。保留三个独立单格writeValues动作，不修改其他格或格式。"
    if args.case == "original" else "Copy the current values from Input Data!B2, B3 and B4 to Output Cells!B2, B3 and B4 respectively. Keep three independent single-cell writeValues actions; change no other cells or formatting.")
host = subprocess.Popen(["node", str(args.host_bundle.resolve())], stdin=subprocess.PIPE,
    stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, encoding="utf-8", cwd=root)

def host_call(payload):
    host.stdin.write(json.dumps(payload, ensure_ascii=True)+"\n"); host.stdin.flush()
    while True:
        line = host.stdout.readline()
        if not line:
            raise RuntimeError("Host fixture exited")
        if line.startswith("@cell-copy@"):
            message = json.loads(line[len("@cell-copy@"):])
            if not message["ok"]:
                raise RuntimeError("Host fixture failed")
            return message["result"]

metadata = host_call({"command":"init", "host":args.host, "source":names[0], "target":names[1], "taskId":task_id})
request = PlanRequest.model_validate({"turnId":task_id,"prompt":prompt,"modelId":model_id,
    "planningGoal":"write_preview","planningReadPolicy":"none","hostId":args.host,
    "workbook":{"name":metadata["workbookName"],"workbookIdentity":metadata["workbookIdentity"],
        "sourceFingerprint":metadata["sourceFingerprint"],"capturedAt":datetime.now(timezone.utc).isoformat(),
        "activeWorksheet":names[0],"worksheets":[{"name":name,"usedRange":"A1:B4","rowCount":4,"columnCount":2,"headers":["label","amount"]} for name in names]}})
report={"observedUtc":datetime.now(timezone.utc).isoformat(),"sourceRoot":str(args.source.resolve()),
    "host":args.host,"case":args.case,"modelId":model_id,"realModel":True,"nativeHost":False,
    "prearrangedToolSequence":False,"entry":"create_plan","candidateTreeSha256":candidate_digest,
    "hostBundleSha256":hashlib.sha256(args.host_bundle.read_bytes()).hexdigest(),
    "events":[],"toolCalls":[],"rawValuesExposedToModel":False,"passed":False}
sentinels=("17.125","-28.75","309.5")
def check_privacy(value):
    if any(x in json.dumps(value,ensure_ascii=False) for x in sentinels):report["rawValuesExposedToModel"]=True

real_sdk=claude_sdk_agent._sdk()
class ObservedSDK:
    def __getattr__(self,name):return getattr(real_sdk,name)
    def tool(self,name,description,schema):
        decorate=real_sdk.tool(name,description,schema)
        def wrap(handler):
            async def observed(arguments):
                report["toolCalls"].append({"name":name,"arguments":arguments})
                result=await handler(arguments);check_privacy(result);return result
            return decorate(observed)
        return wrap
    def query(self,**kwargs):
        check_privacy(kwargs["prompt"]);check_privacy(kwargs["options"].system_prompt)
        return real_sdk.query(**kwargs)
claude_sdk_agent._sdk=lambda:ObservedSDK()

async def on_event(event):
    report["events"].append({k:event.get(k) for k in ("stepId","status","toolName")})
    pointer=event.get("bridgeTool")
    if pointer:
        session=task_tool_bridge.session(task_id)
        call=next(c for c in session.pending_calls if c["operationId"]==pointer["operationId"])
        outcome=host_call({"command":"query","call":call})
        session.deliver(operation_id=call["operationId"],request_fingerprint=call["requestFingerprint"],
            host_id=args.host,workbook_name=metadata["workbookName"],workbook_identity=metadata["workbookIdentity"],
            source_fingerprint=metadata["sourceFingerprint"],
            result=DataToolResult.model_validate(outcome["result"]) if outcome["kind"]=="result" else None,
            error_code=outcome.get("errorCode"))

try:
    result=asyncio.run(create_plan(request,on_event=on_event))
    report["responseKind"]=result.kind
    if result.kind=="plan":
        plan=result.plan.model_dump(mode="json",exclude_none=True)
        report["compiledPlan"]=plan
        report["actions"]=plan["actions"]
        expected=[{"type":"writeValues","sheet":names[1],"range":f"B{row}","values":[[value]]} for row,value in zip((2,3,4),(17.125,-28.75,309.5))]
        if plan["actions"]==expected and any(x["name"]=="query_table" for x in report["toolCalls"]):
            observed=host_call({"command":"execute","plan":plan});report["execution"]=observed
            report["passed"]=len(observed["setters"])==3 and observed["sourceUnchanged"] and observed["otherUnchanged"] and not report["rawValuesExposedToModel"]
    elif result.kind=="clarification":
        report["clarification"]=result.clarification.model_dump(mode="json",exclude_none=True)
except Exception as error:
    report["errorType"]=type(error).__name__  # Never persist SDK exception text/credentials.
finally:
    host.stdin.close();host.wait(timeout=15)
    out=root/"outputs/cell-copy-fix-20261107"/(datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")+f"-{args.label}-{args.host}-{args.case}.json")
    out.write_text(json.dumps(report,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
    print(json.dumps({"evidence":str(out),"passed":report["passed"],"responseKind":report.get("responseKind"),"tools":[x["name"] for x in report["toolCalls"]],"errorType":report.get("errorType"),"nativeHost":False}))
