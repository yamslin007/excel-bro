import json
from pathlib import Path
import pytest
from server.app.models import AnalysisPlan, ExecutionRecoveryPackage, WpsResumeContext
from server.app.calculated_evidence import input_fingerprint, output_fingerprint

def test_shared_js_python_fingerprint_vectors():
    cases=json.loads((Path(__file__).resolve().parents[2]/"config/calculated_result_evidence_cases.json").read_text(encoding="utf-8"))
    assert input_fingerprint(cases["values"])==cases["inputFingerprint"]
    assert output_fingerprint(cases["actions"])==cases["outputFingerprint"]

def evidence():
    return {"version":1,"resultRef":"res_"+"a"*32,"resultFingerprint":"calc:v1:12345678",
            "sources":[{"sheetName":"来源","range":"A1:A2","valueFingerprint":"calc:v1:abcdef12"}]}

def test_calculated_plan_roundtrips_source_and_pending_target_receipts():
    item=evidence()
    item["targets"]=[{"sheetName":"目标","range":"A1","valueFingerprint":"calc:v1:12345678"}]
    p=AnalysisPlan.model_validate({"id":"calc","title":"calc","summary":"calc","localResultRef":item["resultRef"],
        "sourceDependencySheets":["来源"],"calculatedResultEvidence":item,
        "actions":[{"type":"writeValues","sheet":"目标","range":"A1","values":[[5]]}]})
    assert p.model_dump()["calculatedResultEvidence"]==item

@pytest.mark.parametrize("kind",["valid","missing","raw","overlap","wrong_version"])
def test_calculated_package_metadata_is_strict(kind):
    root=Path(__file__).resolve().parents[2]
    package=json.loads((root/"config/execution_recovery_package_cases.json").read_text(encoding="utf-8"))["valid"][0]
    source=package["sourceEvidence"]["sources"][0]["sheetName"]
    item=evidence();item["sources"][0]["sheetName"]=source
    package["sourceEvidence"]={"version":4,"hostVersion":package["hostVersion"],"sources":[],"calculatedResultEvidence":item}
    if kind=="missing": del package["sourceEvidence"]["calculatedResultEvidence"]
    if kind=="raw": item["sources"][0]["values"]=[["never persist raw calculation inputs here"]]
    if kind=="overlap": item["sources"][0]["sheetName"]=package["actions"][0]["sheet"]
    if kind=="wrong_version":package["sourceEvidence"]["version"]=1
    if kind=="valid": ExecutionRecoveryPackage.model_validate(package)
    else:
        with pytest.raises(ValueError):ExecutionRecoveryPackage.model_validate(package)

def test_legacy_context_serialization_does_not_add_new_null_member():
    old={"version":2,"hostVersion":"12.0","sources":[]}
    assert WpsResumeContext.model_validate(old).model_dump(mode="json")==old


@pytest.mark.parametrize("issue",[None,"missing","version","kind","range","incomplete","raw"])
def test_whole_input_evidence_cannot_lose_its_historical_boundary(issue):
    from server.app.models import CalculatedResultEvidence
    item=evidence();item["version"]=2
    source=item["sources"][0]
    source["readKind"]="worksheet-used-range"
    source["readEvidence"]={"kind":"worksheet-used-range","complete":True,"workbookIdentity":"url:https://example.com/whole.xlsx","sheetIdentity":"stable-source","range":source["range"]}
    if issue=="missing":del source["readEvidence"]
    if issue=="version":item["version"]=1
    if issue=="kind":del source["readKind"]
    if issue=="range":source["readEvidence"]["range"]="A1:A3"
    if issue=="incomplete":source["readEvidence"]["complete"]=False
    if issue=="raw":source["readEvidence"]["values"]=[[123]]
    if issue:
        with pytest.raises(ValueError):CalculatedResultEvidence.model_validate(item)
    else:
        assert CalculatedResultEvidence.model_validate(item).model_dump(exclude_none=True)==item
