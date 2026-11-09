"""Local query result ownership and complete-candidate receipts. No recomputation."""
from openpyxl.utils.cell import range_boundaries
from .calculated_evidence import input_fingerprint
from .models import CalculatedResultEvidence, QueryTableArguments


def is_fixed_cell_query(args: QueryTableArguments) -> bool:
    return bool(args.readSemantics == "cells" and args.mode == "rows" and args.hasHeaders is False and args.range
                and not any((args.combine, args.profileField, args.sortBy,
                             args.fields, args.filters, args.groupBy, args.metrics)))


def query_sources(result, arguments, operation_id, request_fingerprint, workbook_identity):
    evidence = result.queryRecoveryEvidence
    if evidence is None:
        return None  # Legacy result remains viewable; no exact calculated continuation.
    args = QueryTableArguments.model_validate(arguments)
    if ((not is_fixed_cell_query(args) and (args.mode != "aggregate" or args.hasHeaders is not True or args.combine or args.profileField
        or len(args.filters) != 1 or args.filters[0].operator != "equals" or len(args.metrics) != 1
        or args.metrics[0].operation != "sum" or not args.metrics[0].field
        or args.metrics[0].ratioOutputName or len(args.groupBy) > 1 or args.fields))
        or not result.complete or result.truncated):
        raise ValueError("查询子集或完整性无法核实")
    receipt = evidence.queryReceipt
    if (result.requestId != operation_id or receipt.operationId != operation_id or receipt.requestFingerprint != request_fingerprint
        or receipt.resultFingerprint != input_fingerprint([result.headers, *result.rows])):
        raise ValueError("查询回执与实际结果不匹配")
    source = evidence.sources[0]
    if (source.readEvidence is None or source.readEvidence.workbookIdentity != workbook_identity
        or result.sourceSheets != [source.sheetName] or len(args.sheets) > 1
        or (args.sheets and source.sheetName not in args.sheets)):
        raise ValueError("查询候选输入身份不匹配")
    if args.range:
        if "!" in args.range and args.range.rsplit("!",1)[0].strip("'") != source.sheetName:
            raise ValueError("查询区域与来源表不匹配")
        address = args.range.rsplit("!", 1)[-1].replace("$", "").upper()
        if source.readKind != "range" or range_boundaries(address) != range_boundaries(source.range):
            raise ValueError("查询候选固定范围不匹配")
        if is_fixed_cell_query(args):
            left, top, right, bottom = range_boundaries(address)
            if (len(result.rows) != bottom-top+1 or len(result.rows) > args.limit or len(result.headers) != right-left+1
                or input_fingerprint(result.rows) != source.valueFingerprint):
                raise ValueError("按地址取值结果与实际来源矩阵不一致")
    elif source.readKind != "worksheet-used-range":
        raise ValueError("整表查询缺历史边界")
    # Reuse strict persisted shape validation; no values or predicate text in ledger.
    CalculatedResultEvidence.model_validate({"version":3,"queryReceipt":receipt.model_dump(),
        "resultRef":"query-shape", "resultFingerprint":"calc:v1:00000000",
        "sources":[source.model_dump(exclude_none=True)]})
    return [source.model_dump(exclude_none=True)]
