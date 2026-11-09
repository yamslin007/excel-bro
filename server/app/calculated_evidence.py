"""Fingerprint normalized calculation inputs; shared wire semantics with core.

Numbers use their IEEE-754 bytes, so JS/Python JSON exponent formatting cannot
change a receipt. No cell content is included in the returned metadata.
"""
import json
import struct

def matrix_wire(values):
    def cell(value):
        if value is None: return ["null"]
        if isinstance(value, bool): return ["b", value]
        if isinstance(value, (int, float)):
            return ["n", struct.pack(">d", 0.0 if value == 0 else float(value)).hex()]
        return ["s", value]
    return [[cell(v) for v in row] for row in values]

def fingerprint(value):
    data = json.dumps(value, ensure_ascii=False, separators=(",", ":")).encode("utf-16-le", errors="surrogatepass")
    result = 0x811c9dc5
    for i in range(0, len(data), 2):
        result = ((result ^ (data[i] | data[i+1] << 8)) * 0x01000193) & 0xffffffff
    return f"calc:v1:{result:08x}"

def input_fingerprint(values):
    return fingerprint(matrix_wire(values))

def output_fingerprint(actions):
    return fingerprint([[a["type"], a["sheet"], a["range"], matrix_wire(a["values"])] for a in actions])
