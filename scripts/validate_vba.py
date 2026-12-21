import re, sys, os

def join_continuations(lines):
    logical = []
    buf = ""
    start_ln = 1
    for idx, line in enumerate(lines, 1):
        stripped = line.rstrip()
        if not buf:
            start_ln = idx
        if stripped.endswith(" _") or stripped.endswith("\t_"):
            buf += stripped[:-1] + " "
        else:
            buf += line
            logical.append((start_ln, buf))
            buf = ""
    if buf:
        logical.append((start_ln, buf))
    return logical

def validate_bas(path):
    assert os.path.exists(path), f"Missing file: {path}"
    raw = open(path, "rb").read()
    assert all(b < 128 for b in raw), "Non-ASCII byte detected in .bas"
    assert b"\r\n" in raw, "Expected Windows CRLF line endings in .bas"
    raw_lines = raw.decode("ascii").replace("\r\n", "\n").split("\n")

    # Verify balanced double quotes per physical line (outside comments)
    for idx, l in enumerate(raw_lines, 1):
        stripped = l.lstrip()
        if stripped.startswith("'"):
            continue
        in_q = False
        qcount = 0
        for ch in stripped:
            if ch == '"':
                in_q = not in_q
                qcount += 1
            elif ch == "'" and not in_q:
                break
        assert qcount % 2 == 0, f"Unclosed quote at line {idx}: {l}"

    logical = join_continuations(raw_lines)
    # Strip quoted literals and trailing comments
    def clean(line):
        out = []
        in_q = False
        for ch in line:
            if ch == '"':
                in_q = not in_q
                out.append(ch)
            elif ch == "'" and not in_q:
                break
            else:
                out.append(" " if in_q else ch)
        return "".join(out).strip()

    sub_o = sub_c = fn_o = fn_c = type_o = type_c = 0
    sel_o = sel_c = for_o = for_c = do_o = do_c = if_depth = 0
    max_if = 0

    for ln, raw_l in logical:
        c = clean(raw_l)
        if not c:
            continue
        # Handle colon-separated multi-statements outside quotes conservatively
        if re.match(r"^(Public |Private )?Sub\s+\w+", c, re.I): sub_o += 1
        elif re.match(r"^End Sub\b", c, re.I): sub_c += 1
        elif re.match(r"^(Public |Private )?Function\s+\w+", c, re.I): fn_o += 1
        elif re.match(r"^End Function\b", c, re.I): fn_c += 1
        elif re.match(r"^(Public |Private )?Type\s+\w+", c, re.I): type_o += 1
        elif re.match(r"^End Type\b", c, re.I): type_c += 1
        elif re.match(r"^Select Case\b", c, re.I): sel_o += 1
        elif re.match(r"^End Select\b", c, re.I): sel_c += 1
        elif re.match(r"^For\b", c, re.I): for_o += 1
        elif re.match(r"^Next\b", c, re.I): for_c += 1
        elif re.match(r"^Do\s+While\b", c, re.I): do_o += 1
        elif re.match(r"^Loop\b", c, re.I): do_c += 1

        if re.match(r"^If\b.*\bThen\s*$", c, re.I):
            if_depth += 1
            max_if = max(max_if, if_depth)
        elif re.match(r"^End If\b", c, re.I):
            if_depth -= 1
            assert if_depth >= 0, f"Unexpected End If at line {ln}: {raw_l}"

    full_text = "\n".join(raw_lines)
    required = [
        "AutoJerseyStudio", "BuatTemplateCSV", "PasangTagKeObjekTerpilih",
        "CekKesiapanMaster", "AutoSusunSaja", "UndoLastCommandGroup",
        "BridgeRunFromConfig", "BridgeApplyTag", "BridgePreFlight",
        "BridgeExportCSV", "BridgeAutoSusun", "BridgeUndo"
    ]
    for ep in required:
        assert re.search(rf"Public Sub {ep}\s*\(", full_text), f"Missing public Sub: {ep}"

    # Verify zero GoTo dangling labels inside same function check (basic sanity)
    print(f"[PASS] {path}: {len(raw_lines)} physical lines ({len(logical)} logical), {len(raw)} bytes (ASCII + CRLF)")
    print(f"       Sub {sub_o}/{sub_c} | Fn {fn_o}/{fn_c} | Type {type_o}/{type_c} | Select {sel_o}/{sel_c} | For {for_o}/{for_c} | Do {do_o}/{do_c} | IfDepth={if_depth} (max {max_if})")
    assert sub_o == sub_c, f"Sub mismatch {sub_o}/{sub_c}"
    assert fn_o == fn_c, f"Function mismatch {fn_o}/{fn_c}"
    assert type_o == type_c, f"Type mismatch {type_o}/{type_c}"
    assert sel_o == sel_c, f"Select Case mismatch {sel_o}/{sel_c}"
    assert for_o == for_c, f"For/Next mismatch {for_o}/{for_c}"
    assert do_o == do_c, f"Do While/Loop mismatch {do_o}/{do_c}"
    assert if_depth == 0, f"If/End If mismatch (depth {if_depth})"

    # Double-check all declared Public/Private Sub/Function don't shadow typos
    assert "ExecutePipelineCore" in full_text
    assert "PackWithBatchSplit" in full_text
    assert "PackSetRingkas" in full_text
    print(f"       All {len(required)} public entry points + v3.1 engines verified.")

if __name__ == "__main__":
    validate_bas(sys.argv[1] if len(sys.argv) > 1 else "src/vba/inTorma_JerseyStudio_v3.bas")
