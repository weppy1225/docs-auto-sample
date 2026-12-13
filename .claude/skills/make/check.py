"""점검 도구.

사용: python .claude/skills/make/check.py "<작업폴더>"

점검하는 것
- 필수값: rules.md 필수 항목과 표의 필수 열이 info.md 에 있는지
- 형식: 날짜(YYYY-MM-DD), 숫자, 000-00-00000 같은 패턴
- 점검 규칙: rules.md '점검 규칙' 식 (허용된 계산만, eval 없음)
- 결과 확인 칸: rules.md '결과 확인 칸' 의 엑셀 계산값을 읽어 검수표에 보이고 점검 규칙에서 쓴다
- 남은 자리표시: review/ 파일 안의 {{ }}
- 엑셀 수식 오류: #REF!, #VALUE! 등 (양식에 원래 있던 오류는 따로 표시)
- 서류 간 일치: fill_map.json 에 적힌 칸에 info.md 값이 그대로 들어 있는지

출력은 검수표와 문제 목록. 문제가 있으면 종료 코드 1.
엑셀 계산값은 Excel 이 저장한 값을 읽는다 (fill.py 가 xlwings 로 저장하므로 최신이다).
"""
from __future__ import annotations

import datetime as dt
import json
import sys
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docs_common import (DocsError, Env, EvalError, MissingValue, apply_mod, display, format_error,  # noqa: E402
                         leftover_placeholders, load_job, md_table, render_name, shift_cell, split_mod,
                         to_decimal)

XL_ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}


def excel_errors(path: Path) -> set[tuple[str, str, str]]:
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = set()
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value in XL_ERRORS:
                        out.add((ws.title, c.coordinate, c.value))
    finally:
        wb.close()
    return out


def same_value(expected: str, actual, whole: bool, fmt: str) -> bool:
    if actual is None:
        return False
    if not whole:
        return expected.replace("\r\n", "\n") in str(actual).replace("\r\n", "\n")
    try:
        if fmt == "날짜":
            a = actual.date() if isinstance(actual, dt.datetime) else actual
            if isinstance(a, (int, float)) and not isinstance(a, bool):
                # 'yyyy"년" mm"월"' 처럼 글자가 섞인 날짜 서식은 openpyxl 이 날짜로 못 읽어 일련번호로 준다
                a = dt.date(1899, 12, 30) + dt.timedelta(days=int(a))
            return str(a)[:10] == expected.strip()
        if fmt == "숫자":
            return to_decimal(actual) == to_decimal(expected)
    except (EvalError, ValueError):
        return False
    return str(actual).strip() == expected.strip()


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        print('사용: python .claude/skills/make/check.py "<작업폴더>"')
        return 2
    try:
        job, info, form_dir, rules = load_job(sys.argv[1])
    except DocsError as e:
        print(f"오류: {e}")
        return 1

    problems: list[str] = []
    notes: list[str] = []
    table: list[list[str]] = []
    status: dict[str, str] = {}

    # 필수값·형식
    for name, spec in rules.items.items():
        v = info.value(name)
        if not v:
            if spec["required"]:
                problems.append(f"필수 항목이 비어 있음: {name}"
                                + (" (회사정보 고정값: fill.py 를 다시 실행)" if spec.get("fixed") else ""))
                status[name] = "필수 누락"
            else:
                status[name] = "선택 (비어 있음)"
        else:
            err = format_error(v, spec["format"])
            if err:
                problems.append(f"형식 오류: {name} = {v} ({err})")
            status[name] = f"형식 오류: {err}" if err else (
                "입력됨 (회사정보)" if spec.get("fixed") else "입력됨")
    for name in info.items:
        if name not in rules.items and info.items[name]:
            notes.append(f"rules.md 에 없는 항목: {name} (서류에는 쓰이지 않을 수 있음)")

    # 표
    for t, cols in rules.tables.items():
        rows = info.tables.get(t, [])
        bad = 0
        if not rows and any(c["required"] for c in cols.values()):
            problems.append(f"표 '{t}' 에 행이 없음")
            bad += 1
        for i, row in enumerate(rows, 1):
            for c, spec in cols.items():
                v = row.get(c, "").strip()
                if not v and spec["required"]:
                    problems.append(f"표 '{t}' {i}행: 필수 열 '{c}' 비어 있음")
                    bad += 1
                elif v:
                    err = format_error(v, spec["format"])
                    if err:
                        problems.append(f"표 '{t}' {i}행: {c} = {v} ({err})")
                        bad += 1
        status[f"표: {t}"] = f"{len(rows)}행, " + ("문제 있음" if bad else "정상")

    # 초안 파일
    review = job / "review"
    out_files: dict[str, Path] = {}
    for tpl, pattern in rules.files:
        try:
            out_files[tpl] = review / render_name(pattern or tpl, info)
        except DocsError as e:
            problems.append(str(e))
    missing = [p.name for p in out_files.values() if not p.exists()]
    for m in missing:
        problems.append(f"초안이 없음: review/{m} (fill.py 를 먼저 실행)")

    # 결과 확인 칸 (rules.md 주소는 양식 기준이라, 표 행이 늘어난 만큼 옮겨 읽는다)
    map_path = job / "fill_map.json"
    fill_map = json.loads(map_path.read_text(encoding="utf-8")) if map_path.exists() else {}
    shifts = fill_map.get("row_shifts", {})
    extra: dict[str, object] = {}
    result_addr: dict[str, str] = {}
    if rules.results:
        import openpyxl
        books = {}
        try:
            for res in rules.results:
                tpl = res["file"] or next((k for k in out_files if k.lower().endswith((".xlsx", ".xlsm"))), "")
                path = out_files.get(tpl)
                if not path or not path.exists():
                    extra[res["name"]] = None
                    continue
                if path not in books:
                    books[path] = openpyxl.load_workbook(path, data_only=True)
                wb = books[path]
                if res["sheet"] not in wb.sheetnames:
                    problems.append(f"결과 확인 칸의 시트가 없음: {res['sheet']}")
                    extra[res["name"]] = None
                    continue
                cell = shift_cell(res["cell"], shifts.get(tpl, {}).get(res["sheet"], []))
                result_addr[res["name"]] = f"{res['sheet']}!{cell}"
                extra[res["name"]] = wb[res["sheet"]][cell].value
        finally:
            for wb in books.values():
                wb.close()
    env = Env(info, extra)

    # 검수표: 항목
    for name, spec in rules.items.items():
        table.append([name, display(info.value(name), spec["format"]), status[name]])
    for t in rules.tables:
        table.append([f"표: {t}", "", status[f"표: {t}"]])
    for res in rules.results:
        v = extra.get(res["name"])
        addr = result_addr.get(res["name"], f"{res['sheet']}!{res['cell']}")
        table.append([res["name"], display(v), f"엑셀 계산값 ({addr})"])
        if isinstance(v, str) and v in XL_ERRORS:
            problems.append(f"결과 확인 칸 오류: {res['name']} = {v}")

    # 점검 규칙
    rule_rows = []
    for rname, expr in rules.checks:
        try:
            ok = evaluate_rule(expr, env)
            rule_rows.append([rname or expr, expr, "맞음" if ok else "틀림"])
            if not ok:
                problems.append(f"점검 규칙 틀림: {rname or expr} ({expr})")
        except MissingValue as e:
            rule_rows.append([rname or expr, expr, f"확인 못함: '{e.name}' 값 없음"])
            problems.append(f"점검 규칙 확인 못함: {rname or expr} ('{e.name}' 값 없음)")
        except EvalError as e:
            rule_rows.append([rname or expr, expr, f"식 오류: {e}"])
            problems.append(f"점검 규칙 식 오류: {rname or expr} ({e})")

    # 남은 자리표시, 엑셀 오류
    for tpl, path in out_files.items():
        if not path.exists():
            continue
        try:
            left = leftover_placeholders(path)
        except Exception as e:  # 손상된 파일
            problems.append(f"{path.name} 을(를) 읽을 수 없음: {e}")
            continue
        if left:
            problems.append(f"{path.name} 에 남은 자리표시: {', '.join(left)}")
        if path.suffix.lower() in (".xlsx", ".xlsm"):
            errs = excel_errors(path)
            base = excel_errors(form_dir / "template" / tpl) if errs else set()
            # 양식에 원래 있던 오류: 같은 시트의 같은 오류값이거나, 같은 칸에 (자리표시 때문에 종류가 다른) 오류가 있던 것
            base_keys = {(s, v) for s, _, v in base} | {(s, c) for s, c, _ in base}

            def was_there(e):
                return (e[0], e[2]) in base_keys or (e[0], e[1]) in base_keys
            new = sorted(e for e in errs if not was_there(e))
            old = sorted(e for e in errs if was_there(e))
            for s, c, v in new:
                problems.append(f"{path.name} 수식 오류: {s}!{c} = {v}")
            if old:
                notes.append(f"{path.name}: 양식에 원래 있던 수식 오류 {len(old)}개 "
                             f"(예: {old[0][0]}!{old[0][1]} = {old[0][2]})")
    table.append(["남은 자리표시", "", "없음" if not any("남은 자리표시" in p for p in problems) else "있음"])

    # 서류 간 일치
    if fill_map and not missing:
        placements = fill_map.get("placements", [])
        import openpyxl
        books = {}
        per_item: dict[str, list[bool]] = {}
        try:
            for p in placements:
                if "sheet" not in p or str(p.get("cell", "")).startswith("도형:"):
                    continue
                path = out_files.get(p["file"])
                if not path or path.suffix.lower() not in (".xlsx", ".xlsm"):
                    continue
                if path not in books:
                    books[path] = openpyxl.load_workbook(path, data_only=True)
                ws = books[path][p["sheet"]] if p["sheet"] in books[path].sheetnames else None
                actual = ws[p["cell"]].value if ws is not None else None
                if "." in p["item"]:
                    continue  # 표 칸은 행이 여러 개라 항목별 일치 점검에서 뺀다
                base, mod = split_mod(p["item"])   # {{견적일:YYYY년 M월 D일}} 처럼 서식이 붙은 자리표시
                ok = same_value(p["value"], actual, p["whole"] and not mod, rules.format_of(base))
                try:
                    expected_now = apply_mod(info.value(base), mod) if info.value(base) else ""
                except DocsError:
                    expected_now = ""
                if expected_now != p["value"]:
                    ok = False
                per_item.setdefault(base, []).append(ok)
                if not ok:
                    problems.append(f"서류 값 불일치: {p['item']} ({path.name} {p['sheet']}!{p['cell']}). "
                                    "info.md 를 고친 뒤 fill.py 를 다시 실행하지 않았을 수 있음")
        finally:
            for wb in books.values():
                wb.close()
        for row in table:
            oks = per_item.get(row[0])
            if oks and all(oks):
                row[2] += f", 서류 {len(oks)}곳 일치" if len(oks) > 1 else ", 서류에 들어감"

    # 출력
    if problems:
        print(f"## 문제 {len(problems)}건")
        for p in problems:
            print(f"- {p}")
        print()
    print("## 검수표")
    print(md_table(["항목", "값", "점검"], table))
    if rule_rows:
        print()
        print("## 점검 규칙")
        print(md_table(["규칙", "식", "결과"], rule_rows))
    for t in rules.tables:
        rows = info.tables.get(t, [])
        if rows:
            cols = list(rules.tables[t].keys())
            print()
            print(f"## 표: {t}")
            print(md_table(cols, [[display(r.get(c, ""), rules.tables[t][c]["format"]) for c in cols]
                                  for r in rows]))
    if notes:
        print()
        print("## 참고")
        for n in notes:
            print(f"- {n}")
    if not problems:
        print()
        print("문제 없음")
    return 1 if problems else 0


def evaluate_rule(expr: str, env: Env) -> bool:
    from docs_common import evaluate
    val = evaluate(expr, env)
    if isinstance(val, bool):
        return val
    if isinstance(val, Decimal):
        return val != 0
    return bool(val)


if __name__ == "__main__":
    sys.exit(main())
