"""채우기 도구.

사용: python .claude/skills/make/fill.py "<작업폴더>"

0. rules.md 항목 중 출처가 '회사정보'인 것이 info.md 에 비어 있으면 forms/회사정보.md 값으로 채운다.
   rules.md '## 기본값: <표>' 가 있고 info.md 에 그 표 구역이 없으면 기본 행을 넣는다.
1. rules.md '자동 계산' 항목이 info.md 에 비어 있으면 계산해서 info.md 에 채운다.
2. 양식 template/ 의 파일을 review/ 에 복사한 뒤, 복사본의 {{항목}} 을 info.md 값으로 바꾼다.
   - xlsx: xlwings(설치된 Excel)로 연다. 도형·수식이 유지되고, 저장할 때 다시 계산된다.
           {{표.열}} 이 있는 행은 info.md '## 표: <표>' 의 행 수만큼 복사해 채운다.
   - docx: python-docx. 여러 조각(run)으로 나뉜 자리표시도 처리한다.
   - hwpx: 압축 안 XML 에서 바꾼다. 자리표시가 태그로 쪼개져 있으면 오류로 알린다.
3. 어디에 무엇을 넣었는지 작업 폴더의 fill_map.json 에 남긴다 (check.py 가 서류 간 일치 점검에 씀).
forms/ 안의 파일에는 절대 쓰지 않는다.
"""
from __future__ import annotations

import json
import re
import shutil
import sys
import zipfile
from html import escape
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from docs_common import (FORMS, PLACEHOLDER, DocsError, Env, EvalError, MissingValue,  # noqa: E402
                         append_log, apply_mod, evaluate, fill_fixed, fill_table_defaults, load_job,
                         md_table, num_text, render_name, split_mod, typed_value)

XL_SHIFT_DOWN = -4121
# [시트!]A1:B2 꼴 범위. 1=따옴표 시트, 2=일반 시트, 3·4=시작 열·행, 5·6·7=끝 열·$·행
RANGE_RE = re.compile(
    r"(?:(?:'((?:[^']|'')+)'|([^\s'!=(),:+\-*/&<>^\"]+))!)?"
    r"(\$?[A-Z]{1,3}\$?)(\d+):(\$?[A-Z]{1,3})(\$?)(\d+)")


class Filler:
    def __init__(self, info, rules):
        self.info = info
        self.rules = rules
        self.unfilled: set[str] = set()
        self.map: list[dict] = []
        self.shifts: dict[str, dict[str, list]] = {}

    def lookup(self, name: str, row: dict | None = None) -> str | None:
        base, mod = split_mod(name)
        if mod:
            v = self.lookup(base, row)
            return apply_mod(v, mod) if v is not None else None
        if "." in name:
            t, c = name.split(".", 1)
            if row is not None and t in self.rules.tables:
                v = row.get(c, "").strip()
                return v if v else None
            return None
        v = self.info.value(name)
        return v if v else None

    def optional(self, name: str) -> bool:
        """rules.md 에 있는 선택 항목(필수 아님)이면 True. 값이 없을 때 자리표시를 지우고 비워 둔다."""
        base = split_mod(name)[0]
        spec = self.rules.items.get(base)
        return spec is not None and not spec["required"]

    # ------------------------------------------------------------ xlsx
    def fill_xlsx(self, path: Path, file_label: str) -> None:
        try:
            import xlwings as xw
        except ImportError:
            raise DocsError("xlwings 가 없습니다. 'pip install xlwings' 로 설치하세요.") from None
        app = xw.App(visible=False, add_book=False)
        try:
            app.display_alerts = False
            app.screen_updating = False
            wb = app.books.open(str(path), update_links=False)
            try:
                for ws in wb.sheets:
                    self._fill_sheet(app, ws, file_label)
                app.calculate()
                wb.save()
            finally:
                wb.close()
        finally:
            try:
                app.quit()
            except Exception:
                app.kill()

    @staticmethod
    def _grid(ws):
        ur = ws.used_range
        f = ur.formula
        if not isinstance(f, (tuple, list)):
            f = ((f,),)
        elif f and not isinstance(f[0], (tuple, list)):
            f = (tuple(f),) if ur.rows.count == 1 else tuple((x,) for x in f)
        return ur.row, ur.column, f

    def _cells_with_placeholders(self, ws):
        r0, c0, grid = self._grid(ws)
        out = []
        for i, row in enumerate(grid):
            for j, text in enumerate(row):
                if isinstance(text, str) and "{{" in text:
                    out.append((r0 + i, c0 + j, text))
        return out

    def _fill_sheet(self, app, ws, file_label: str) -> None:
        cells = self._cells_with_placeholders(ws)
        # 표 견본 행 찾기
        table_rows: dict[int, str] = {}
        for r, c, text in cells:
            for m in PLACEHOLDER.finditer(text):
                name = m.group(1)
                if "." in name and name.split(".", 1)[0] in self.rules.tables:
                    t = name.split(".", 1)[0]
                    if table_rows.get(r, t) != t:
                        raise DocsError(f"{ws.name} 시트 {r}행에 표가 두 개 섞여 있습니다.")
                    table_rows[r] = t
        # 아래 행부터 처리해야 위쪽 행 번호가 밀리지 않는다
        for r in sorted(table_rows, reverse=True):
            t = table_rows[r]
            rows = self.info.tables.get(t, [])
            self.shifts.setdefault(file_label, {}).setdefault(ws.name, []).append([r, len(rows) - 1])
            if not rows:
                ws.api.Rows(r).Delete()
                continue
            for _ in range(len(rows) - 1):
                ws.api.Rows(r).Copy()
                ws.api.Rows(r + 1).Insert(Shift=XL_SHIFT_DOWN)
            app.api.CutCopyMode = False
            if len(rows) > 1:
                self._extend_ranges(ws, r, r + len(rows) - 1)
            row_cells = [(c, text) for rr, c, text in cells if rr == r]
            for k, row in enumerate(rows):
                for c, text in row_cells:
                    self._write(ws, r + k, c, text, file_label, row)
            self._merge_runs(ws, t, r, rows, row_cells)
        # 하나짜리 값 (표 처리로 행이 밀렸으니 다시 읽는다)
        for r, c, text in self._cells_with_placeholders(ws):
            self._write(ws, r, c, text, file_label, None)
        # 도형·텍스트상자
        for shp in ws.shapes:
            try:
                tr = shp.api.TextFrame2.TextRange
                text = tr.Text
            except Exception:
                continue
            if "{{" not in text:
                continue
            for m in list(PLACEHOLDER.finditer(text)):
                v = self.lookup(m.group(1))
                if v is None:
                    if not self.optional(m.group(1)):
                        self.unfilled.add(m.group(0))
                        continue
                    v = ""
                try:
                    tr.Replace(m.group(0), v)
                except Exception:
                    tr.Text = tr.Text.replace(m.group(0), v, 1)
                self.map.append({"file": file_label, "sheet": ws.name, "cell": f"도형:{shp.name}",
                                 "item": m.group(1), "value": v, "whole": False})

    def _merge_runs(self, ws, t: str, r: int, rows: list, row_cells: list) -> None:
        """rules.md 표 열의 '합치기' 가 O 인 열: 값이 있는 칸과 바로 아래 빈 칸들을 하나로 합친다.

        예: 대분류가 '입고' 인 줄 다음에 대분류가 빈 줄 3개가 오면 4칸을 합친다.
        """
        spec = self.rules.tables.get(t, {})
        for c, text in row_cells:
            m = PLACEHOLDER.fullmatch(text.strip())
            if not m or "." not in m.group(1):
                continue
            col = m.group(1).split(".", 1)[1]
            if not spec.get(col, {}).get("merge"):
                continue
            start = None
            for k in range(len(rows) + 1):
                filled = k < len(rows) and bool(rows[k].get(col, "").strip())
                if k == len(rows) or filled:
                    if start is not None and k - 1 > start:
                        ws.range((r + start, c), (r + k - 1, c)).merge()
                    start = k if filled else None

    def _extend_ranges(self, ws, r: int, last: int) -> None:
        """견본 행(r)에서 끝나는 범위(예: SUM(F12:F12), SUM(F5:F12))를 last 행까지 늘린다.

        Excel 은 범위 끝 바로 아래에 행을 넣으면 범위를 늘리지 않기 때문이다.
        같은 시트의 수식과, 이 시트 이름을 붙여 참조하는 다른 시트의 수식을 고친다.
        """
        target = ws.name

        def fix(formula: str, own_sheet: str) -> str:
            def rep(m):
                sheet = (m.group(1) or "").replace("''", "'") or m.group(2) or own_sheet
                if sheet != target or int(m.group(7)) != r or int(m.group(4)) > r:
                    return m.group(0)
                return m.group(0)[: m.start(7) - m.start(0)] + str(last)
            return RANGE_RE.sub(rep, formula)

        for sh in ws.book.sheets:
            r0, c0, grid = self._grid(sh)
            for i, row in enumerate(grid):
                if sh.name == target and r <= r0 + i <= last:
                    continue  # 견본 행과 그 복사본 안의 수식(예: =SUM(F4:F4)/20)은 제 행만 보므로 늘리지 않는다
                for j, f in enumerate(row):
                    if isinstance(f, str) and f.startswith("=") and ":" in f:
                        new = fix(f, sh.name)
                        if new != f:
                            sh.range((r0 + i, c0 + j)).formula = new

    def _write(self, ws, r: int, c: int, text: str, file_label: str, row: dict | None) -> None:
        rng = ws.range((r, c))
        addr = rng.get_address(False, False)
        whole = PLACEHOLDER.fullmatch(text)  # 앞뒤 빈칸이 있으면 빈칸(위치 맞춤)을 지키도록 부분 바꾸기로 처리
        if whole and not text.startswith("="):
            name = whole.group(1)
            v = self.lookup(name, row)
            if v is None:
                if row is not None or self.optional(name):
                    rng.value = None  # 표·선택 항목의 빈 칸은 비운다 (필수 누락은 check.py 가 잡는다)
                else:
                    self.unfilled.add(text.strip())
                return
            typed = typed_value(v, self.rules.format_of(name))
            rng.value = ("'" + typed) if isinstance(typed, str) else typed
            self.map.append({"file": file_label, "sheet": ws.name, "cell": addr, "item": name,
                             "value": v, "whole": True})
            return

        used = []

        spans = []  # (시작, 끝, 넣을 글자): 글자 단위로 바꿔 칸 안의 부분 서식(빨간 글자, 자간)을 지킨다

        def rep(m):
            v = self.lookup(m.group(1), row)
            if v is None:
                if (row is not None and "." in m.group(1)) or self.optional(m.group(1)):
                    spans.append((m.start(), m.end(), ""))
                    return ""
                self.unfilled.add(m.group(0))
                return m.group(0)
            used.append((m.group(1), v))
            spans.append((m.start(), m.end(), v))
            return v.replace('"', '""') if text.startswith("=") else v

        new = PLACEHOLDER.sub(rep, text)
        if new == text:
            return
        if text.startswith("="):
            rng.formula = new
        else:
            try:
                # 글자 위치는 표시 글자(api.Text, 서식 빈칸이 붙을 수 있음)가 아니라 저장된 값 기준으로 센다.
                # 255자가 넘는 칸은 Excel 이 글자 단위 바꾸기를 하지 않으므로 값 전체를 쓴다.
                if rng.value != text or len(text) > 255:
                    raise ValueError
                for a, b, v in reversed(spans):
                    rng.api.GetCharacters(a + 1, b - a).Text = v
                if rng.value != new:
                    raise ValueError
            except Exception:
                rng.value = "'" + new
        for name, v in used:
            self.map.append({"file": file_label, "sheet": ws.name, "cell": addr, "item": name,
                             "value": v, "whole": False})

    # ------------------------------------------------------------ docx
    def fill_docx(self, path: Path, file_label: str) -> None:
        try:
            from docx import Document
        except ImportError:
            raise DocsError("python-docx 가 없습니다. 'pip install python-docx' 로 설치하세요.") from None
        doc = Document(str(path))

        def tables_paras(tables):
            for tb in tables:
                for rw in tb.rows:
                    for cell in rw.cells:
                        yield from cell.paragraphs
                        yield from tables_paras(cell.tables)

        def container_paras(c):
            yield from c.paragraphs
            yield from tables_paras(c.tables)

        paras = list(container_paras(doc))
        for sec in doc.sections:
            for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer,
                         sec.even_page_header, sec.even_page_footer):
                if part is not None and not part.is_linked_to_previous:
                    paras.extend(container_paras(part))
        seen = set()
        for p in paras:
            if id(p._p) in seen:
                continue
            seen.add(id(p._p))
            self._docx_paragraph(p, file_label)
        doc.save(str(path))

    def _docx_paragraph(self, p, file_label: str) -> None:
        runs = p.runs
        full = "".join(r.text for r in runs)
        if "{{" not in full:
            return
        for m in reversed(list(PLACEHOLDER.finditer(full))):
            name = m.group(1)
            if "." in name and name.split(".", 1)[0] in self.rules.tables:
                raise DocsError("워드 양식의 표 항목({{표.열}})은 아직 지원하지 않습니다.")
            v = self.lookup(name)
            if v is None:
                if not self.optional(name):
                    self.unfilled.add(m.group(0))
                    continue
                v = ""
            start, end = m.span()
            pos = 0
            first = last = None
            for idx, r in enumerate(runs):
                rs, re_ = pos, pos + len(r.text)
                if first is None and rs <= start < re_:
                    first = (idx, start - rs)
                if rs < end <= re_:
                    last = (idx, end - rs)
                    break
                pos = re_
            if first is None or last is None:
                self.unfilled.add(m.group(0))
                continue
            fi, fo = first
            li, lo = last
            if fi == li:
                t = runs[fi].text
                runs[fi].text = t[:fo] + v + t[lo:]
            else:
                runs[fi].text = runs[fi].text[:fo] + v
                for k in range(fi + 1, li):
                    runs[k].text = ""
                runs[li].text = runs[li].text[lo:]
            self.map.append({"file": file_label, "item": name, "value": v, "whole": False})

    # ------------------------------------------------------------ hwpx
    def fill_hwpx(self, path: Path, file_label: str) -> None:
        with zipfile.ZipFile(path) as z:
            entries = [(zi, z.read(zi.filename)) for zi in z.infolist()]
        out = []
        for zi, data in entries:
            if zi.filename.endswith(".xml"):
                text = data.decode("utf-8")

                def rep(m):
                    name = m.group(1)
                    v = self.lookup(name)
                    if v is None:
                        if self.optional(name):
                            return ""
                        self.unfilled.add(m.group(0))
                        return m.group(0)
                    self.map.append({"file": file_label, "item": name, "value": v, "whole": False})
                    return escape(v, quote=False)

                new = PLACEHOLDER.sub(rep, text)
                stripped = re.sub(r"<[^>]+>", "", new)
                for m in PLACEHOLDER.finditer(stripped):
                    if m.group(0) not in new and self.lookup(m.group(1)) is not None:
                        raise DocsError(f"한글 양식의 자리표시 {m.group(0)} 가 서식 때문에 쪼개져 있습니다. "
                                        "양식에서 자리표시를 한 번에 다시 입력하세요.")
                data = new.encode("utf-8")
            out.append((zi, data))
        tmp = path.with_suffix(".tmp")
        with zipfile.ZipFile(tmp, "w") as z:
            for zi, data in out:
                z.writestr(zi, data, compress_type=zi.compress_type)
        tmp.replace(path)


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        print('사용: python .claude/skills/make/fill.py "<작업폴더>"')
        return 2
    try:
        job, info, form_dir, rules = load_job(sys.argv[1])

        # 0. 회사정보 고정값 (자동 계산 식에서 쓸 수 있도록 먼저)
        fixed_rows = fill_fixed(info, rules)
        default_rows = fill_table_defaults(info, rules)
        if fixed_rows or default_rows:
            info.save()

        # 1. 자동 계산
        calc_rows = []
        for name, expr in rules.calcs:
            if info.value(name):
                continue
            try:
                val = evaluate(expr, Env(info))
            except MissingValue as e:
                calc_rows.append([name, "", f"계산 못함: '{e.name}' 값 없음"])
                continue
            except EvalError as e:
                calc_rows.append([name, "", f"계산 못함: {e}"])
                continue
            text = num_text(val) if not isinstance(val, bool) else str(val)
            info.set_item(name, text, "자동 계산")
            calc_rows.append([name, text, "자동 계산해 info.md 에 채움"])
        if any(r[1] for r in calc_rows):
            info.save()

        # 2. 채우기
        review = job / "review"
        review.mkdir(exist_ok=True)
        filler = Filler(info, rules)
        made = []
        for tpl, out_pattern in rules.files:
            src = form_dir / "template" / tpl
            if not src.exists():
                raise DocsError(f"양식 파일이 없습니다: {src}")
            out = review / render_name(out_pattern or tpl, info)
            if FORMS.resolve() in out.resolve().parents:
                raise DocsError("forms/ 안에는 저장할 수 없습니다.")
            try:
                shutil.copy2(src, out)
            except PermissionError:
                raise DocsError(f"{out.name} 이(가) 열려 있습니다. 파일을 닫고 다시 실행하세요.") from None
            ext = out.suffix.lower()
            if ext in (".xlsx", ".xlsm"):
                filler.fill_xlsx(out, tpl)
            elif ext == ".docx":
                filler.fill_docx(out, tpl)
            elif ext == ".hwpx":
                filler.fill_hwpx(out, tpl)
            else:
                raise DocsError(f"지원하지 않는 형식입니다: {out.name} (xlsx, docx, hwpx 만 가능)")
            made.append(out.name)

        (job / "fill_map.json").write_text(
            json.dumps({"files": {tpl: render_name(p or tpl, info) for tpl, p in rules.files},
                        "row_shifts": filler.shifts,
                        "placements": filler.map}, ensure_ascii=False, indent=1),
            encoding="utf-8")

        # 3. 출력
        if fixed_rows:
            print("## 회사정보에서 가져옴 (forms/회사정보.md)")
            print(md_table(["항목", "값"], fixed_rows))
            print()
        if default_rows:
            print("## 기본값에서 넣은 표 (rules.md '기본값', info.md 에서 고치면 됨)")
            print(md_table(["표", "행 수"], default_rows))
            print()
        if calc_rows:
            print("## 자동 계산")
            print(md_table(["항목", "값", "결과"], calc_rows))
            print()
        print("## 만든 초안 (review/)")
        print(md_table(["파일"], [[m] for m in made]))
        print()
        if filler.unfilled:
            print("## 채우지 못한 자리표시 (info.md 에 값이 없음)")
            print(md_table(["자리표시"], [[u] for u in sorted(filler.unfilled)]))
        else:
            print("채우지 못한 자리표시: 없음")
        append_log(job, f"fill.py: 초안 {len(made)}개 작성 ({info.form} {info.version})"
                   + (f", 못 채운 자리표시 {len(filler.unfilled)}개" if filler.unfilled else ""))
        return 0
    except DocsError as e:
        print(f"오류: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
