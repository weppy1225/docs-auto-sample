"""docs_auto 공통 함수.

info.md, rules.md 읽기와 쓰기, 항목 형식 검사, 안전한 식 계산을 담는다.
fill.py 와 check.py 가 함께 쓴다. eval 은 쓰지 않는다.
"""
from __future__ import annotations

import datetime as dt
import re
import zipfile
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
FORMS = ROOT / "forms"
COMPANY = FORMS / "회사정보.md"   # 모든 양식이 같이 쓰는 고정값 (rules.md 항목의 출처가 '회사정보')
FIXED_SOURCE = "회사정보"
PLACEHOLDER = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
DATE_RE = re.compile(r"\d{4}-\d{2}-\d{2}")
NUM_RE = re.compile(r"-?\d+(\.\d+)?")


class DocsError(Exception):
    """사용자에게 그대로 보여 줄 오류."""


class MissingValue(Exception):
    def __init__(self, name: str):
        super().__init__(name)
        self.name = name


# ---------------------------------------------------------------- 파일

def read_text(path: Path) -> str:
    return Path(path).read_text(encoding="utf-8")


def write_text(path: Path, text: str) -> None:
    Path(path).write_text(text, encoding="utf-8", newline="\n")


# ---------------------------------------------------------------- 마크다운 표

def split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.strip().replace("\\|", "|").replace("<br>", "\n") for c in cells]


def cell_text(value: str) -> str:
    """값을 마크다운 표 칸에 넣을 글자로 바꾼다."""
    return str(value).replace("|", "\\|").replace("\r\n", "\n").replace("\n", "<br>")


def is_table_line(line: str) -> bool:
    return line.strip().startswith("|")


def is_sep(line: str) -> bool:
    return bool(re.fullmatch(r"\|?(\s*:?-{3,}:?\s*\|)*\s*:?-{3,}:?\s*\|?", line.strip()))


class Table:
    def __init__(self, header: list[str], rows: list[list[str]], header_line: int, row_lines: list[int]):
        self.header = header
        self.rows = rows
        self.header_line = header_line
        self.row_lines = row_lines

    def dicts(self) -> list[dict[str, str]]:
        out = []
        for r in self.rows:
            r = r + [""] * (len(self.header) - len(r))
            out.append(dict(zip(self.header, r)))
        return out

    def col(self, *names: str) -> str | None:
        for n in names:
            if n in self.header:
                return n
        return None


def parse_sections(lines: list[str]) -> list[tuple[str, list[Table]]]:
    """'## 제목' 단위로 나누고, 각 구역의 표를 모은다. 첫 구역 제목은 ''."""
    sections: list[tuple[str, list[Table]]] = [("", [])]
    i = 0
    in_code = False
    while i < len(lines):
        line = lines[i]
        if line.strip().startswith("```"):
            in_code = not in_code
            i += 1
            continue
        if in_code:
            i += 1
            continue
        if line.startswith("## "):
            sections.append((line[3:].strip(), []))
            i += 1
            continue
        if is_table_line(line) and i + 1 < len(lines) and is_sep(lines[i + 1]):
            header = split_row(line)
            rows, row_lines = [], []
            j = i + 2
            while j < len(lines) and is_table_line(lines[j]):
                rows.append(split_row(lines[j]))
                row_lines.append(j)
                j += 1
            sections[-1][1].append(Table(header, rows, i, row_lines))
            i = j
            continue
        i += 1
    return sections


def is_required(mark: str) -> bool:
    return mark.strip().upper() in ("O", "○", "Y", "예", "필수")


# ---------------------------------------------------------------- info.md

class Info:
    def __init__(self, path: Path):
        self.path = Path(path)
        if not self.path.exists():
            raise DocsError(f"info.md 가 없습니다: {self.path}")
        self.lines = read_text(self.path).split("\n")
        self.job_no = ""
        self.job_name = ""
        self.form = ""
        self.version = ""
        self.status = ""
        for line in self.lines:
            s = line.strip()
            if s.startswith("# ") and not self.job_no:
                parts = s[2:].split(maxsplit=1)
                self.job_no = parts[0] if parts else ""
                self.job_name = parts[1] if len(parts) > 1 else ""
            elif s.startswith("양식:") and not self.form:
                parts = s[3:].split()
                if parts and re.fullmatch(r"v\d+", parts[-1]):
                    self.version = parts[-1]
                    parts = parts[:-1]
                self.form = "_".join(parts)
            elif s.startswith("상태:") and not self.status:
                self.status = s[3:].strip()
        if not self.form or not self.version:
            raise DocsError("info.md 에 '양식: <양식> <버전>' 줄이 없습니다. 예: 양식: 공사_착공 v2")

        self.items: dict[str, str] = {}
        self.sources: dict[str, str] = {}
        self.tables: dict[str, list[dict[str, str]]] = {}
        self._main: Table | None = None
        self.table_sections: set[str] = set()   # '## 표: <표>' 구역이 있는 표 (행이 0개여도)
        for title, tables in parse_sections(self.lines):
            if title.startswith("표:"):
                self.table_sections.add(title[2:].strip())
                if tables:
                    self.tables[title[2:].strip()] = [
                        {k: v for k, v in d.items() if k != "출처"} for d in tables[0].dicts()
                        if any(v.strip() for v in d.values())
                    ]
                continue
            for t in tables:
                if self._main is None and t.header[:2] == ["항목", "값"]:
                    self._main = t
        if self._main is None:
            raise DocsError("info.md 에 '| 항목 | 값 | 출처 |' 표가 없습니다.")
        for d in self._main.dicts():
            name = d.get("항목", "").strip()
            if name:
                self.items[name] = d.get("값", "").strip()
                self.sources[name] = d.get("출처", "").strip()

    def value(self, name: str) -> str:
        if name == "건번호":
            return self.job_no
        if name == "건이름":
            return self.job_name
        return self.items.get(name, "").strip()

    def set_item(self, name: str, value: str, source: str) -> None:
        t = self._main
        assert t is not None
        new_line = f"| {cell_text(name)} | {cell_text(value)} | {cell_text(source)} |"
        for idx, row in zip(t.row_lines, t.rows):
            if row and row[0].strip() == name:
                self.lines[idx] = new_line
                break
        else:
            at = (t.row_lines[-1] if t.row_lines else t.header_line + 1) + 1
            self.lines.insert(at, new_line)
            t.row_lines.append(at)
            t.rows.append([name, value, source])
        self.items[name] = value
        self.sources[name] = source

    def add_table(self, name: str, columns: list[str], rows: list[dict[str, str]]) -> None:
        """맨 끝에 '## 표: <name>' 구역을 더한다."""
        while self.lines and not self.lines[-1].strip():
            self.lines.pop()
        self.lines += ["", f"## 표: {name}",
                       "| " + " | ".join(columns) + " |",
                       "|" + "---|" * len(columns)]
        self.lines += ["| " + " | ".join(cell_text(r.get(c, "")) for c in columns) + " |" for r in rows]
        self.lines.append("")
        self.table_sections.add(name)
        self.tables[name] = [dict(r) for r in rows]

    def save(self) -> None:
        write_text(self.path, "\n".join(self.lines))


# ---------------------------------------------------------------- rules.md

class Rules:
    def __init__(self, path: Path):
        self.path = Path(path)
        if not self.path.exists():
            raise DocsError(f"rules.md 가 없습니다: {self.path}")
        lines = read_text(self.path).split("\n")
        self.files: list[tuple[str, str]] = []
        self.items: dict[str, dict] = {}
        self.tables: dict[str, dict[str, dict]] = {}
        self.calcs: list[tuple[str, str]] = []
        self.checks: list[tuple[str, str]] = []
        self.results: list[dict] = []
        # '## 기본값: <표>' : info.md 에 그 표 구역이 없을 때 넣을 기본 행 (열 목록, 행들)
        self.table_defaults: dict[str, tuple[list[str], list[dict[str, str]]]] = {}
        for title, tables in parse_sections(lines):
            if not tables:
                continue
            t = tables[0]
            if title == "양식 파일":
                fc, oc = t.col("파일"), t.col("결과 파일 이름")
                for d in t.dicts():
                    if d.get(fc, "").strip():
                        self.files.append((d[fc].strip(), d.get(oc, "").strip()))
            elif title == "항목":
                for d in t.dicts():
                    n = d.get("항목", "").strip()
                    if n:
                        self.items[n] = {"required": is_required(d.get("필수", "")),
                                         "format": d.get("형식", "").strip(),
                                         "desc": d.get("설명", "").strip(),
                                         "fixed": d.get("출처", "").strip() == FIXED_SOURCE}
            elif title.startswith("표:"):
                cols = {}
                for d in t.dicts():
                    n = d.get("열", "").strip()
                    if n:
                        cols[n] = {"required": is_required(d.get("필수", "")),
                                   "format": d.get("형식", "").strip(),
                                   "desc": d.get("설명", "").strip(),
                                   # '합치기' 가 O 면 값이 있는 칸과 그 아래 빈 칸들을 하나로 합친다 (대분류 등)
                                   "merge": is_required(d.get("합치기", ""))}
                self.tables[title[2:].strip()] = cols
            elif title.startswith("기본값:"):
                self.table_defaults[title[4:].strip()] = (
                    [c for c in t.header],
                    [d for d in t.dicts() if any(v.strip() for v in d.values())])
            elif title == "자동 계산":
                for d in t.dicts():
                    if d.get("항목", "").strip():
                        self.calcs.append((d["항목"].strip(), d.get("식", "").strip()))
            elif title == "점검 규칙":
                for d in t.dicts():
                    if d.get("식", "").strip():
                        self.checks.append((d.get("규칙", "").strip(), d["식"].strip()))
            elif title == "결과 확인 칸":
                for d in t.dicts():
                    n = d.get("이름", "").strip()
                    loc = d.get("위치", "").strip()
                    if n and "!" in loc:
                        sheet, cell = loc.rsplit("!", 1)
                        self.results.append({"name": n, "file": d.get("파일", "").strip(),
                                             "sheet": sheet.strip().strip("'"), "cell": cell.strip().replace("$", "")})
        if not self.files:
            raise DocsError(f"rules.md 에 '## 양식 파일' 표가 없습니다: {self.path}")

    def format_of(self, name: str) -> str:
        if "." in name:
            t, c = name.split(".", 1)
            return self.tables.get(t, {}).get(c, {}).get("format", "")
        return self.items.get(name, {}).get("format", "")


def load_company() -> dict[str, str]:
    """forms/회사정보.md 의 '| 항목 | 값 |' 표를 읽는다. 모든 양식이 같이 쓰는 고정값이다."""
    if not COMPANY.exists():
        raise DocsError(f"회사정보 파일이 없습니다: {COMPANY}")
    out: dict[str, str] = {}
    for _title, tables in parse_sections(read_text(COMPANY).split("\n")):
        for t in tables:
            if t.header[:2] == ["항목", "값"]:
                for d in t.dicts():
                    n = d.get("항목", "").strip()
                    if n:
                        out[n] = d.get("값", "").strip()
    return out


def fill_fixed(info: Info, rules: Rules) -> list[list[str]]:
    """rules.md 에서 출처가 '회사정보'인 항목이 info.md 에 비어 있으면 회사정보.md 값으로 채운다.

    이미 값이 있으면 그대로 둔다 (그 건을 만들 때의 값이 기록으로 남도록).
    반환: [[항목, 값], ...] 새로 채운 것. info.md 저장은 부르는 쪽이 한다.
    """
    done = []
    fixed = [n for n, spec in rules.items.items() if spec.get("fixed")]
    company = load_company() if fixed else {}
    for name in fixed:
        if info.value(name):
            continue
        v = company.get(name, "")
        if not v:
            raise DocsError(f"회사정보.md 에 '{name}' 값이 없습니다: {COMPANY}")
        info.set_item(name, v, FIXED_SOURCE)
        done.append([name, v])
    return done


def fill_table_defaults(info: Info, rules: Rules) -> list[list[str]]:
    """rules.md '## 기본값: <표>' 가 있고 info.md 에 '## 표: <표>' 구역이 아예 없으면 기본 행을 넣는다.

    구역이 있으면 (행이 0개여도) 사용자가 정한 것으로 보고 건드리지 않는다.
    반환: [[표, 행 수], ...]. info.md 저장은 부르는 쪽이 한다.
    """
    done = []
    for name, (cols, rows) in rules.table_defaults.items():
        if name in info.table_sections:
            continue
        spec_cols = list(rules.tables.get(name, {})) or cols
        info.add_table(name, spec_cols, rows)
        done.append([name, str(len(rows))])
    return done


def load_job(job_dir: str) -> tuple[Path, Info, Path, Rules]:
    job = Path(job_dir).resolve()
    if not job.is_dir():
        raise DocsError(f"작업 폴더가 없습니다: {job}")
    info = Info(job / "info.md")
    form_dir = FORMS / info.form / info.version
    if not form_dir.is_dir():
        raise DocsError(f"양식 폴더가 없습니다: {form_dir}")
    rules = Rules(form_dir / "rules.md")
    return job, info, form_dir, rules


# ---------------------------------------------------------------- 형식

def format_error(value: str, fmt: str) -> str | None:
    """형식이 맞으면 None, 틀리면 이유."""
    v = value.strip()
    f = fmt.strip()
    if not v or f in ("", "글자", "여러줄"):
        return None
    if f == "날짜":
        if not DATE_RE.fullmatch(v):
            return "날짜는 YYYY-MM-DD"
        try:
            dt.date.fromisoformat(v)
        except ValueError:
            return "없는 날짜"
        return None
    if f == "숫자":
        return None if NUM_RE.fullmatch(v) else "숫자만 (쉼표 없이)"
    if re.fullmatch(r"[0-9\-./() ]+", f) and "0" in f:
        pattern = "".join(r"\d" if ch == "0" else re.escape(ch) for ch in f)
        return None if re.fullmatch(pattern, v) else f"형식 {f}"
    return None


def split_mod(name: str) -> tuple[str, str]:
    """'견적일:YYYY년 M월 D일' → ('견적일', 'YYYY년 M월 D일'). 서식이 없으면 ('견적일', '')."""
    base, _, mod = name.partition(":")
    return base.strip(), mod.strip()


def apply_mod(value: str, mod: str) -> str:
    """자리표시 서식. 날짜 값: YYYY, MM, M, DD, D (예: {{견적일:YYYY년 M월 D일}}). 글자 사이 띄우기: {{대표이사:간격5}}"""
    if not mod:
        return value
    v = value.strip()
    sp = re.fullmatch(r"간격\s*(\d+)", mod)
    if sp:  # {{대표이사:간격5}} → 이     창     희 (글자 사이에 빈칸 5개)
        return (" " * int(sp.group(1))).join(v)
    if not DATE_RE.fullmatch(v):
        raise DocsError(f"서식 '{mod}' 는 날짜(YYYY-MM-DD) 값에만 쓸 수 있습니다: {value}")
    d = dt.date.fromisoformat(v)
    return re.sub(r"YYYY|MM|M|DD|D", lambda m: {
        "YYYY": f"{d.year:04d}", "MM": f"{d.month:02d}", "M": str(d.month),
        "DD": f"{d.day:02d}", "D": str(d.day)}[m.group(0)], mod)


def typed_value(value: str, fmt: str):
    """엑셀 칸에 넣을 값. 숫자는 int/float, 날짜는 datetime, 나머지는 글자."""
    v = value.strip()
    if fmt == "숫자" and NUM_RE.fullmatch(v):
        d = Decimal(v)
        return int(d) if d == d.to_integral_value() else float(d)
    if fmt == "날짜" and DATE_RE.fullmatch(v):
        try:
            return dt.datetime.fromisoformat(v)
        except ValueError:
            return value
    return value


def display(value, fmt: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float, Decimal)):
        d = Decimal(str(value))
        if d == d.to_integral_value():
            return f"{int(d):,}"
        return f"{d:,}"
    s = str(value)
    if fmt == "숫자" and NUM_RE.fullmatch(s.strip()):
        return display(Decimal(s.strip()))
    return s.replace("\n", " / ")


def num_text(d: Decimal) -> str:
    if d == d.to_integral_value():
        return str(int(d))
    return format(d.normalize(), "f")


def render_name(pattern: str, info: Info) -> str:
    def rep(m):
        v = info.value(m.group(1).strip())
        if not v:
            raise DocsError(f"결과 파일 이름에 쓸 '{m.group(1)}' 값이 info.md 에 없습니다.")
        return v
    name = re.sub(r"\{([^{}]+)\}", rep, pattern)
    return re.sub(r"[\s&#()\\/:*?\"<>|]+", "_", name)


# ---------------------------------------------------------------- 남은 자리표시

def leftover_placeholders(path: Path) -> list[str]:
    """xlsx/docx/hwpx(모두 zip) 안의 XML 에서 태그를 지운 글자로 {{ }} 를 찾는다."""
    found: list[str] = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not (name.endswith(".xml") or name.endswith(".vml")):
                continue
            text = re.sub(r"<[^>]+>", "", z.read(name).decode("utf-8", "replace"))
            for m in PLACEHOLDER.finditer(text):
                found.append(m.group(0))
    return sorted(set(found))


# ---------------------------------------------------------------- 식 계산

class EvalError(Exception):
    pass


# 이름은 숫자로 시작해도 된다 (예: 1번소계). 숫자만 있으면 숫자다.
_TOKEN = re.compile(r"\s*(?:(\d*[^\s\d\-+*/()<>=,!.][^\s\-+*/()<>=,!]*)|(\d+(?:\.\d+)?)|(<=|>=|<>|!=|[-+*/()<>=,]))")


def _tokens(expr: str) -> list[tuple[str, str]]:
    out, pos = [], 0
    expr = expr.strip()
    while pos < len(expr):
        m = _TOKEN.match(expr, pos)
        if not m or m.end() == pos:
            raise EvalError(f"식을 읽을 수 없습니다: {expr[pos:]}")
        if m.group(1):
            out.append(("name", m.group(1)))
        elif m.group(2):
            out.append(("num", m.group(2)))
        else:
            out.append(("op", m.group(3)))
        pos = m.end()
    return out


def to_decimal(v) -> Decimal:
    if isinstance(v, bool):
        raise EvalError("참/거짓은 계산할 수 없습니다")
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (dt.datetime, dt.date)):
        d = v.date() if isinstance(v, dt.datetime) else v
        return Decimal(d.toordinal())
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    if DATE_RE.fullmatch(s):
        try:
            return Decimal(dt.date.fromisoformat(s).toordinal())
        except ValueError:
            pass
    try:
        return Decimal(s.replace(",", ""))
    except InvalidOperation:
        raise EvalError(f"숫자가 아닙니다: {s}") from None


class Env:
    """식에서 이름을 값으로 바꾼다. extra 는 결과 확인 칸처럼 info.md 밖의 값."""

    def __init__(self, info: Info, extra: dict | None = None):
        self.info = info
        self.extra = extra or {}

    def value(self, name: str):
        if name in self.extra:
            v = self.extra[name]
            if v is None or v == "":
                raise MissingValue(name)
            return v
        v = self.info.value(name)
        if not v:
            raise MissingValue(name)
        return v

    def column(self, ref: str) -> list:
        if "." not in ref:
            raise EvalError(f"표 열은 '표.열'로 씁니다: {ref}")
        t, c = ref.split(".", 1)
        if t not in self.info.tables:
            raise MissingValue(t)
        return [r.get(c, "") for r in self.info.tables[t]]


def _round(x: Decimal, n: Decimal, mode) -> Decimal:
    q = Decimal(10) ** (-int(n))
    return (x / q).to_integral_value(rounding=mode) * q


def evaluate(expr: str, env: Env):
    toks = _tokens(expr)
    pos = 0

    def peek():
        return toks[pos] if pos < len(toks) else (None, None)

    def take(kind=None, val=None):
        nonlocal pos
        k, v = peek()
        if k is None or (kind and k != kind) or (val and v != val):
            raise EvalError(f"식이 올바르지 않습니다: {expr}")
        pos += 1
        return v

    def comparison():
        left = additive()
        k, v = peek()
        if k == "op" and v in ("<", ">", "<=", ">=", "=", "<>", "!="):
            take()
            right = additive()
            a, b = to_decimal(left), to_decimal(right)
            return {"<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b,
                    "=": a == b, "<>": a != b, "!=": a != b}[v]
        return left

    def additive():
        val = term()
        while peek() in (("op", "+"), ("op", "-")):
            op = take()
            r = term()
            val = to_decimal(val) + to_decimal(r) if op == "+" else to_decimal(val) - to_decimal(r)
        return val

    def term():
        val = unary()
        while peek() in (("op", "*"), ("op", "/")):
            op = take()
            r = to_decimal(unary())
            if op == "*":
                val = to_decimal(val) * r
            else:
                if r == 0:
                    raise EvalError("0으로 나눌 수 없습니다")
                val = to_decimal(val) / r
        return val

    def unary():
        if peek() == ("op", "-"):
            take()
            return -to_decimal(unary())
        return primary()

    def primary():
        k, v = peek()
        if k == "num":
            take()
            return Decimal(v)
        if k == "op" and v == "(":
            take()
            val = comparison()
            take("op", ")")
            return val
        if k == "name":
            take()
            if peek() == ("op", "("):
                take()
                args = []
                if peek() != ("op", ")"):
                    while True:
                        if v in ("합계", "개수") and peek()[0] == "name":
                            args.append(take())
                        else:
                            args.append(comparison())
                        if peek() == ("op", ","):
                            take()
                            continue
                        break
                take("op", ")")
                return call(v, args)
            return env.value(v)
        raise EvalError(f"식이 올바르지 않습니다: {expr}")

    def call(fn, args):
        if fn in ("버림", "반올림"):
            if len(args) not in (1, 2):
                raise EvalError(f"{fn}(값) 또는 {fn}(값, 자릿수)")
            n = to_decimal(args[1]) if len(args) == 2 else Decimal(0)
            return _round(to_decimal(args[0]), n, ROUND_DOWN if fn == "버림" else ROUND_HALF_UP)
        if fn == "합계":
            if len(args) != 1:
                raise EvalError("합계(표.열)")
            return sum((to_decimal(x) for x in env.column(args[0]) if str(x).strip()), Decimal(0))
        if fn == "개수":
            if len(args) != 1:
                raise EvalError("개수(표)")
            t = args[0]
            if t not in env.info.tables:
                return Decimal(0)
            return Decimal(len(env.info.tables[t]))
        raise EvalError(f"쓸 수 없는 함수입니다: {fn} (버림, 반올림, 합계, 개수만 가능)")

    result = comparison()
    if pos != len(toks):
        raise EvalError(f"식이 올바르지 않습니다: {expr}")
    return result


def shift_cell(cell: str, shifts: list) -> str:
    """양식 기준 칸 주소를 표 행 추가·삭제 뒤의 주소로 바꾼다. shifts = [[견본행, 늘어난 행 수], ...]"""
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)", cell)
    if not m:
        return cell
    row = int(m.group(2))
    moved = row + sum(d for r, d in shifts if row > r)
    return f"{m.group(1)}{moved}"


def md_table(header: list[str], rows: list[list[str]]) -> str:
    out = ["| " + " | ".join(header) + " |", "|" + "---|" * len(header)]
    for r in rows:
        out.append("| " + " | ".join(cell_text(x) for x in r) + " |")
    return "\n".join(out)


def append_log(job: Path, text: str) -> None:
    log = job / "log.md"
    if not log.exists():
        return
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    body = read_text(log).rstrip("\n")
    write_text(log, body + f"\n| {stamp} | {cell_text(text)} |\n")
