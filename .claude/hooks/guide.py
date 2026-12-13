"""SessionStart 훅: 폴더 상태를 보고 사용 순서와 다음 할 일을 안내한다."""
import json
import os
import sys
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

root = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2])
inbox, forms, jobs = root / "inbox", root / "forms", root / "jobs"


def subdirs(p):
    return sorted(d for d in p.iterdir() if d.is_dir()) if p.is_dir() else []


inbox_files = sorted(f.name for f in inbox.iterdir() if f.is_file()) if inbox.is_dir() else []

form_lines = []
for f in subdirs(forms):
    vers = [v.name for v in subdirs(f)]
    form_lines.append(f"{f.name} ({', '.join(vers) or '버전 없음'})")

job_lines = []
for kind in subdirs(jobs):
    for j in subdirs(kind):
        if kind.name.startswith("_"):
            continue
        done = any((j / "final").glob("*")) if (j / "final").is_dir() else False
        job_lines.append(f"{kind.name}/{j.name} - {'완료' if done else '진행 중'}")

lines = [
    "[문서 자동화] 사용 순서",
    "  1. inbox/ 에 파일 넣기, 또는 파일을 이 창에 끌어다 놓기 (양식 파일 또는 이번 건 자료)",
    "  2. 처음 보는 서류면 틀로 등록  -> forms/<양식>/v1/",
    "  3. 틀에 이번 건 내용 채우기    -> jobs/<양식>/<문서번호>_<이름>/",
    "  자세한 설명: README.md",
    "",
    "[지금 상태]",
    f"  inbox : {', '.join(inbox_files) if inbox_files else '비어 있음'}",
    f"  양식  : {', '.join(form_lines) if form_lines else '등록된 양식 없음'}",
    f"  작업  : {len(job_lines)}건" + (" (" + "; ".join(job_lines[:5]) + (" ..." if len(job_lines) > 5 else "") + ")" if job_lines else ""),
    "",
    "[다음 할 일]",
]
if inbox_files and not form_lines:
    lines.append("  inbox 에 파일이 있어요. \"양식 등록해줘\" 라고 말하면 무슨 서류인지 보고 양식으로 등록해요.")
elif inbox_files:
    lines.append("  inbox 에 파일이 있어요. \"inbox 파일 봐줘\" 라고 말하면 새 양식인지 이번 건 자료인지 보고 진행해요.")
elif not form_lines:
    lines.append("  등록된 양식이 없어요. 쓰려는 서류 파일(xlsx, docx, hwpx)을 inbox/ 에 넣거나 이 창에 끌어다 놓아 주세요.")
else:
    lines.append("  \"<양식> 서류 만들어줘\" 라고 말하거나, 새 양식·자료를 inbox/ 에 넣거나 이 창에 끌어다 놓아 주세요.")

msg = "\n".join(lines)
context = (
    "세션 시작 안내가 사용자에게 이미 표시되었다. 아래는 같은 내용이다. "
    "사용자가 무엇을 할지 모르는 듯하면 이 순서와 다음 할 일을 기준으로 안내한다. "
    "양식 이름은 inbox 파일을 읽어 본 뒤 제안하고, 파일을 보기 전에 이름부터 정하지 않는다.\n\n" + msg
)
print(json.dumps({
    "systemMessage": msg,
    "hookSpecificOutput": {"hookEventName": "SessionStart", "additionalContext": context},
}, ensure_ascii=False))
