#!/usr/bin/env python3
"""통화 내용 요약 -> 엑셀 정리 도우미.

사용 흐름:
  1. 갤럭시 통화 자동 변환 텍스트를 복사
  2. 이 스크립트를 실행: python call_summary.py
  3. 안내에 따라 텍스트/요약 결과를 붙여넣기
"""

import os
import re
import sys
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    print("openpyxl이 설치되어 있지 않습니다.")
    print("아래 명령어를 실행한 뒤 다시 시도하세요:")
    print("  pip install openpyxl")
    sys.exit(1)


HEADERS = [
    "통화일시",
    "상대방",
    "통화시간",
    "주제",
    "주요내용",
    "핵심키워드",
    "후속조치",
    "원본전체",
]
COLUMN_WIDTHS = [18, 14, 10, 30, 45, 25, 30, 50]
END_MARKER = "끝"
FILE_NAME = "통화기록.xlsx"


def find_save_dir() -> Path:
    """엑셀을 저장할 폴더를 찾는다. 다운로드 폴더 우선."""
    candidates = [
        os.environ.get("CALL_SUMMARY_DIR"),
        "/storage/emulated/0/Download",
        os.path.expanduser("~/storage/downloads"),
        os.path.expanduser("~/Downloads"),
    ]
    for path in candidates:
        if not path:
            continue
        p = Path(path)
        if p.is_dir() and os.access(p, os.W_OK):
            return p
    fallback = Path(__file__).resolve().parent / "output"
    fallback.mkdir(parents=True, exist_ok=True)
    return fallback


def banner(title: str) -> None:
    line = "=" * 56
    print(line)
    print(title)
    print(line)


def read_multiline(prompt: str) -> str:
    """여러 줄 입력을 받는다. 빈 줄에 '끝'을 입력하면 종료."""
    print(prompt)
    print(f"  (다 입력했으면 새 줄에 '{END_MARKER}' 만 적고 엔터)")
    print("-" * 56)
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == END_MARKER:
            break
        lines.append(line)
    return "\n".join(lines).strip()


def make_claude_prompt(call_text: str) -> str:
    return (
        "다음은 전화 통화를 글자로 옮긴 내용입니다.\n"
        "아래 형식 그대로 한국어로 정리해 주세요. 형식을 절대 바꾸지 말고\n"
        "각 항목 제목([주제], [주요내용], [핵심키워드], [후속조치])을 그대로 써 주세요.\n\n"
        "[주제]\n"
        "(한 줄로 핵심 주제)\n\n"
        "[주요내용]\n"
        "- (불릿 포인트로 3~5개)\n\n"
        "[핵심키워드]\n"
        "(쉼표로 구분된 단어 3~6개)\n\n"
        "[후속조치]\n"
        "- (해야 할 일이 있으면 불릿으로. 없으면 \"없음\")\n\n"
        "---- 통화 내용 시작 ----\n"
        f"{call_text}\n"
        "---- 통화 내용 끝 ----\n"
    )


def parse_claude_response(text: str) -> dict[str, str]:
    sections = {"주제": "", "주요내용": "", "핵심키워드": "", "후속조치": ""}
    pattern = r"\[(주제|주요내용|핵심키워드|후속조치)\]\s*\n(.*?)(?=\n\s*\[(?:주제|주요내용|핵심키워드|후속조치)\]|\Z)"
    for name, content in re.findall(pattern, text, flags=re.DOTALL):
        sections[name] = content.strip()
    return sections


def save_to_excel(save_path: Path, row_data: list[str]) -> None:
    save_path.parent.mkdir(parents=True, exist_ok=True)
    if save_path.exists():
        wb = load_workbook(save_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "통화기록"
        ws.append(HEADERS)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="4472C4")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for idx, width in enumerate(COLUMN_WIDTHS, start=1):
            ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = width
        ws.freeze_panes = "A2"

    ws.append(row_data)
    last_row = ws.max_row
    for cell in ws[last_row]:
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(save_path)


def main() -> int:
    banner("통화 내용 요약 -> 엑셀 정리 프로그램")
    print()
    print("진행 순서:")
    print("  1) 갤럭시에서 변환된 통화 글자를 붙여넣기")
    print("  2) 상대방, 통화시간 입력")
    print("  3) 만들어진 질문을 Claude.ai에 붙여넣고 답 받기")
    print("  4) 받은 답을 다시 여기에 붙여넣기")
    print("  5) 엑셀에 자동 저장")
    print()

    call_text = read_multiline("[1단계] 통화 자동 변환 텍스트를 붙여넣어 주세요.")
    if not call_text:
        print("내용이 비어 있어 종료합니다.")
        return 1

    print()
    counterpart = input("[2단계] 상대방 이름/번호: ").strip() or "(미입력)"
    duration = input("[3단계] 통화 시간 (예: 5분): ").strip() or "(미입력)"

    prompt = make_claude_prompt(call_text)
    print()
    banner("[4단계] 아래 내용을 모두 복사해 Claude.ai 에 붙여넣으세요.")
    print()
    print(prompt)
    banner("복사하셨으면 Enter 키를 눌러 다음 단계로 진행하세요.")
    try:
        input()
    except EOFError:
        pass

    response = read_multiline("[5단계] Claude.ai 의 답변 전체를 붙여넣어 주세요.")
    if not response:
        print("답변이 비어 있어 종료합니다.")
        return 1

    sections = parse_claude_response(response)
    if not any(sections.values()):
        print()
        print("답변에서 [주제], [주요내용] 같은 항목을 찾지 못했습니다.")
        print("형식이 어긋났을 수 있으니, 답변 전체를 '주요내용' 칸에 그대로 저장합니다.")
        sections["주요내용"] = response

    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    row = [
        now,
        counterpart,
        duration,
        sections["주제"],
        sections["주요내용"],
        sections["핵심키워드"],
        sections["후속조치"],
        call_text,
    ]

    save_dir = find_save_dir()
    save_path = save_dir / FILE_NAME
    save_to_excel(save_path, row)

    print()
    banner("저장 완료")
    print(f"파일 위치: {save_path}")
    if str(save_path).startswith("/storage/emulated/0/Download"):
        print("폰에서 열기: '내 파일' 앱 -> Download -> 통화기록.xlsx")
    print()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n중단했습니다.")
        sys.exit(130)
