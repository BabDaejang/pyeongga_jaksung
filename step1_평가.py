# -*- coding: utf-8 -*-
"""
[1단계] 평가관 A — 제출물 엑셀을 읽어 학생별 [평가 카드]를 발행한다.

사용법:
    python step1_평가.py 제출물.xlsx
    python step1_평가.py 제출물.xlsx --팩트시트 팩트시트.txt --시트 "8반"

출력:
    cards/카드_{학번}_{이름}.md   : 학생별 평가 카드
    검수용_등급표.xlsx            : 교사 검수용 (수정등급/진행 열을 직접 편집)
"""
import argparse
import os
import re
import sys
import time
from pathlib import Path

from dotenv import load_dotenv
from openai import OpenAI
from openpyxl import Workbook, load_workbook

# ─────────── 설정 (본인 엑셀 구조에 맞게 열 문자를 수정하세요) ───────────
COL_학번 = "A"
COL_이름 = "B"
COL_에세이 = "D"      # D열: 에세이(서평)
COL_추가내용 = "E"    # E열: 추가 내용(2~4차시 활동)
COL_제목 = "F"        # F열: 제목('완성' 표기·교사 메모)
COL_첨부 = "G"        # G열: 첨부(페이지 촬영 사진 파일명)
시작행 = 2            # 데이터가 시작되는 행 (1행이 머리글이면 2)
# ──────────────────────────────────────────────────────────────────

BASE = Path(__file__).parent
load_dotenv(BASE / ".env")
MODEL = os.getenv("OPENAI_MODEL", "gpt-5.6-terra")


def cell(ws, col, row):
    v = ws[f"{col}{row}"].value
    return str(v).strip() if v is not None else ""


def call_openai(client, system_prompt, user_msg, retries=3):
    for i in range(retries):
        try:
            resp = client.chat.completions.create(
                model=MODEL,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_msg},
                ],
            )
            return resp.choices[0].message.content
        except Exception as e:
            if i == retries - 1:
                raise
            wait = 5 * (i + 1)
            print(f"  ! API 오류({e}) — {wait}초 후 재시도")
            time.sleep(wait)


def parse_grade(card_text):
    m = re.search(r"(?:배정|확정)\s*(\d)\s*등급", card_text)
    return int(m.group(1)) if m else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("제출물", help="제출물 xlsx 파일 경로")
    ap.add_argument("--팩트시트", help="도서 팩트시트 텍스트 파일 (선택)")
    ap.add_argument("--시트", help="시트 이름 (생략 시 첫 시트)")
    args = ap.parse_args()

    if not os.getenv("OPENAI_API_KEY"):
        sys.exit("OPENAI_API_KEY가 없습니다. .env 파일을 확인하세요.")

    system_prompt = (BASE / "prompts" / "평가관A.md").read_text(encoding="utf-8")
    팩트시트 = ""
    if args.팩트시트:
        팩트시트 = Path(args.팩트시트).read_text(encoding="utf-8")

    wb = load_workbook(args.제출물, data_only=True)
    ws = wb[args.시트] if args.시트 else wb.active

    cards_dir = BASE / "cards"
    cards_dir.mkdir(exist_ok=True)
    client = OpenAI()

    결과 = []
    for row in range(시작행, ws.max_row + 1):
        학번 = cell(ws, COL_학번, row)
        이름 = cell(ws, COL_이름, row)
        if not 학번 and not 이름:
            continue

        제출물원문 = (
            f"[학번] {학번}\n[이름] {이름}\n\n"
            f"[F열 제목]\n{cell(ws, COL_제목, row) or '(공란)'}\n\n"
            f"[D열 에세이]\n{cell(ws, COL_에세이, row) or '(공란)'}\n\n"
            f"[E열 추가 내용(2~4차시 활동)]\n{cell(ws, COL_추가내용, row) or '(공란)'}\n\n"
            f"[G열 첨부]\n{cell(ws, COL_첨부, row) or '(미첨부)'}"
        )
        user_msg = "다음 학생 1명의 제출물에 대해 [평가 카드]를 발행하라.\n\n"
        if 팩트시트:
            user_msg += f"=== 도서 팩트시트 ===\n{팩트시트}\n\n"
        user_msg += f"=== 학생 제출물 ===\n{제출물원문}"

        print(f"[{학번} {이름}] 평가 중...")
        card = call_openai(client, system_prompt, user_msg)

        card_file = cards_dir / f"카드_{학번}_{이름}.md"
        card_file.write_text(card, encoding="utf-8")

        등급 = parse_grade(card)
        경고 = "⚠️" if "⚠️" in card else ""
        결과.append([학번, 이름, 등급, "", "Y", 경고, card_file.name, 제출물원문])
        print(f"  → 배정 {등급}등급 {경고}  ({card_file.name})")

    # 검수용 엑셀 (제출물 원문도 함께 저장 → 2단계에서 사용)
    out = Workbook()
    s = out.active
    s.title = "검수"
    s.append(["학번", "이름", "배정등급", "수정등급(교사입력)", "진행(Y/N)", "경고", "카드파일", "제출물원문(수정금지)"])
    for r in 결과:
        s.append(r)
    out_path = BASE / "검수용_등급표.xlsx"
    out.save(out_path)

    print(f"\n완료: 학생 {len(결과)}명 / 카드 {len(결과)}장 발행")
    print(f"검수 파일: {out_path}")
    print("→ '수정등급' 열에 등급을 고치거나 '진행' 열을 N으로 바꾼 뒤 step2_작성.py를 실행하세요.")


if __name__ == "__main__":
    main()
