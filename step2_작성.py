# -*- coding: utf-8 -*-
"""
[2단계] 작성관 B — 반 전체 평가표(md)와 원자료(xlsx)를 읽어 생기부 문안을 작성하고,
나이스 업로드 양식(과목별세부능력및특기사항) xlsx 하나로 저장한다.

입력 (기본값, --옵션으로 변경 가능):
  cards/수행평가 평가관 A 결과 1-9.md : 반 전체 학생의 [평가 카드]가 들어 있는 평가표
  cards/1-9 처리.xlsx                 : 제출물 원자료 (A:ID B:학번 C:이름 D:에세이 E:추가내용 F:제목 G:첨부)

사용법:
    python step2_작성.py
    python step2_작성.py --드라이런                  # API 호출 없이 카드·원자료 매칭만 점검
    python step2_작성.py --제외 10905,10920          # 특정 학번은 문안 작성 제외(행은 유지, 세특 공란)
    python step2_작성.py --카드 "cards/....md" --원자료 "cards/....xlsx"

출력:
    문안/문안_{학번}_{이름}.md                       : 학생별 전체 출력(문안+근거 매핑표+자기검증)
    2026_1학기_1학년_1_통합사회1_과목세특_{반}.xlsx  : 나이스 양식 통합 파일 (J열=세특)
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
from openpyxl.styles import Alignment

# ─────────── 설정 (학교·과목 정보에 맞게 수정하세요) ───────────
학년도 = "2026"
학기 = "1"
학년 = "1"
과목 = "통합사회1"
과목코드 = "0003000044"     # 나이스 양식과 동일하게 문자열로 유지 (앞자리 0 보존)
양식구분 = "1"              # 출력 파일명의 "..._1학년_1_통합사회1_..." 가운데 토큰

기본_카드MD = "cards/수행평가 평가관 A 결과 1-9.md"
기본_원자료 = "cards/1-9 처리.xlsx"

# 원자료 열 배치 (step1과 동일)
COL_학번 = "B"
COL_이름 = "C"
COL_에세이 = "D"
COL_추가내용 = "E"
COL_제목 = "F"
COL_첨부 = "G"

# 이름 뒤 [태그] → 나이스 '학적변동구분' 값. 목록에 없는 태그는 태그 문자열 그대로 기록.
학적변동_매핑 = {"자퇴": "자퇴", "전입학": "재학"}
작성제외_태그 = {"자퇴", "전출", "제적"}   # 이 태그가 붙은 학생은 API 호출 없이 세특 공란

# 나이스 양식 (폴더의 견본 파일이 있으면 머리글·열너비를 그대로 복사)
양식견본 = "2026_1학기_1학년_1_통합사회1_과목세특_7.xlsx"
양식_시트명 = "과목별세부능력및특기사항"
양식_머리글 = ["학년도", "학기", "학년", "학생개인번호", "과목", "과목코드",
             "반/번호", "성명", "학적변동\r\n구분", "세부능력 및 특기사항", "영재·발명교육 기록사항"]
양식_열너비 = {"A": 7.1, "B": 7.1, "C": 7.1, "D": 11.4, "E": 7.1, "F": 7.1,
             "G": 14.3, "H": 14.3, "I": 11.4, "J": 57.1, "K": 28.6}
# ──────────────────────────────────────────────────────────────

BASE = Path(__file__).parent
load_dotenv(BASE / ".env")
MODEL = os.getenv("OPENAI_MODEL", "gpt-5.6-terra")

카드머리글_RE = re.compile(r"^#{1,6}\s.*평가\s*카드", re.M)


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


def split_카드(md_text):
    """반 전체 평가표 md에서 '### [평가 카드: 학번 이름]' 단위로 잘라 {학번: 카드본문} 반환."""
    heads = []
    for m in 카드머리글_RE.finditer(md_text):
        line_end = md_text.find("\n", m.start())
        line = md_text[m.start(): line_end if line_end != -1 else len(md_text)]
        num = re.search(r"\d{5}", line)
        if num:
            heads.append((m.start(), num.group()))
    cards = {}
    for i, (pos, 학번) in enumerate(heads):
        end = heads[i + 1][0] if i + 1 < len(heads) else len(md_text)
        body = md_text[pos:end].rstrip()
        body = re.sub(r"\n─+\s*$", "", body).rstrip()   # 카드 사이 구분선 제거
        cards[학번] = body
    return cards


def cell(ws, col, row):
    v = ws[f"{col}{row}"].value
    return str(v).strip() if v is not None else ""


def 이름_분리(이름원문):
    """'문하린 [자퇴]' → ('문하린', '자퇴'), 태그 없으면 ('이름', None)."""
    tag = re.search(r"\[([^\]]+)\]", 이름원문)
    성명 = re.sub(r"\[[^\]]*\]", "", 이름원문).strip()
    return 성명, (tag.group(1).strip() if tag else None)


def 반번호(학번):
    """'10901' → ('9', '9/1'). 형식이 다르면 반은 빈 문자열, 반/번호는 학번 그대로."""
    m = re.fullmatch(r"(\d)(\d{2})(\d{2})", str(학번).strip())
    if not m:
        return "", str(학번)
    return str(int(m.group(2))), f"{int(m.group(2))}/{int(m.group(3))}"


def extract_문구(output_text, 학번):
    """출력 맨 끝의 '엑셀 복붙용 통합표'에서 해당 학번 행의 문구를 추출."""
    rows = re.findall(r"^\|([^|\n]*)\|([^|\n]*)\|([^|\n]*)\|?\s*$", output_text, re.M)
    for a, b, c in reversed(rows):
        if str(학번) in a:
            return c.strip().strip("*").strip()
    # 예비: 학번이 들어간 표 행에서 가장 긴 칸을 문구로 간주
    for line in reversed(output_text.splitlines()):
        if line.lstrip().startswith("|") and str(학번) in line:
            칸들 = [c.strip().strip("*").strip() for c in line.strip().strip("|").split("|")]
            후보 = max(칸들, key=len, default="")
            if len(후보) > 50:
                return 후보
    return None


def 양식_불러오기():
    """폴더의 나이스 견본 파일이 있으면 머리글·열너비를 그대로 읽어 온다."""
    견본 = BASE / 양식견본
    if not 견본.exists():
        return 양식_머리글, 양식_열너비
    ws = load_workbook(견본).active
    머리글 = [ws.cell(row=1, column=c).value or 양식_머리글[c - 1] for c in range(1, 12)]
    너비 = {k: d.width for k, d in ws.column_dimensions.items() if d.width}
    return 머리글, (너비 or 양식_열너비)


def 나이스_저장(rows, out_path):
    """rows: [학년도..영재] 11칸 문자열 리스트. 전 셀 텍스트 서식(@)으로 저장."""
    머리글, 너비 = 양식_불러오기()
    wb = Workbook()
    ws = wb.active
    ws.title = 양식_시트명
    for col, 값 in enumerate(머리글, 1):
        c = ws.cell(row=1, column=col, value=값)
        c.number_format = "@"
    for r, row in enumerate(rows, 2):
        for col, 값 in enumerate(row, 1):
            c = ws.cell(row=r, column=col, value=str(값) if 값 is not None else "")
            c.number_format = "@"
            if col == 10:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for letter, w in 너비.items():
        ws.column_dimensions[letter].width = w
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description="작성관 B — 평가표 md + 원자료 xlsx → 나이스 양식 xlsx")
    ap.add_argument("--카드", default=기본_카드MD, help="반 전체 평가표 md 경로")
    ap.add_argument("--원자료", default=기본_원자료, help="제출물 원자료 xlsx 경로")
    ap.add_argument("--시트", help="원자료 시트 이름 (생략 시 첫 시트)")
    ap.add_argument("--제외", default="", help="문안 작성에서 제외할 학번 (쉼표 구분, 행은 유지)")
    ap.add_argument("--드라이런", action="store_true", help="API 호출 없이 카드·원자료 매칭만 점검")
    args = ap.parse_args()

    if not args.드라이런 and not os.getenv("OPENAI_API_KEY"):
        sys.exit("OPENAI_API_KEY가 없습니다. .env 파일을 확인하세요.")

    카드경로 = (BASE / args.카드) if not Path(args.카드).is_absolute() else Path(args.카드)
    원자료경로 = (BASE / args.원자료) if not Path(args.원자료).is_absolute() else Path(args.원자료)
    for p in (카드경로, 원자료경로):
        if not p.exists():
            sys.exit(f"파일이 없습니다: {p}")

    system_prompt = (BASE / "prompts" / "작성관B.md").read_text(encoding="utf-8")
    카드모음 = split_카드(카드경로.read_text(encoding="utf-8"))
    print(f"평가표에서 카드 {len(카드모음)}장 인식: {카드경로.name}")

    wb = load_workbook(원자료경로, data_only=True)
    ws = wb[args.시트] if args.시트 else wb.active
    시작행 = 1 if re.fullmatch(r"\d{4,6}", cell(ws, COL_학번, 1)) else 2   # 머리글 유무 자동 판별

    제외목록 = {s.strip() for s in args.제외.split(",") if s.strip()}
    out_dir = BASE / "문안"
    out_dir.mkdir(exist_ok=True)
    client = None if args.드라이런 else OpenAI()

    nrows, 건너뜀, 실패 = [], [], []
    반들 = []
    for row in range(시작행, ws.max_row + 1):
        학번 = cell(ws, COL_학번, row)
        이름원문 = cell(ws, COL_이름, row)
        if not 학번 and not 이름원문:
            continue
        성명, 태그 = 이름_분리(이름원문)
        반, 반및번호 = 반번호(학번)
        if 반:
            반들.append(반)
        학적 = 학적변동_매핑.get(태그, 태그) if 태그 else "재학"

        card = 카드모음.get(학번)
        에세이 = cell(ws, COL_에세이, row)
        추가 = cell(ws, COL_추가내용, row)

        사유 = None
        if 학번 in 제외목록:
            사유 = "제외 목록"
        elif 태그 in 작성제외_태그:
            사유 = f"학적변동({태그})"
        elif not 에세이 and not 추가:
            사유 = "제출물 전면 공란"
        elif card is None:
            사유 = "평가 카드 없음"

        문구 = ""
        if 사유:
            건너뜀.append(f"{학번} {성명} — {사유}")
            print(f"[{학번} {성명}] 건너뜀 ({사유})")
        elif args.드라이런:
            print(f"[{학번} {성명}] 확인 — 카드 {len(card):,}자 / 에세이 {len(에세이):,}자 / 추가 {len(추가):,}자")
        else:
            제출물원문 = (
                f"[학번] {학번}\n[이름] {성명}\n\n"
                f"[F열 제목]\n{cell(ws, COL_제목, row) or '(공란)'}\n\n"
                f"[D열 에세이]\n{에세이 or '(공란)'}\n\n"
                f"[E열 추가 내용(2~4차시 활동)]\n{추가 or '(공란)'}\n\n"
                f"[G열 첨부]\n{cell(ws, COL_첨부, row) or '(미첨부)'}"
            )
            user_msg = (
                "다음 [평가 카드]와 해당 학생의 제출물 원문으로 생기부 문안을 작성하라.\n\n"
                f"=== 평가 카드 ===\n{card}\n\n"
                f"=== 학생 제출물 원문 ===\n{제출물원문}"
            )
            print(f"[{학번} {성명}] 작성 중...")
            output = call_openai(client, system_prompt, user_msg)
            (out_dir / f"문안_{학번}_{성명}.md").write_text(output, encoding="utf-8")

            문구 = extract_문구(output, 학번)
            if 문구 is None:
                실패.append(f"{학번} {성명}")
                print("  ! 통합표에서 문구를 찾지 못함 — 문안 md에서 직접 복사해 J열에 붙여넣으세요.")
                문구 = ""
            else:
                문구 = re.sub(r"\s*\n\s*", " ", 문구)   # 셀 안 줄바꿈 방지
                print(f"  → 완료 (공백 제외 {len(문구.replace(' ', '')):,}자)")

        nrows.append([학년도, 학기, 학년, "", 과목, 과목코드, 반및번호, 성명, 학적, 문구, ""])

    반 = max(set(반들), key=반들.count) if 반들 else "0"
    out_path = BASE / f"{학년도}_{학기}학기_{학년}학년_{양식구분}_{과목}_과목세특_{반}.xlsx"
    나이스_저장(nrows, out_path)

    작성수 = sum(1 for r in nrows if r[9])
    print(f"\n완료: 명렬 {len(nrows)}명 / 문안 작성 {작성수}명" + (" [드라이런 — API 미호출]" if args.드라이런 else ""))
    if 건너뜀:
        print("세특 공란 처리:")
        for s in 건너뜀:
            print(f"  - {s}")
    if 실패:
        print("문구 추출 실패(문안 md에서 직접 복사 필요): " + ", ".join(실패))
    print(f"최종 파일: {out_path}")
    print("확인 사항: ①학생개인번호(D열)는 나이스 명렬에 맞게 채우세요 ②학적변동 학생(자퇴·전입)의 행 유지 여부를 확인하세요")
    print("           ③확정 전 문안/ 폴더의 근거 매핑표를 반드시 육안 검수하세요")


if __name__ == "__main__":
    main()
