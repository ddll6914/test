#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2,3년제 대학 모집요강 PDF 읽기 - 디자인 학과 추출
"""

import pdfplumber
import json
import os
import re
import sys

PDF_DIR = r"C:\Users\admin\Desktop\입시파일 정리\입학전형 파일 정리\2,3년제 모집요강"

UNIVERSITIES = [
    "계명문화대",
    "계원예대",
    "동서울대",
    "동아방송대",
    "명지전문대",
    "배화여대",
    "백석예대",
    "부산과기대",
    "서울예대",
    "예원예대",
    "인하공전",
    "청강문화대",
    "한국영상대",
    "한예종",
]

# 디자인 관련 키워드
DESIGN_KEYWORDS = [
    "디자인", "Design", "시각", "영상디자인", "산업디자인", "패션디자인",
    "인테리어", "공간디자인", "UI/UX", "웹디자인", "그래픽", "미디어디자인",
    "광고디자인", "브랜드디자인", "실내건축디자인", "건축디자인",
    "공간연출", "리빙가구", "프로덕트디자인", "전시콘텐츠",
    "미래디자인", "패션", "섬유", "도예", "공예", "미디어",
    "영상", "미술", "조형", "디지털아트", "일러스트"
]

def is_design_related(text):
    """텍스트가 디자인 관련인지 확인"""
    for kw in DESIGN_KEYWORDS:
        if kw in text:
            return True
    return False

def extract_text_from_pdf(pdf_path, max_pages=None):
    """PDF에서 텍스트 추출"""
    texts = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            total = len(pdf.pages)
            pages_to_read = min(max_pages, total) if max_pages else total
            print(f"  총 {total}페이지, {pages_to_read}페이지 읽기", flush=True)
            for i, page in enumerate(pdf.pages[:pages_to_read]):
                t = page.extract_text()
                if t:
                    texts.append(t)
    except Exception as e:
        print(f"  오류: {e}", flush=True)
    return "\n".join(texts)

def extract_tables_from_pdf(pdf_path, max_pages=None):
    """PDF에서 테이블 추출"""
    tables = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            total = len(pdf.pages)
            pages_to_read = min(max_pages, total) if max_pages else total
            for i, page in enumerate(pdf.pages[:pages_to_read]):
                page_tables = page.extract_tables()
                if page_tables:
                    for tbl in page_tables:
                        tables.append((i+1, tbl))
    except Exception as e:
        print(f"  테이블 추출 오류: {e}", flush=True)
    return tables

def get_pdf_page_count(pdf_path):
    """PDF 페이지 수 반환"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            return len(pdf.pages)
    except:
        return 0

def read_university(univ_name):
    """대학 PDF 읽기"""
    pdf_path = os.path.join(PDF_DIR, f"{univ_name} 2026년도 모집요강.pdf")
    if not os.path.exists(pdf_path):
        print(f"[{univ_name}] 파일 없음")
        return None

    file_size = os.path.getsize(pdf_path) / 1024 / 1024  # MB
    print(f"\n[{univ_name}] 파일 크기: {file_size:.1f} MB", flush=True)

    # 페이지 수 확인
    page_count = get_pdf_page_count(pdf_path)
    print(f"  페이지: {page_count}", flush=True)

    if file_size > 50:
        # 매우 큰 파일 - 첫 30페이지만
        max_pages = 30
    elif file_size > 10:
        # 큰 파일 - 첫 50페이지만
        max_pages = 50
    else:
        max_pages = None  # 전체

    text = extract_text_from_pdf(pdf_path, max_pages=max_pages)
    tables = extract_tables_from_pdf(pdf_path, max_pages=max_pages)

    return {
        "name": univ_name,
        "file_size_mb": round(file_size, 1),
        "page_count": page_count,
        "text": text,
        "tables": tables,
        "max_pages_read": max_pages or page_count
    }

if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else None

    results = {}
    univs_to_process = [target] if target else UNIVERSITIES

    for univ in univs_to_process:
        result = read_university(univ)
        if result:
            results[univ] = result
            # 텍스트는 너무 길어서 저장하지 않고, 디자인 관련 내용만 출력
            text = result["text"]
            print(f"  텍스트 길이: {len(text)}자", flush=True)

            # 디자인 관련 줄 출력
            design_lines = []
            for line in text.split("\n"):
                if is_design_related(line) and len(line.strip()) > 3:
                    design_lines.append(line.strip())

            print(f"  디자인 관련 줄: {len(design_lines)}개", flush=True)
            for l in design_lines[:30]:  # 최대 30줄
                print(f"    > {l}", flush=True)

    print("\n완료!", flush=True)
