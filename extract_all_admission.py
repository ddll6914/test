#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2,3년제 대학 모집요강 전체 텍스트 추출 - 모든 대학
"""

import pdfplumber
import json
import os
import sys

PDF_DIR = r"C:\Users\admin\Desktop\입시파일 정리\입학전형 파일 정리\2,3년제 모집요강"
OUTPUT_DIR = r"C:\Users\admin\Desktop\siyeon"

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

def get_max_pages(file_size_mb):
    if file_size_mb > 100:
        return 40
    elif file_size_mb > 20:
        return 60
    elif file_size_mb > 10:
        return 80
    else:
        return None  # 전체

def extract_pdf(univ_name, start_page=1, end_page=None):
    pdf_path = os.path.join(PDF_DIR, f"{univ_name} 2026년도 모집요강.pdf")
    if not os.path.exists(pdf_path):
        return None, 0, 0

    file_size = os.path.getsize(pdf_path) / 1024 / 1024
    max_pages = get_max_pages(file_size)

    all_text = []
    try:
        with pdfplumber.open(pdf_path) as pdf:
            total = len(pdf.pages)
            ep = end_page or (max_pages or total)
            ep = min(ep, total)
            sp = start_page - 1

            for i in range(sp, ep):
                page = pdf.pages[i]
                t = page.extract_text()
                if t:
                    all_text.append(f"=== 페이지 {i+1} ===\n{t}")

            return "\n".join(all_text), total, ep - sp
    except Exception as e:
        return f"오류: {e}", 0, 0

if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else None
    start_page = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    end_page = int(sys.argv[3]) if len(sys.argv) > 3 else None

    univs = [target] if target else UNIVERSITIES

    for univ in univs:
        print(f"\n{'='*60}", flush=True)
        print(f"[{univ}]", flush=True)
        text, total_pages, read_pages = extract_pdf(univ, start_page, end_page)
        if text is None:
            print("파일 없음", flush=True)
            continue

        pdf_path = os.path.join(PDF_DIR, f"{univ} 2026년도 모집요강.pdf")
        file_size = os.path.getsize(pdf_path) / 1024 / 1024 if os.path.exists(pdf_path) else 0
        print(f"파일크기: {file_size:.1f}MB, 총페이지: {total_pages}, 읽은페이지: {read_pages}", flush=True)
        print(f"텍스트길이: {len(text)}자", flush=True)
        print(text, flush=True)
