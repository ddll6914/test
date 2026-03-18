#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
2,3년제 대학 모집요강 PDF 전체 텍스트 출력 - 특정 대학
"""

import pdfplumber
import sys
import os

PDF_DIR = r"C:\Users\admin\Desktop\입시파일 정리\입학전형 파일 정리\2,3년제 모집요강"

def read_all_text(univ_name, start_page=1, end_page=None):
    pdf_path = os.path.join(PDF_DIR, f"{univ_name} 2026년도 모집요강.pdf")
    if not os.path.exists(pdf_path):
        print(f"파일 없음: {pdf_path}")
        return

    with pdfplumber.open(pdf_path) as pdf:
        total = len(pdf.pages)
        print(f"총 {total}페이지")
        ep = end_page or total
        for i in range(start_page-1, min(ep, total)):
            page = pdf.pages[i]
            text = page.extract_text()
            print(f"\n--- 페이지 {i+1} ---")
            if text:
                print(text)
            else:
                print("(텍스트 없음 - 이미지 기반 페이지)")

            # 테이블도 출력
            tables = page.extract_tables()
            if tables:
                print(f"\n[테이블 {len(tables)}개]")
                for ti, tbl in enumerate(tables):
                    print(f"  테이블 {ti+1}:")
                    for row in tbl:
                        if row:
                            cells = [str(c).strip() if c else "" for c in row]
                            if any(c for c in cells):
                                print("  |", " | ".join(cells), "|")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("사용법: python extract_admission_full.py <대학명> [시작페이지] [끝페이지]")
        sys.exit(1)

    univ = sys.argv[1]
    start = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    end = int(sys.argv[3]) if len(sys.argv) > 3 else None
    read_all_text(univ, start, end)
