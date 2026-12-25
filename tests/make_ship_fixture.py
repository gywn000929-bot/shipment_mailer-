# -*- coding: utf-8 -*-
"""선적 가능일 회신(ship_reply_e2e.js) 시험 엑셀 두 개를 만든다. 품목·수량은 모두 지어낸 값.
사용: python tests/make_ship_fixture.py 출력폴더"""
import os, sys
import openpyxl


def save(path, sheet, rows):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = sheet
    for r in rows:
        ws.append(r)
    wb.save(path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "."
    os.makedirs(out, exist_ok=True)
    save(os.path.join(out, "주간리스트.xlsx"), "F1", [
        ["FAC", "Item cd", "Item nm", "MAKER", "STOCK", "BALANCE 1", "ETD 19-Dec", "ETD 26-Dec", "ETD 2-Jan"],
        ["F1", "M010-000101", "PHR-8", "JST", 3000, 3000, None, None, None],
        ["F1", "M020-000202", "MG610455T", "KET", 1000, 9000, None, None, None],
        ["F1", "M030-000303", "7116-4101", "YAZAKI", 0, 200, None, None, None],
    ])
    save(os.path.join(out, "REQUEST AIR ETD 18-DEC-26.xlsx"), "AIR", [
        ["Item cd", "Part Name", "Maker", "Qty", "NEED ETD"],
        ["M010-000101", "PHR-8", "JST", 500, "18-Dec-26"],
        ["M030-000303", "7116-4101", "YAZAKI", "600>>1,200", "URGENT"],
        ["M040-000404", "ZERO", "JST", "500>>0", "18-Dec-26"],
    ])
