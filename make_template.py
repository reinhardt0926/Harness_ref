#!/usr/bin/env python3
"""참조 PPT에서 슬라이드 마스터+레이아웃만 보존한 빈 템플릿 추출"""
import sys
from pathlib import Path
from lxml import etree
from pptx import Presentation

NS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def extract_template(src_path: str, out_path: str = "template.pptx"):
    prs = Presentation(src_path)
    sld_list = prs.slides._sldIdLst
    for sldId in list(sld_list):
        rId = sldId.get(NS + 'id')
        prs.part.drop_rel(rId)
        sld_list.remove(sldId)
    prs.save(out_path)

    # 검증
    check = Presentation(out_path)
    total_layouts = 0
    for mi, master in enumerate(check.slide_masters):
        n = len(master.slide_layouts)
        total_layouts += n
        print(f"  Master {mi}: {n}개 레이아웃")
        for li, lay in enumerate(master.slide_layouts):
            phs = [f"idx={p.placeholder_format.idx}" for p in lay.placeholders]
            print(f"    [{li}] \"{lay.name}\" placeholders: {phs}")
    print(f"\n[OK] 템플릿 저장: {out_path}")
    print(f"     슬라이드 0장 / 마스터 {len(check.slide_masters)}개 / 레이아웃 {total_layouts}개")

if __name__ == "__main__":
    src = sys.argv[1] if len(sys.argv) > 1 else "ref/[2025 하계 세미나] 세미나 발표자료_최재민.pptx"
    extract_template(src)
