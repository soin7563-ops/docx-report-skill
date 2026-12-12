#!/usr/bin/env python3
"""Word로 DOCX를 열어 목차·쪽 번호·표/그림 번호를 갱신하고 저장한다. PDF도 만들 수 있다.

사용법 (Windows, Microsoft Word 필요):
    python scripts/finalize.py 보고서.docx [--pdf 보고서.pdf]

build_report.py가 만든 문서는 목차가 '필드' 상태라, Word가 한 번 갱신해야 목차와 쪽 번호가 채워진다.
갱신을 마치면 '열 때 필드 갱신' 표시를 지워, 받는 사람이 문서를 열 때 확인 창이 뜨지 않게 한다.
"""
import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile

WD_EXPORT_PDF = 17


def update_with_word(docx_path, pdf_path=None):
    try:
        import win32com.client as win32
    except ImportError:
        raise SystemExit('pywin32가 필요해요: pip install pywin32 (Windows + Microsoft Word 전용)')
    word = win32.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(os.path.abspath(docx_path), False, False, False)
        # 본문 필드(캡션 번호 등) → 머리글/바닥글 필드(쪽 번호) → 목차 (목차는 쪽이 정해진 뒤 한 번 더)
        doc.Fields.Update()
        for i in range(1, doc.Sections.Count + 1):
            sec = doc.Sections(i)
            for k in (1, 2, 3):
                sec.Headers(k).Range.Fields.Update()
                sec.Footers(k).Range.Fields.Update()
        for _ in range(2):
            for j in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(j).Update()
        doc.Save()
        if pdf_path:
            doc.ExportAsFixedFormat(os.path.abspath(pdf_path), WD_EXPORT_PDF)
        doc.Close(False)
    finally:
        word.Quit(0)  # 0 = 저장하지 않음. 중간에 오류가 나도 보이지 않는 Word가 남지 않게 한다.


def clean_after_word(docx_path):
    """Word 저장 뒤 정리: '열 때 필드 갱신' 표시를 지우고, Word가 넣은 '마지막으로 수정한 사람'
    (Office 계정 이름)을 표지의 작성자와 같게 맞춘다. 문서를 공유할 때 의도하지 않은 이름이 남지 않게 한다."""
    tmp_fd, tmp = tempfile.mkstemp(suffix='.docx')
    os.close(tmp_fd)
    try:
        with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/settings.xml':
                    data = re.sub(rb'<w:updateFields\b[^>]*/>', b'', data)
                elif item.filename == 'docProps/core.xml':
                    m = re.search(rb'<dc:creator>([^<]*)</dc:creator>', data)
                    tag = b'<cp:lastModifiedBy>' + (m.group(1) if m else b'') + b'</cp:lastModifiedBy>'
                    # 함수로 바꿔 넣어야 작성자 이름의 \ 같은 글자가 정규식 기호로 해석되지 않는다
                    data = re.sub(rb'<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', lambda _: tag, data)
                zout.writestr(item, data)
        shutil.move(tmp, docx_path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def main():
    ap = argparse.ArgumentParser(description='Word로 목차·쪽 번호를 갱신한다.')
    ap.add_argument('docx')
    ap.add_argument('--pdf', help='함께 만들 PDF 경로')
    a = ap.parse_args()
    update_with_word(a.docx, a.pdf)
    clean_after_word(a.docx)
    print(f'갱신했어요: {a.docx}' + (f'  (PDF: {a.pdf})' if a.pdf else ''))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main()
