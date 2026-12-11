#!/usr/bin/env python3
"""src/editor.html + OCR 라이브러리를 한 파일(오프라인용)로 합친다.
사전 준비: npm i tesseract.js@5 tesseract.js-core@5 @tesseract.js-data/kor  (NM 환경변수에 node_modules 경로)"""
import base64, os, sys
nm = os.environ.get('NM') or sys.argv[1]
rd = lambda p: open(os.path.join(nm, p), 'rb').read()
b = lambda d: base64.b64encode(d).decode()
html = open(os.path.join(os.path.dirname(__file__), 'src/editor.html'), encoding='utf-8').read()
html = html.replace('@@LIBTEXT@@', rd('tesseract.js/dist/tesseract.min.js').decode('utf-8'))
html = html.replace('/*@@DOCIMPORT@@*/', open(os.path.join(os.path.dirname(__file__), 'src/doc_import.js'), encoding='utf-8').read())
html = html.replace('@@PDFJS@@', rd('pdfjs-dist/build/pdf.min.js').decode('utf-8')).replace('@@FFLATE@@', rd('fflate/umd/index.js').decode('utf-8'))
for k, v in {
  '@@WORKER@@': rd('tesseract.js/dist/worker.min.js'),
  '@@CORE@@': rd('tesseract.js-core/tesseract-core-lstm.wasm.js'),
  '@@PDFWORKER@@': rd('pdfjs-dist/build/pdf.worker.min.js'),
  '@@LANG@@': rd('@tesseract.js-data/kor/4.0.0_best_int/kor.traineddata.gz'),
}.items():
    html = html.replace(k, b(v))
out = os.path.join(os.path.dirname(__file__), '..', '인포그래픽편집기.html')
open(out, 'w', encoding='utf-8').write(html)
print(out, len(html) // 1024, 'KB')
