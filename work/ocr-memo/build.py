"""사진 글자 추출 페이지를 만든다: template.html 에 OCR·PDF 엔진과 언어 데이터를 넣어 한 파일로 묶는다."""
import base64, sys, pathlib
here = pathlib.Path(__file__).parent
src = (here.parent / '인포그래픽편집기_17.html').read_text(encoding='utf-8')
eng = pathlib.Path(sys.argv[1]).read_bytes()
# 빠른 SIMD 엔진(tesseract.js-core 5.1.1 tesseract-core-simd-lstm.wasm.js)
core = pathlib.Path(sys.argv[2]).read_bytes()
# 기본 엔진(아이폰·옛 브라우저용): 편집기에 들어 있는 tesseract-core-lstm.wasm.js 5.1.1

def block(start):
    i = src.index(start); j = src.index('</script>', i) + len('</script>'); return src[i:j]
def b64(id_):
    i = src.index(f'id="{id_}">') + len(f'id="{id_}">'); return src[i:src.index('</script>', i)].strip()

t = (here / 'template.html').read_text(encoding='utf-8')
t = t.replace('JPG · PNG · WEBP · BMP · GIF · TIFF 제외 · PDF', 'JPG · PNG · WEBP · BMP · GIF · PDF')
for k, v in {
    '{{TESS}}': block('<script>/*! For license information please see tesseract.min.js.LICENSE.txt */'),
    '{{PDFJS}}': block('<script>/**\n * @licstart'),
    '{{B_PDFWORKER}}': b64('b_pdfworker'), '{{B_WORKER}}': b64('b_worker'),
    '{{B_CORE}}': base64.b64encode(core).decode(), '{{B_CORE_PLAIN}}': b64('b_core'), '{{B_KOR}}': b64('b_lang'),
    '{{B_ENG}}': base64.b64encode(eng).decode(),
}.items():
    assert t.count(k) == 1, k
    t = t.replace(k, v)
out = here.parent / '사진글자추출.html'
out.write_text(t, encoding='utf-8'); print(out, len(t.encode()) // 1024, 'KB')
