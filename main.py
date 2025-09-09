# main.py
import argparse, os, shutil, subprocess, tempfile, json, sys
from pathlib import Path

try:
    import magic  # python-magic / python-magic-bin
except Exception:
    magic = None

import pytesseract
from pdf2image import convert_from_path

def run_cli(*args, timeout=300):
    proc = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
    out = proc.stdout.decode("utf-8", errors="ignore")
    err = proc.stderr.decode("utf-8", errors="ignore")
    return proc.returncode, out, err

def has(cmd): return shutil.which(cmd) is not None

# Windows에서 poppler 경로가 필요할 수 있어요.
POPPLER_PATH = r"C:\Users\Owner\scoop\apps\poppler\current\bin" if os.name == "nt" else None

def pdf_to_text(path, ocr_langs="kor+eng"):
    # 1) 텍스트 PDF 시도 (pdftotext 절대경로 우선)
    pdftotext_cmd = "pdftotext"
    if POPPLER_PATH and os.path.isdir(POPPLER_PATH):
        exe = "pdftotext.exe" if os.name == "nt" else "pdftotext"
        candidate = str(Path(POPPLER_PATH) / exe)
        if os.path.isfile(candidate):
            pdftotext_cmd = candidate

    code, out, err = run_cli(pdftotext_cmd, "-layout", "-q", str(path), "-")
    if out.strip():
        return out

    # 2) OCR 폴백 (pdf2image에 poppler 경로 전달)
    kw = {}
    if POPPLER_PATH and os.path.isdir(POPPLER_PATH):
        kw["poppler_path"] = POPPLER_PATH
    images = convert_from_path(str(path), **kw)

    texts = []
    for i, img in enumerate(images, 1):
        txt = pytesseract.image_to_string(img, lang=ocr_langs)
        texts.append(f"\n\n=== [PAGE {i}] ===\n{txt}")
    return "".join(texts)


def docx_to_text(path):
    try:
        import pypandoc
        return pypandoc.convert_file(str(path), "plain")
    except Exception:
        pass
    from docx import Document
    doc = Document(str(path))
    return "\n".join(p.text for p in doc.paragraphs)

def doc_to_text(path):
    if not has("soffice"):
        raise RuntimeError("LibreOffice(soffice)가 필요합니다.")
    with tempfile.TemporaryDirectory() as td:
        code, out, err = run_cli("soffice", "--headless", "--convert-to", "docx", "--outdir", td, str(path))
        out_docx = next((Path(td)/f for f in os.listdir(td) if f.lower().endswith(".docx")), None)
        if not out_docx or not out_docx.exists():
            raise RuntimeError("DOC → DOCX 변환 실패: " + err)
        return docx_to_text(out_docx)

def hwp_to_text(path):
    # Windows에선 hwp5txt 설치가 까다로우니 일단 안내 메시지
    if has("hwp5txt"):
        code, out, err = run_cli("hwp5txt", str(path))
        if code == 0 and out.strip():
            return out
        raise RuntimeError("hwp5txt 실패: " + err)
    raise RuntimeError("HWP는 우선 HWPX/Docx로 저장 후 업로드(또는 WSL+ hwp5txt 사용)")

def detect_ext(path):
    p = Path(path)
    ext = p.suffix.lower()
    if ext: return ext
    if magic:
        try:
            m = magic.Magic(mime=True)
            mime = m.from_file(str(path)) or ""
            if "pdf" in mime: return ".pdf"
            if "msword" in mime: return ".doc"
            if "officedocument.wordprocessingml" in mime: return ".docx"
        except Exception:
            pass
    return ext or ""

def convert_file(path, ocr_langs="kor+eng"):
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(path)
    ext = detect_ext(path)
    if ext == ".pdf":
        text = pdf_to_text(path, ocr_langs=ocr_langs)
    elif ext == ".docx":
        text = docx_to_text(path)
    elif ext == ".doc":
        text = doc_to_text(path)
    elif ext == ".hwp":
        text = hwp_to_text(path)
    else:
        if not has("pandoc"):
            raise RuntimeError(f"지원하지 않는 확장자 {ext} & pandoc 미설치")
        code, out, err = run_cli("pandoc", "-t", "plain", str(path))
        if code != 0:
            raise RuntimeError("pandoc 변환 실패: " + err)
        text = out
    meta = {"file": str(path.name), "ext": ext, "length": len(text)}
    return text, meta

def main():
    ap = argparse.ArgumentParser(description="doc→text 변환기 (PDF/DOC/DOCX/HWP)")
    ap.add_argument("input", help="입력 파일 경로")
    ap.add_argument("-o", "--output", help="출력 텍스트 파일 경로(.txt)", default=None)
    ap.add_argument("--json", help="메타정보 JSON 출력 경로", default=None)
    ap.add_argument("--ocr-langs", default="kor+eng", help="Tesseract 언어(기본: kor+eng)")
    args = ap.parse_args()
    try:
        text, meta = convert_file(args.input, ocr_langs=args.ocr_langs)
        if args.output:
            Path(args.output).write_text(text, encoding="utf-8", errors="ignore")
            print(f"[OK] text saved → {args.output}")
        else:
            sys.stdout.write(text)
        if args.json:
            Path(args.json).write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
            print(f"[OK] meta saved → {args.json}")
    except Exception as e:
        print("[ERROR]", e, file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
