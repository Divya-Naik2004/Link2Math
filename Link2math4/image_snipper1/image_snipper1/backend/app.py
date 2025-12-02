# backend/app.py
import os
import base64
import tempfile
import traceback
import re
from io import BytesIO
from datetime import datetime
from flask import Flask, request, jsonify, send_from_directory, send_file
from PIL import Image
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Optional imports
try:
    from pix2tex.cli import LatexOCR
except Exception:
    LatexOCR = None
try:
    from latex2mathml.converter import convert as latex_to_mathml
except Exception:
    latex_to_mathml = None
try:
    from lxml import etree
except Exception:
    etree = None

# --- CUSTOM MODEL SNIPPET START ---
# Optional: load a fine-tuned local OCR model exported by train.py (if present).
# This does not replace pix2tex; it is only tried first for speed/consistency.
custom_model_tuple = None
try:
    # train.py should expose load_custom_model and predict_with_custom_model
    from train import load_custom_model, predict_with_custom_model
    try:
        # attempt to load with defaults (train.py saved filenames)
        custom_model_tuple = load_custom_model()
        print("[INFO] Loaded fine_tuned_ocr.pth for local inference.")
    except Exception as _e:
        custom_model_tuple = None
        print("[INFO] No fine_tuned_ocr.pth found or failed to load:", _e)
except Exception:
    # train.py missing or failed to import — that's fine; we just won't use the custom model
    custom_model_tuple = None
# --- CUSTOM MODEL SNIPPET END ---

# Initialize model
latex_model = None
latex_import_error = None
if LatexOCR:
    try:
        latex_model = LatexOCR()
        print("[INFO] pix2tex LatexOCR loaded successfully.")
    except Exception as e:
        latex_import_error = f"LatexOCR init failed: {e}"
        traceback.print_exc()
else:
    latex_import_error = "pix2tex not installed."

app = Flask(__name__, static_folder="../frontend", static_url_path="/")
SAVE_DIR = os.path.join(os.path.dirname(__file__), "saved_crops")
os.makedirs(SAVE_DIR, exist_ok=True)


@app.route("/")
def index():
    return app.send_static_file("index.html")


@app.route("/health")
def health():
    status = {
        "pix2tex_available": latex_model is not None,
        "latex2mathml_available": latex_to_mathml is not None,
        "lxml_available": etree is not None,
        "custom_model_loaded": custom_model_tuple is not None,
    }
    if latex_import_error:
        status["import_error"] = latex_import_error
    return jsonify(status)


def clean_latex_for_word(latex_text: str) -> str:
    """
    Lightweight cleaning to make LaTeX friendlier for latex2mathml and Word.
    Also collapses repeated braces/brackets (common junk from bad models).
    """
    if not latex_text:
        return latex_text

    # remove invisible / control chars
    latex_text = re.sub(r"[\x00-\x1f\x7f-\x9f]", "", latex_text)

    # common replacement fixes
    replacements = {
        r'\\operatorname\*?\{lim\}': r'\\lim',
        r'\\operatorname\*?\{sin\}': r'\\sin',
        r'\\operatorname\*?\{cos\}': r'\\cos',
        r'\\operatorname\*?\{tan\}': r'\\tan',
        r'\\operatorname\*?\{log\}': r'\\log',
        r'\\operatorname\*?\{ln\}': r'\\ln',
        r'\\operatorname\*?\{exp\}': r'\\exp',
    }
    for pattern, repl in replacements.items():
        latex_text = re.sub(pattern, repl, latex_text)

    latex_text = re.sub(r'\\operatorname\*?\{([^}]*)\}', r'\1', latex_text)
    latex_text = latex_text.replace("\\thinsp", "").replace("\\,", " ")
    latex_text = latex_text.replace("\\implies", "=").replace("\\Rightarrow", "=")

    # Collapse excessive repeated same-brace sequences like "{{{{{{" -> "{"
    latex_text = re.sub(r"(\{){2,}", r"{", latex_text)
    latex_text = re.sub(r"(\}){2,}", r"}", latex_text)
    latex_text = re.sub(r"(\(){2,}", r"(", latex_text)
    latex_text = re.sub(r"(\)){2,}", r")", latex_text)

    # Replace long runs of any single punctuation-character with a single char
    latex_text = re.sub(r"([^\w\s])\1{3,}", r"\1", latex_text)

    # Normalize whitespace
    latex_text = re.sub(r"\s+", " ", latex_text).strip()

    return latex_text


def infer_latex_from_pil(img_pil):
    """
    Attempt inference using custom fine-tuned model first (if loaded), otherwise pix2tex.
    Returns (latex_string_or_None, debug_list)
    """
    debug = []

    # toggle to disable custom model by env var (no code edits needed)
    use_custom = os.environ.get("USE_CUSTOM_MODEL", "1") != "0"

    # 1) Try custom trained model (if loaded)
    if use_custom and custom_model_tuple is not None:
        try:
            debug.append("Trying custom local model...")
            # predict_with_custom_model returns a plain string
            pred = predict_with_custom_model(custom_model_tuple, img_pil)
            if pred and str(pred).strip():
                pred_s = str(pred).strip()
                debug.append(f"Custom model output length={len(pred_s)}")
                # detect obviously bad outputs: mostly braces or a single-character repeated
                chars = len(pred_s)
                if chars > 0:
                    brace_chars = sum(1 for c in pred_s if c in "{}[]()")
                    pct_brace = brace_chars / chars
                else:
                    pct_brace = 0.0
                # repeated single char detection
                most_common = max((pred_s.count(c) for c in set(pred_s)), default=0)
                # If many braces, extremely repetitive or absurdly long -> treat as junk
                if pct_brace > 0.55 or most_common > max(100, 0.5 * len(pred_s)) or len(pred_s) > 2000:
                    debug.append(f"Custom model output appears junk (pct_brace={pct_brace:.2f}, most_common={most_common}). Falling back to pix2tex.")
                else:
                    debug.append("Custom model produced plausible output. Returning it.")
                    return pred_s, debug
            else:
                debug.append("Custom model returned empty or whitespace output; falling back.")
        except Exception as e:
            debug.append(f"Custom model inference failed: {repr(e)}")
            debug.append(traceback.format_exc())
            # continue to pix2tex

    # 2) If pix2tex not available, return helpful debug
    if latex_model is None:
        debug.append("latex_model is None; pix2tex not available.")
        if latex_import_error:
            debug.append(f"import_error: {latex_import_error}")
        return None, debug

    # Method 1: direct call with PIL image to pix2tex
    try:
        debug.append("Method1: calling latex_model(img_pil)")
        res = latex_model(img_pil)
        debug.append(f"Method1 returned type {type(res)}")
        if isinstance(res, (list, tuple)):
            res = " ".join(res)
        res = (res or "").strip()
        debug.append(f"Method1 result length: {len(res)}")
        if res:
            return res, debug
    except Exception as e:
        debug.append(f"Method1 raised exception: {repr(e)}")
        debug.append(traceback.format_exc())

    # Method 2: save PIL to temp file and call model with file path
    try:
        fd, tmp_path = tempfile.mkstemp(suffix=".png")
        os.close(fd)
        img_pil.save(tmp_path)
        debug.append(f"Method2: saved temp file {tmp_path}")
        try:
            debug.append("Method2: calling latex_model(tmp_path)")
            res2 = latex_model(tmp_path)
            debug.append(f"Method2 returned type {type(res2)}")
            if isinstance(res2, (list, tuple)):
                res2 = " ".join(res2)
            res2 = (res2 or "").strip()
            debug.append(f"Method2 result length: {len(res2)}")
            try:
                os.remove(tmp_path)
            except Exception:
                pass
            if res2:
                return res2, debug
        except Exception as e:
            debug.append(f"Method2 inner call exception: {repr(e)}")
            debug.append(traceback.format_exc())
            try:
                os.remove(tmp_path)
            except Exception:
                pass
    except Exception as save_e:
        debug.append(f"Method2 saving temp file failed: {repr(save_e)}")
        debug.append(traceback.format_exc())

    debug.append("All inference methods exhausted; no LaTeX produced.")
    return None, debug


@app.route("/upload_cropped", methods=["POST"])
def upload_cropped():
    data = request.get_json(silent=True)
    if not data or "imageBase64" not in data:
        return jsonify({"ok": False, "error": "missing imageBase64"}), 400
    img_b64 = data["imageBase64"].split(",")[-1]
    try:
        img_bytes = base64.b64decode(img_b64)
        img = Image.open(BytesIO(img_bytes)).convert("RGB")
    except Exception as e:
        return jsonify({"ok": False, "error": f"invalid image: {e}"}), 400

    filename = f"crop_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.png"
    saved_path = os.path.join(SAVE_DIR, filename)
    try:
        img.save(saved_path)
    except Exception as e:
        return jsonify({"ok": False, "error": f"failed to save image: {e}", "debug": [traceback.format_exc()]}), 500

    latex_raw, dbg = infer_latex_from_pil(img)
    latex = clean_latex_for_word(latex_raw) if latex_raw else None
    resp = {"ok": True, "filename": filename, "path": f"/saved/{filename}", "latex_raw": latex_raw, "latex": latex, "debug": dbg}
    if latex_model is None and latex_import_error:
        resp["model_import_error"] = latex_import_error
    return jsonify(resp)


# Embedded compact XSLT: MathML -> OMML (handles common constructs)
EMBEDDED_XSLT = r'''<?xml version="1.0" encoding="UTF-8"?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
                xmlns:mathml="http://www.w3.org/1998/Math/MathML"
                xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
                exclude-result-prefixes="mathml"
                version="1.0">
  <xsl:output method="xml" indent="yes"/>
  <xsl:template match="mathml:math | /">
    <m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:oMath>
        <xsl:apply-templates select="mathml:math/*|mathml:math|*"/>
      </m:oMath>
    </m:oMathPara>
  </xsl:template>
  <xsl:template match="mathml:mrow|mathml:math">
    <xsl:apply-templates select="*|text()"/>
  </xsl:template>
  <xsl:template match="mathml:mi | mathml:mn | mathml:mo">
    <m:r><m:t><xsl:value-of select="normalize-space(.)"/></m:t></m:r>
  </xsl:template>
  <xsl:template match="mathml:mfrac">
    <m:f>
      <m:num><xsl:apply-templates select="*"/></m:num>
      <m:den><xsl:apply-templates select="*"/></m:den>
    </m:f>
  </xsl:template>
  <xsl:template match="mathml:msqrt">
    <m:rad><m:radPr><m:degHide/></m:radPr><m:radContents><xsl:apply-templates select="*|text()"/></m:radContents></m:rad>
  </xsl:template>
  <xsl:template match="mathml:msup">
    <m:sSup><m:e><xsl:apply-templates select="mathml:*[1]"/></m:e><m:sup><xsl:apply-templates select="mathml:*[2]"/></m:sup></m:sSup>
  </xsl:template>
  <xsl:template match="mathml:msub">
    <m:sSub><m:e><xsl:apply-templates select="mathml:*[1]"/></m:e><m:sub><xsl:apply-templates select="mathml:*[2]"/></m:sub></m:sSub>
  </xsl:template>
  <xsl:template match="mathml:msubsup">
    <m:sSubSup><m:e><xsl:apply-templates select="mathml:*[1]"/></m:e><m:sub><xsl:apply-templates select="mathml:*[2]"/></m:sub><m:sup><xsl:apply-templates select="mathml:*[3]"/></m:sup></m:sSubSup>
  </xsl:template>
  <xsl:template match="text()">
    <xsl:if test="normalize-space(.)"><m:r><m:t><xsl:value-of select="normalize-space(.)"/></m:t></m:r></xsl:if>
  </xsl:template>
  <xsl:template match="*"><xsl:apply-templates select="*|text()"/></xsl:template>
</xsl:stylesheet>
'''


@app.route("/download_docx", methods=["POST"])
def download_docx():
    """
    Converts LaTeX -> MathML -> OMML using embedded XSLT (with display-style + centering).
    Falls back to readable LaTeX + image if needed so docx is never blank.
    """
    data = request.get_json(silent=True)
    if not data or "latex" not in data:
        return jsonify({"ok": False, "error": "missing 'latex' in request"}), 400

    latex_text = (data.get("latex") or "").strip()
    image_base64 = data.get("imageBase64")
    filename = data.get("filename", "equation.docx")
    if not filename.lower().endswith(".docx"):
        filename += ".docx"

    if not latex_text:
        return jsonify({"ok": False, "error": "empty latex"}), 400

    # required libs
    if latex_to_mathml is None:
        return jsonify({"ok": False, "error": "latex2mathml not installed"}), 500
    if etree is None:
        return jsonify({"ok": False, "error": "lxml not installed"}), 500

    doc = Document()
    doc.add_heading("Extracted Equation", level=2)
    debug = []

    # LaTeX -> MathML
    try:
        mathml = latex_to_mathml(latex_text)
        debug.append("LaTeX -> MathML conversion succeeded.")
    except Exception as e:
        debug.append("LaTeX -> MathML conversion failed: " + repr(e))
        doc.add_paragraph("Conversion failed. Showing LaTeX instead:")
        doc.add_paragraph(latex_text)
        bio = BytesIO()
        doc.save(bio)
        bio.seek(0)
        return send_file(bio, as_attachment=True, download_name=filename,
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    # Try embedded XSLT transform
    omml_bytes = None
    try:
        xslt_doc = etree.fromstring(EMBEDDED_XSLT.encode("utf-8"))
        transform = etree.XSLT(xslt_doc)
        try:
            mathml_tree = etree.fromstring(mathml.encode("utf-8"))
        except Exception:
            mathml_tree = etree.fromstring(f"<math xmlns='http://www.w3.org/1998/Math/MathML'>{mathml}</math>".encode("utf-8"))
        mathml_doc = etree.ElementTree(mathml_tree)
        omml_tree = transform(mathml_doc)
        omml_bytes = etree.tostring(omml_tree, encoding="utf-8")
        debug.append("Embedded XSLT transform applied successfully.")
    except Exception as e:
        debug.append("Embedded XSLT transform failed: " + repr(e))
        debug.append(traceback.format_exc())
        omml_bytes = None

    # Fallback: simple wrapper if XSLT failed
    if omml_bytes is None:
        debug.append("Falling back to simple OMML wrapper.")
        omml_xml = f'''<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <m:oMath>
    {mathml}
  </m:oMath>
</m:oMathPara>'''
        omml_bytes = omml_xml.encode("utf-8")

    # Insert mathPr (display-style) and request Cambria Math
    try:
        # parse OMML bytes to string for insertion
        s = omml_bytes.decode("utf-8")
        mathpr = ('<m:mathPr>'
                  '<m:mathFont m:val="Cambria Math"/>'
                  '<m:brkBin m:val="before"/>'
                  '<m:dispDef/>'   # display style hint
                  '</m:mathPr>')
        if "<m:oMath" in s:
            # insert mathPr right after the opening <m:oMath> tag
            open_tag = "<m:oMath"
            idx = s.find(open_tag)
            if idx != -1:
                # find the closing '>' for the opening tag
                gt = s.find(">", idx)
                if gt != -1:
                    s = s[:gt+1] + mathpr + s[gt+1:]
        omml_bytes = s.encode("utf-8")
        debug.append("Inserted m:mathPr to OMML (display-style + Cambria Math).")
    except Exception as e:
        debug.append("Failed to insert mathPr: " + repr(e))
        debug.append(traceback.format_exc())

    # Inject OMML into docx and center paragraph
    injected = False
    try:
        from docx.oxml import parse_xml
        if omml_bytes.startswith(b"<?xml"):
            omml_bytes = omml_bytes.split(b"?>", 1)[1]
        math_elm = parse_xml(omml_bytes)
        p = doc.add_paragraph()
        p._p.append(math_elm)
        # center the paragraph so equation shows as display-style centered
        try:
            p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        except Exception:
            # ignore if alignment fails for any reason
            pass
        injected = True
        debug.append("OMML injected and paragraph centered successfully.")
    except Exception as e:
        debug.append("OMML injection failed: " + repr(e))
        debug.append(traceback.format_exc())
        injected = False

    # Fallback: include readable LaTeX text + optional image
    if not injected:
        doc.add_paragraph("Could not embed editable equation. Showing LaTeX instead:")
        doc.add_paragraph(latex_text)
        if image_base64:
            try:
                img_b64 = image_base64.split(",", 1)[-1]
                img_bytes = base64.b64decode(img_b64)
                doc.add_paragraph("")
                doc.add_paragraph("Crop image (fallback):")
                doc.add_picture(BytesIO(img_bytes))
                debug.append("Embedded fallback crop image.")
            except Exception as ie:
                debug.append("Failed to embed fallback image: " + repr(ie))

    # Append debug info (visible at document end)
    doc.add_paragraph("")
    doc.add_paragraph("---- debug (server) ----")
    for line in debug:
        doc.add_paragraph(line)

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return send_file(
        bio,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/saved/<filename>")
def get_saved(filename):
    return send_from_directory(SAVE_DIR, filename)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True, threaded=True)
