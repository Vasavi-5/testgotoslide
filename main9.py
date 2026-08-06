import os
import uuid
import tempfile
import subprocess
import shutil
import fitz  # PyMuPDF
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from pptx.util import Pt

app = FastAPI(title="GoToSlide - Synchronized Editor")

SESSION_CACHE = {}

# -------------------------------------------------------------------
# HELPER: LOCATE LIBREOFFICE
# -------------------------------------------------------------------
def find_soffice_binary():
    for name in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(name)
        if found:
            return found

    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    return None

# -------------------------------------------------------------------
# THEME PALETTE RESOLVER
# -------------------------------------------------------------------
def extract_theme_palette(pptx_path: str) -> dict:
    palette = {
        'dark1': '#000000',
        'light1': '#ffffff',
        'dark2': '#595959',
        'light2': '#f8fafc',
        'accent1': '#00a8e8',
        'accent2': '#0077b6',
        'accent3': '#9b5de5',
        'accent4': '#f15bb5',
        'accent5': '#fee440',
        'accent6': '#f16917',
    }
    try:
        with zipfile.ZipFile(pptx_path, 'r') as z:
            theme_files = [f for f in z.namelist() if f.startswith('ppt/theme/theme')]
            if theme_files:
                theme_xml = z.read(theme_files[0])
                root = ET.fromstring(theme_xml)
                ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
                clrScheme = root.find('.//a:clrScheme', ns)
                if clrScheme is not None:
                    for child in clrScheme:
                        tag_name = child.tag.split('}')[-1]
                        srgbClr = child.find('a:srgbClr', ns)
                        sysClr = child.find('a:sysClr', ns)
                        if srgbClr is not None and 'val' in srgbClr.attrib:
                            palette[tag_name] = f"#{srgbClr.attrib['val']}"
                        elif sysClr is not None and 'lastClr' in sysClr.attrib:
                            palette[tag_name] = f"#{sysClr.attrib['lastClr']}"
    except Exception as e:
        print(f"[Theme Engine Warning] Could not parse theme1.xml: {e}")
    return palette

def get_exact_run_color(run, palette: dict, default_color="#595959") -> str:
    if not run or not hasattr(run, "font") or not run.font.color:
        return default_color
    
    color_obj = run.font.color
    try:
        if color_obj.rgb:
            return f"#{color_obj.rgb}"
    except Exception:
        pass

    try:
        rPr = run._r.get_or_add_rPr()
        for child in rPr:
            if child.tag.endswith('solidFill'):
                for fill_child in child:
                    if fill_child.tag.endswith('srgbClr'):
                        val = fill_child.get('val')
                        if val:
                            return f"#{val}"
                    elif fill_child.tag.endswith('schemeClr'):
                        scheme_val = fill_child.get('val')
                        if scheme_val in palette:
                            return palette[scheme_val]
    except Exception:
        pass

    return default_color

def resolve_paragraph_alignment(paragraph, shape):
    if paragraph.alignment == PP_ALIGN.CENTER:
        return "center"
    elif paragraph.alignment == PP_ALIGN.RIGHT:
        return "right"
    elif paragraph.alignment == PP_ALIGN.LEFT:
        return "left"

    try:
        pPr = paragraph._p.find('{http://schemas.openxmlformats.org/drawingml/2006/main}pPr')
        if pPr is not None:
            algn = pPr.get('algn')
            if algn == 'ctr':
                return "center"
            elif algn == 'r':
                return "right"
            elif algn == 'l':
                return "left"
    except Exception:
        pass

    if shape.is_placeholder:
        ph_type = shape.placeholder_format.type
        if ph_type in (1, 3, 4):
            return "center"

    return "left"

# -------------------------------------------------------------------
# LAYER 1: CLEAN BLANK BASE BACKGROUND GENERATOR
# -------------------------------------------------------------------
def render_blank_slide_background(pptx_path: str, slide_index: int, output_dir: str) -> str:
    soffice_path = find_soffice_binary()
    if not soffice_path:
        return ""

    try:
        blank_prs = Presentation(pptx_path)
        for slide in blank_prs.slides:
            def clear_text_recursive(shapes):
                for shape in shapes:
                    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                        clear_text_recursive(shape.shapes)
                    elif shape.has_text_frame:
                        shape.text_frame.text = ""

            clear_text_recursive(slide.shapes)

        blank_pptx_path = os.path.join(output_dir, f"blank_{uuid.uuid4().hex}.pptx")
        blank_prs.save(blank_pptx_path)

        subprocess.run(
            [soffice_path, "--headless", "--convert-to", "pdf", "--outdir", output_dir, blank_pptx_path],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=30
        )
        
        pdf_name = os.path.splitext(os.path.basename(blank_pptx_path))[0] + ".pdf"
        pdf_path = os.path.join(output_dir, pdf_name)

        if os.path.exists(pdf_path):
            doc = fitz.open(pdf_path)
            if slide_index < len(doc):
                page = doc.load_page(slide_index)
                pix = page.get_pixmap(dpi=150)
                img_path = os.path.join(output_dir, f"bg_slide_{slide_index}_{uuid.uuid4().hex[:6]}.jpg")
                pix.save(img_path)
                doc.close()
                
                try:
                    os.remove(blank_pptx_path)
                    os.remove(pdf_path)
                except Exception:
                    pass

                return img_path
            doc.close()
    except Exception as e:
        print(f"[Layer 1 Error] Exception during rendering: {e}")
    
    return ""

# -------------------------------------------------------------------
# LAYER 2: RECURSIVE TEXT & STYLE EXTRACTION (MATCHED SHAPE INDEXING)
# -------------------------------------------------------------------
def extract_text_properties(prs: Presentation, pptx_path: str):
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    slides_data = []

    palette = extract_theme_palette(pptx_path)

    def process_shape_tree(shape, slide_elements, shape_id_counter):
        # Recurse into Group Shapes
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for child in shape.shapes:
                shape_id_counter = process_shape_tree(child, slide_elements, shape_id_counter)
            return shape_id_counter

        # Assign unique ID to every single shape to guarantee 1:1 index alignment
        current_id = shape_id_counter
        shape_id_counter += 1

        if not shape.has_text_frame:
            return shape_id_counter

        text_content = shape.text_frame.text
        if not text_content.strip():
            return shape_id_counter

        left_pct = (shape.left / slide_width) * 100 if shape.left else 0
        top_pct = (shape.top / slide_height) * 100 if shape.top else 0
        width_pct = (shape.width / slide_width) * 100 if shape.width else 20
        height_val = shape.height if shape.height else (slide_height * 0.1)
        height_pct = (height_val / slide_height) * 100

        font_size = 18.0
        font_color = "#595959"
        font_family = "Calibri"
        is_bold = False
        is_italic = False
        align = "left"
        valign = "top"

        if shape.is_placeholder:
            ph_type = shape.placeholder_format.type
            if ph_type in (1, 3):
                font_size = 40.0
                font_color = "#595959"
                is_bold = True
                align = "center"
            elif ph_type == 4:
                font_size = 20.0
                font_color = "#7f7f7f"
                align = "center"

        if hasattr(shape.text_frame, 'vertical_anchor'):
            v_anchor = shape.text_frame.vertical_anchor
            if v_anchor == MSO_ANCHOR.MIDDLE:
                valign = "center"
            elif v_anchor == MSO_ANCHOR.BOTTOM:
                valign = "flex-end"

        if shape.text_frame.paragraphs:
            p = shape.text_frame.paragraphs[0]
            align = resolve_paragraph_alignment(p, shape)

            if p.font and p.font.size:
                font_size = p.font.size.pt

            for run in p.runs:
                if run.font:
                    if run.font.size:
                        font_size = run.font.size.pt
                    if run.font.name:
                        font_family = run.font.name
                    if run.font.bold is not None:
                        is_bold = run.font.bold
                    if run.font.italic is not None:
                        is_italic = run.font.italic
                    
                    font_color = get_exact_run_color(run, palette, font_color)
                    break

        slide_elements.append({
            "shape_idx": current_id,
            "left": round(left_pct, 2),
            "top": round(top_pct, 2),
            "width": round(width_pct, 2),
            "height": round(height_pct, 2),
            "text": text_content,
            "fontSize": font_size,
            "fontColor": font_color,
            "fontFamily": font_family,
            "isBold": is_bold,
            "isItalic": is_italic,
            "align": align,
            "valign": valign
        })

        return shape_id_counter

    for slide_idx, slide in enumerate(prs.slides):
        slide_elements = []
        counter = 0
        for shape in slide.shapes:
            counter = process_shape_tree(shape, slide_elements, counter)

        slides_data.append({
            "slide_index": slide_idx,
            "elements": slide_elements
        })

    return {
        "aspect_ratio": slide_width / slide_height,
        "slides": slides_data
    }

# -------------------------------------------------------------------
# PERFECT IN-PLACE PPTX MODIFIER (STRICT INDEX MATCH & STYLE PRESERVATION)
# -------------------------------------------------------------------
def apply_text_updates(pptx_path: str, updates: list, output_path: str):
    prs = Presentation(pptx_path)

    # Convert update list to dictionary lookup: updates_map[shape_idx] = new_text
    updates_by_slide = {}
    for update in updates:
        s_idx = update["slide_index"]
        sh_idx = update["shape_idx"]
        if s_idx not in updates_by_slide:
            updates_by_slide[s_idx] = {}
        updates_by_slide[s_idx][sh_idx] = update["text"]

    def update_shape_tree(shape, current_id, slide_updates):
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            for child in shape.shapes:
                current_id = update_shape_tree(child, current_id, slide_updates)
            return current_id

        target_id = current_id
        current_id += 1

        if shape.has_text_frame and target_id in slide_updates:
            new_text = slide_updates[target_id]
            tf = shape.text_frame
            tf.word_wrap = True

            # Clear stale autofit tags from XML
            try:
                bodyPr = tf._txBody.find('{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr')
                if bodyPr is not None:
                    normAutofit = bodyPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}normAutofit')
                    if normAutofit is not None:
                        normAutofit.attrib.pop('fontScale', None)
                        normAutofit.attrib.pop('lnSpcReduction', None)
            except Exception:
                pass

            lines = new_text.split('\n')
            paragraphs = tf.paragraphs

            for i, line in enumerate(lines):
                if i < len(paragraphs):
                    p = paragraphs[i]
                else:
                    p = tf.add_paragraph()

                if p.runs:
                    # Update text in existing run WITHOUT wiping font size or color
                    r0 = p.runs[0]
                    r0.text = line
                    for r in p.runs[1:]:
                        r.text = ""
                else:
                    p.text = line

            # Clear trailing unused paragraphs
            if len(lines) < len(paragraphs):
                for extra_p in paragraphs[len(lines):]:
                    for r in extra_p.runs:
                        r.text = ""
                    extra_p.text = ""

        return current_id

    for slide_idx, slide in enumerate(prs.slides):
        if slide_idx in updates_by_slide:
            slide_updates = updates_by_slide[slide_idx]
            counter = 0
            for shape in slide.shapes:
                counter = update_shape_tree(shape, counter, slide_updates)

    prs.save(output_path)

# -------------------------------------------------------------------
# ROUTES & UI
# -------------------------------------------------------------------
@app.get("/", response_class=HTMLResponse)
def serve_ui():
    return """
    <!DOCTYPE html>
    <html lang="en">
    <head>
      <meta charset="UTF-8">
      <title>GoToSlide - Synchronized Editor</title>
      <style>
        body { font-family: -apple-system, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 24px; }
        .container { max-width: 1100px; margin: 0 auto; }
        .card { background: #1e293b; border-radius: 12px; padding: 20px; border: 1px solid #334155; margin-bottom: 20px; }
        input[type="file"] { background: #0f172a; padding: 10px; border-radius: 6px; border: 1px solid #475569; color: #fff; }
        button { background: #f16917; color: white; border: none; padding: 10px 20px; border-radius: 6px; font-weight: 600; cursor: pointer; }
        button:hover { background: #e05806; }
        
        .canvas-wrapper {
          position: relative;
          width: 100%;
          background: #ffffff;
          border-radius: 8px;
          box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.5);
          overflow: hidden;
          margin-top: 20px;
        }

        .bg-layer {
          position: absolute;
          inset: 0;
          width: 100%;
          height: 100%;
          object-fit: contain;
          pointer-events: none;
        }

        .editable-overlay {
          position: absolute;
          background: transparent;
          border: 1px dashed rgba(241, 105, 23, 0.4);
          border-radius: 3px;
          outline: none;
          padding: 2px 4px;
          resize: none;
          box-sizing: border-box;
          overflow: hidden;
          line-height: 1.2;
          display: flex;
          flex-direction: column;
        }

        .editable-overlay:focus {
          border: 2px solid #f16917;
          background: #ffffff !important;
          color: #0f172a !important;
          z-index: 20;
          overflow: auto;
        }
      </style>
    </head>
    <body>
      <div class="container">
        <h2>GoToSlide Editor (Strict Synchronized Save)</h2>
        
        <div class="card">
          <input type="file" id="pptFile" accept=".pptx" />
          <button onclick="uploadPPT()">Upload PPTX</button>
        </div>

        <div id="editorArea" style="display:none;">
          <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom: 12px;">
            <div>
              <label>Select Slide: </label>
              <select id="slideSelect" onchange="renderSlide(this.value)" style="padding: 6px 12px; border-radius: 6px;"></select>
            </div>
            <button onclick="downloadPPT()" style="background: #10b981;">Download Fixed PPTX</button>
          </div>

          <div id="canvasContainer"></div>
        </div>
      </div>

      <script>
        let sessionData = null;
        let fileId = null;

        async function uploadPPT() {
          const fileInput = document.getElementById('pptFile');
          if (!fileInput.files[0]) return alert("Please select a file");

          const formData = new FormData();
          formData.append('file', fileInput.files[0]);

          const res = await fetch('/api/parse', { method: 'POST', body: formData });
          if (!res.ok) return alert("Failed to parse file");

          sessionData = await res.json();
          fileId = sessionData.file_id;

          const select = document.getElementById('slideSelect');
          select.innerHTML = '';
          sessionData.slides.forEach((slide, idx) => {
            select.innerHTML += `<option value="${idx}">Slide ${idx + 1}</option>`;
          });

          document.getElementById('editorArea').style.display = 'block';
          renderSlide(0);
        }

        function renderSlide(slideIdx) {
          const slide = sessionData.slides[slideIdx];
          const container = document.getElementById('canvasContainer');
          const aspectRatio = sessionData.aspect_ratio || (16/9);

          let html = `<div class="canvas-wrapper" style="aspect-ratio: ${aspectRatio};">`;

          if (slide.bg_image) {
            html += `<img src="${slide.bg_image}" class="bg-layer" alt="Background" />`;
          }

          slide.elements.forEach((el) => {
            const fontVwScale = (el.fontSize / 18) * 1.22;

            html += `
              <textarea 
                class="editable-overlay"
                style="
                  left: ${el.left}%; 
                  top: ${el.top}%; 
                  width: ${el.width}%; 
                  height: ${el.height}%; 
                  font-size: clamp(10px, ${fontVwScale}vw, ${el.fontSize * 1.5}px); 
                  font-family: '${el.fontFamily}', sans-serif;
                  font-weight: ${el.isBold ? 'bold' : 'normal'};
                  font-style: ${el.isItalic ? 'italic' : 'normal'};
                  color: ${el.fontColor};
                  text-align: ${el.align};
                  justify-content: ${el.valign};
                "
                onchange="updateElementText(${slideIdx}, ${el.shape_idx}, this.value)"
              >${el.text}</textarea>
            `;
          });

          html += `</div>`;
          container.innerHTML = html;
        }

        function updateElementText(slideIdx, shapeIdx, newText) {
          const el = sessionData.slides[slideIdx].elements.find(e => e.shape_idx === shapeIdx);
          if (el) el.text = newText;
        }

        async function downloadPPT() {
          const updates = [];
          sessionData.slides.forEach(slide => {
            slide.elements.forEach(el => {
              updates.push({
                slide_index: slide.slide_index,
                shape_idx: el.shape_idx,
                text: el.text
              });
            });
          });

          const res = await fetch('/api/save', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ file_id: fileId, updates: updates })
          });

          if (res.ok) {
            const blob = await res.blob();
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = "timeline_synchronized.pptx";
            a.click();
          }
        }
      </script>
    </body>
    </html>
    """

@app.post("/api/parse")
async def parse_presentation(file: UploadFile = File(...)):
    file_id = uuid.uuid4().hex
    temp_dir = tempfile.gettempdir()
    file_path = os.path.join(temp_dir, f"{file_id}.pptx")

    contents = await file.read()
    with open(file_path, "wb") as f:
        f.write(contents)

    prs = Presentation(file_path)
    parsed_data = extract_text_properties(prs, file_path)
    parsed_data["file_id"] = file_id

    for slide_data in parsed_data["slides"]:
        bg_path = render_blank_slide_background(file_path, slide_data["slide_index"], temp_dir)
        slide_data["bg_image"] = f"/api/bg/{os.path.basename(bg_path)}" if bg_path else ""

    SESSION_CACHE[file_id] = file_path
    return parsed_data

@app.get("/api/bg/{filename}")
async def get_background_image(filename: str):
    file_path = os.path.join(tempfile.gettempdir(), filename)
    if os.path.exists(file_path):
        return FileResponse(file_path, media_type="image/jpeg")
    raise HTTPException(status_code=404, detail="Image not found.")

@app.post("/api/save")
async def save_presentation(payload: dict):
    file_id = payload.get("file_id")
    updates = payload.get("updates", [])

    file_path = SESSION_CACHE.get(file_id)
    if not file_path or not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Session expired.")

    output_path = os.path.join(tempfile.gettempdir(), f"{file_id}_fixed.pptx")
    apply_text_updates(file_path, updates, output_path)

    return FileResponse(
        path=output_path,
        filename="timeline_synchronized.pptx",
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )