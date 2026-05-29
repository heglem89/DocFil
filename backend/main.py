"""
DocFill Online — Backend FastAPI
"""
import base64
import io
import json
import os
import uuid
from datetime import datetime

from fastapi import FastAPI, HTTPException, BackgroundTasks
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

from database import init_db, create_form, list_forms, get_form, delete_form
from database import save_response, list_responses
from email_sender import send_docx

# ------------------------------------------------------------------ docx deps
from copy import deepcopy
import re
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ------------------------------------------------------------------ setup

BASE_URL = os.environ.get("BASE_URL", "http://localhost:8000")

app = FastAPI(title="DocFill Online")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.on_event("startup")
def startup():
    init_db()


# ------------------------------------------------------------------ models

class PublishRequest(BaseModel):
    config: dict
    template_b64: str
    template_filename: str
    notification_email: str


class SubmitRequest(BaseModel):
    values: dict          # field_id -> str | list[str]
    formats: dict = {}    # field_id -> format string (para MultiField)


# ------------------------------------------------------------------ routes

@app.post("/forms", status_code=201)
def publish_form(body: PublishRequest):
    form_id = str(uuid.uuid4())
    template_bytes = base64.b64decode(body.template_b64)
    config_name = body.config.get("name", "Formulário")

    create_form(
        form_id=form_id,
        config_name=config_name,
        config_dict=body.config,
        template_bytes=template_bytes,
        template_filename=body.template_filename,
        notification_email=body.notification_email,
    )
    return {
        "id": form_id,
        "form_url": f"{BASE_URL}/forms/{form_id}",
    }


@app.get("/forms")
def get_forms():
    forms = list_forms()
    return [
        {
            **f,
            "form_url": f"{BASE_URL}/forms/{f['id']}",
        }
        for f in forms
    ]


@app.get("/forms/{form_id}", response_class=HTMLResponse)
def serve_form(form_id: str):
    form = get_form(form_id)
    if not form:
        raise HTTPException(status_code=404, detail="Formulário não encontrado.")
    config = json.loads(form["config_json"])
    return _render_form_html(form_id, config)


@app.post("/forms/{form_id}/submit")
def submit_form(form_id: str, body: SubmitRequest, bg: BackgroundTasks):
    form = get_form(form_id)
    if not form:
        raise HTTPException(status_code=404, detail="Formulário não encontrado.")

    response_id = str(uuid.uuid4())
    save_response(response_id, form_id, body.values)

    bg.add_task(
        _generate_and_send,
        form=form,
        values=body.values,
        formats=body.formats,
        response_id=response_id,
    )

    return {"status": "ok", "response_id": response_id}


@app.delete("/forms/{form_id}", status_code=204)
def unpublish_form(form_id: str):
    form = get_form(form_id)
    if not form:
        raise HTTPException(status_code=404, detail="Formulário não encontrado.")
    delete_form(form_id)


@app.get("/forms/{form_id}/responses")
def get_responses(form_id: str):
    form = get_form(form_id)
    if not form:
        raise HTTPException(status_code=404, detail="Formulário não encontrado.")
    config = json.loads(form["config_json"])
    field_labels = {f["id"]: f["label"] for f in config.get("fields", [])}

    rows = list_responses(form_id)
    return [
        {
            "id": r["id"],
            "submitted_at": r["submitted_at"],
            "values": json.loads(r["values_json"]),
            "field_labels": field_labels,
        }
        for r in rows
    ]


# ------------------------------------------------------------------ background

def _generate_and_send(form: dict, values: dict, formats: dict, response_id: str):
    try:
        config = json.loads(form["config_json"])
        template_bytes = form["template"]

        docx_bytes = _fill_template(template_bytes, config, values, formats)

        form_name = config.get("name", "Formulário")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{form_name}_{ts}.docx"

        send_docx(
            to_email=form["notification_email"],
            form_name=form_name,
            docx_bytes=docx_bytes,
            docx_filename=filename,
        )
    except Exception as e:
        # Em produção, logar o erro adequadamente
        print(f"[DocFill] Erro ao gerar/enviar doc (response {response_id}): {e}")


# ------------------------------------------------------------------ docx engine

def _fill_template(template_bytes: bytes, config: dict, values: dict, formats: dict) -> bytes:
    doc = Document(io.BytesIO(template_bytes))
    fields = config.get("fields", [])
    marker_map = {f"[{i + 1}]": f for i, f in enumerate(fields)}

    paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs.extend(cell.paragraphs)

    for para in paragraphs:
        _process_paragraph(para, marker_map, values, formats)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _process_paragraph(para, marker_map: dict, values: dict, formats: dict):
    full_text = "".join(r.text for r in para.runs)
    markers = re.findall(r'\[\d+\]', full_text)
    for marker in markers:
        field = marker_map.get(marker)
        if field:
            _replace_marker(para, marker, field, values, formats)


def _replace_marker(para, marker: str, field: dict, values: dict, formats: dict):
    kind = field.get("kind")
    fid = field.get("id")

    for run in para.runs:
        if marker not in run.text:
            continue
        rpr = deepcopy(run._r.find(qn("w:rPr")))

        if kind in ("simple", "masked"):
            text = values.get(fid, "")
            lines = str(text).split("\n")
            run.text = run.text.replace(marker, lines[0], 1)
            ref = para
            for line in lines[1:]:
                ref = _insert_after(ref, line, rpr)

        elif kind == "multi":
            selected_ids = values.get(fid, [])
            options = field.get("options", [])
            selected_texts = [o["text"] for o in options if o["id"] in selected_ids]
            fmt = formats.get(fid) or field.get("format", "single-paragraph")

            if fmt == "single-paragraph":
                blocks = [" ".join(selected_texts)] if selected_texts else []
            elif fmt == "multi-paragraph":
                blocks = selected_texts
            else:  # bullet-points
                blocks = [f"• {t}" for t in selected_texts]

            if not blocks:
                run.text = run.text.replace(marker, "", 1)
            else:
                run.text = run.text.replace(marker, blocks[0], 1)
                ref = para
                for block in blocks[1:]:
                    ref = _insert_after(ref, block, rpr)
        break


def _insert_after(ref_para, text: str, rpr_xml=None):
    new_p = OxmlElement("w:p")
    pPr = ref_para._p.find(qn("w:pPr"))
    if pPr is not None:
        new_p.append(deepcopy(pPr))
    new_r = OxmlElement("w:r")
    if rpr_xml is not None:
        new_r.append(deepcopy(rpr_xml))
    new_t = OxmlElement("w:t")
    new_t.text = text
    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    new_r.append(new_t)
    new_p.append(new_r)
    ref_para._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    return Paragraph(new_p, ref_para._p.getparent())


# ------------------------------------------------------------------ HTML form

def _render_form_html(form_id: str, config: dict) -> str:
    fields = config.get("fields", [])
    form_name = config.get("name", "Formulário")
    fields_js = json.dumps(fields, ensure_ascii=False)

    fields_html = ""
    for i, field in enumerate(fields):
        kind = field.get("kind")
        fid = field.get("id")
        label = field.get("label", f"Campo {i + 1}")
        marker = f"[{i + 1}]"

        fields_html += f'<div class="field-group" id="fg-{fid}">\n'
        fields_html += f'  <label for="f-{fid}">{marker} {label}</label>\n'

        if kind == "simple":
            placeholder = field.get("placeholder", "")
            fields_html += (
                f'  <textarea id="f-{fid}" name="{fid}" '
                f'placeholder="{placeholder}" required rows="3"></textarea>\n'
            )

        elif kind == "masked":
            mask = field.get("mask", "")
            fields_html += (
                f'  <input type="text" id="f-{fid}" name="{fid}" '
                f'data-mask="{mask}" required />\n'
            )

        elif kind == "multi":
            options = field.get("options", [])
            fmt = field.get("format", "single-paragraph")
            fmt_label = {
                "single-paragraph": "Parágrafo único",
                "multi-paragraph": "Parágrafos separados",
                "bullet-points": "Bullet points",
            }.get(fmt, fmt)

            for opt in options:
                oid = opt.get("id")
                olabel = opt.get("label", "")
                fields_html += (
                    f'  <label class="checkbox-label">'
                    f'<input type="checkbox" name="{fid}" value="{oid}" /> {olabel}</label>\n'
                )
            fields_html += (
                f'  <div class="format-row">'
                f'<span>Formato:</span>'
                f'<select name="fmt_{fid}">'
                f'<option value="single-paragraph"'
                f'{" selected" if fmt == "single-paragraph" else ""}>Parágrafo único</option>'
                f'<option value="multi-paragraph"'
                f'{" selected" if fmt == "multi-paragraph" else ""}>Parágrafos separados</option>'
                f'<option value="bullet-points"'
                f'{" selected" if fmt == "bullet-points" else ""}>Bullet points</option>'
                f'</select></div>\n'
            )

        fields_html += '</div>\n'

    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{form_name}</title>
  <style>
    *, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
    body {{
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: #f4f6f9;
      color: #1a1a2e;
      min-height: 100vh;
      display: flex;
      justify-content: center;
      padding: 2rem 1rem;
    }}
    .card {{
      background: #fff;
      border-radius: 16px;
      box-shadow: 0 4px 24px rgba(0,0,0,.08);
      padding: 2rem;
      width: 100%;
      max-width: 640px;
      height: fit-content;
    }}
    h1 {{ font-size: 1.5rem; margin-bottom: 1.5rem; color: #1a1a2e; }}
    .field-group {{ margin-bottom: 1.4rem; }}
    label {{
      display: block;
      font-weight: 600;
      margin-bottom: .4rem;
      font-size: .95rem;
    }}
    textarea, input[type=text], select {{
      width: 100%;
      padding: .6rem .8rem;
      border: 1.5px solid #d0d5dd;
      border-radius: 8px;
      font-size: 1rem;
      font-family: inherit;
      transition: border-color .2s;
      background: #fafafa;
    }}
    textarea:focus, input[type=text]:focus, select:focus {{
      outline: none;
      border-color: #3b82f6;
      background: #fff;
    }}
    textarea {{ resize: vertical; min-height: 80px; }}
    .checkbox-label {{
      display: flex;
      align-items: center;
      gap: .5rem;
      font-weight: 400;
      margin-bottom: .3rem;
      cursor: pointer;
    }}
    .checkbox-label input {{ width: auto; }}
    .format-row {{
      display: flex;
      align-items: center;
      gap: .5rem;
      margin-top: .6rem;
      font-size: .85rem;
      color: #666;
    }}
    .format-row select {{ width: auto; font-size: .85rem; padding: .3rem .5rem; }}
    button[type=submit] {{
      width: 100%;
      padding: .85rem;
      background: #3b82f6;
      color: #fff;
      border: none;
      border-radius: 10px;
      font-size: 1.05rem;
      font-weight: 600;
      cursor: pointer;
      margin-top: 1rem;
      transition: background .2s;
    }}
    button[type=submit]:hover {{ background: #2563eb; }}
    button[type=submit]:disabled {{ background: #93c5fd; cursor: default; }}
    #msg {{
      margin-top: 1rem;
      padding: .8rem 1rem;
      border-radius: 8px;
      font-weight: 500;
      display: none;
    }}
    #msg.success {{ background: #dcfce7; color: #166534; display: block; }}
    #msg.error   {{ background: #fee2e2; color: #991b1b; display: block; }}
  </style>
</head>
<body>
<div class="card">
  <h1>{form_name}</h1>
  <form id="docfill-form">
    {fields_html}
    <button type="submit" id="btn-submit">Enviar</button>
    <div id="msg"></div>
  </form>
</div>
<script>
const FIELDS = {fields_js};
const FORM_ID = "{form_id}";

// Máscara simples para campos masked
document.querySelectorAll('input[data-mask]').forEach(input => {{
  const mask = input.dataset.mask;
  if (!mask) return;
  input.addEventListener('input', () => {{
    let raw = input.value.replace(/[^a-zA-Z0-9]/g, '');
    let result = '';
    let ri = 0;
    for (let mi = 0; mi < mask.length && ri < raw.length; mi++) {{
      if (mask[mi] === '0' || mask[mi] === 'A') {{
        result += raw[ri++];
      }} else {{
        result += mask[mi];
        if (raw[ri] === mask[mi]) ri++;
      }}
    }}
    input.value = result;
  }});
}});

document.getElementById('docfill-form').addEventListener('submit', async e => {{
  e.preventDefault();
  const btn = document.getElementById('btn-submit');
  const msg = document.getElementById('msg');
  btn.disabled = true;
  btn.textContent = 'Enviando…';
  msg.className = '';
  msg.style.display = 'none';

  const values = {{}};
  const formats = {{}};

  FIELDS.forEach(field => {{
    const fid = field.id;
    if (field.kind === 'simple') {{
      const el = document.querySelector(`textarea[name="${{fid}}"]`);
      values[fid] = el ? el.value : '';
    }} else if (field.kind === 'masked') {{
      const el = document.querySelector(`input[name="${{fid}}"]`);
      values[fid] = el ? el.value : '';
    }} else if (field.kind === 'multi') {{
      const checked = [...document.querySelectorAll(`input[name="${{fid}}"]:checked`)];
      values[fid] = checked.map(c => c.value);
      const fmtEl = document.querySelector(`select[name="fmt_${{fid}}"]`);
      if (fmtEl) formats[fid] = fmtEl.value;
    }}
  }});

  try {{
    const resp = await fetch(`/forms/${{FORM_ID}}/submit`, {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ values, formats }}),
    }});
    if (!resp.ok) throw new Error(await resp.text());
    msg.textContent = '✓ Resposta enviada com sucesso! Obrigado.';
    msg.className = 'success';
    document.getElementById('docfill-form').reset();
  }} catch (err) {{
    msg.textContent = 'Erro ao enviar: ' + err.message;
    msg.className = 'error';
  }} finally {{
    btn.disabled = false;
    btn.textContent = 'Enviar';
  }}
}});
</script>
</body>
</html>"""
