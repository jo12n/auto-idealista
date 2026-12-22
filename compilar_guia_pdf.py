r"""
Compila `GUIA_USUARIO.md` en `Guia_AutoIdealista.pdf` usando únicamente la biblioteca
estándar de Python + Microsoft Edge o Google Chrome en modo headless (`--print-to-pdf`).

Uso:
    .venv\Scripts\python.exe compilar_guia_pdf.py
"""

from __future__ import annotations

import html
import re
import subprocess
import tempfile
import textwrap
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_MD = BASE_DIR / "GUIA_USUARIO.md"
DEFAULT_PDF = BASE_DIR / "Guia_AutoIdealista.pdf"

BROWSER_CANDIDATES = [
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
]


def _find_browser() -> Path:
    for candidate in BROWSER_CANDIDATES:
        if candidate.is_file():
            return candidate
    raise FileNotFoundError(
        "No se encontró Microsoft Edge ni Google Chrome para generar el PDF."
    )


def _format_inline(text: str) -> str:
    """Convierte formato inline de Markdown (negritas, cursivas, código, <br>, URLs) a HTML."""
    # Preservar etiquetas <br> o <br/> escritas explícitamente en tablas
    text = re.sub(r"<br\s*/?>", "\x00BR\x00", text, flags=re.IGNORECASE)

    # Extraer spans de código `...` para no procesarles * o _ dentro
    code_slots: list[str] = []

    def _stash_code(m: re.Match[str]) -> str:
        raw = m.group(1)
        esc = html.escape(raw)
        if re.match(r"^https?://\S+$", raw):
            snippet = f'<a class="url-pill" href="{esc}">{esc}</a>'
        elif re.match(r"^(Ctrl|Alt|Shift|Enter|Esc)(\s*\+\s*[A-Za-z0-9]+)*$", raw):
            snippet = f'<kbd>{esc}</kbd>'
        else:
            snippet = f"<code>{esc}</code>"
        idx = len(code_slots)
        code_slots.append(snippet)
        return f"\x00CODE{idx}\x00"

    text = re.sub(r"`([^`]+)`", _stash_code, text)
    text = html.escape(text)

    # Negritas **...** y cursivas *...*
    text = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"(?<!\*)\*(?!\s)(.+?)(?<!\s)\*(?!\*)", r"<em>\1</em>", text)

    # Auto-enlazar URLs sueltas si quedaron fuera de backticks
    text = re.sub(
        r'(?<!href=")(https?://[^\s<]+)',
        r'<a href="\1">\1</a>',
        text,
    )

    # Restaurar código y saltos de línea
    for idx, snippet in enumerate(code_slots):
        text = text.replace(f"\x00CODE{idx}\x00", snippet)
    text = text.replace("\x00BR\x00", "<br>")
    return text


def _split_table_row(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [cell.strip() for cell in stripped.split("|")]


def markdown_to_html_body(md_text: str) -> str:
    """Convierte el subconjunto de Markdown usado en `GUIA_USUARIO.md` a HTML semántico."""
    lines = md_text.replace("\r\n", "\n").split("\n")
    out: list[str] = []
    i = 0
    n = len(lines)
    first_h1_done = False

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # Regla horizontal
        if re.fullmatch(r"-{3,}|\*{3,}", stripped):
            out.append("<hr>")
            i += 1
            continue

        # Bloque de código ```
        if stripped.startswith("```"):
            code_lines: list[str] = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1
            out.append(f"<pre><code>{html.escape(chr(10).join(code_lines))}</code></pre>")
            continue

        # Encabezados # .. ####
        h_match = re.match(r"^(#{1,4})\s+(.*)$", stripped)
        if h_match:
            level = len(h_match.group(1))
            title_html = _format_inline(h_match.group(2).strip())
            if level == 1 and not first_h1_done:
                first_h1_done = True
                # Capturar subtítulo en negrita inmediatamente debajo si existe
                subtitle_html = ""
                j = i + 1
                while j < n and not lines[j].strip():
                    j += 1
                if j < n and re.fullmatch(r"\*\*.+\*\*", lines[j].strip()):
                    subtitle_html = _format_inline(lines[j].strip()[2:-2])
                    i = j + 1
                else:
                    i += 1
                out.append(
                    '<header class="hero">'
                    '<div class="hero-badge">MANUAL DE USUARIO · WINDOWS</div>'
                    f"<h1>{title_html}</h1>"
                    + (f'<p class="hero-sub">{subtitle_html}</p>' if subtitle_html else "")
                    + "</header>"
                )
                continue
            cls = ' class="section-heading"' if level == 2 else ""
            out.append(f"<h{level}{cls}>{title_html}</h{level}>")
            i += 1
            continue

        # Citas / callouts >
        if stripped.startswith(">"):
            quote_lines: list[str] = []
            while i < n and lines[i].strip().startswith(">"):
                q = lines[i].strip()[1:].lstrip()
                quote_lines.append(q)
                i += 1
            raw_joined = "\n".join(quote_lines)
            upper_joined = raw_joined.upper()
            if "REGLA DE ORO" in upper_joined or "IMPORTANTE" in upper_joined:
                box_cls = "callout callout-warn"
            elif "SEGURIDAD" in upper_joined or "A SALVO" in upper_joined:
                box_cls = "callout callout-ok"
            else:
                box_cls = "callout callout-info"

            inner_parts: list[str] = []
            in_ul = False
            for ql in quote_lines:
                if not ql:
                    continue
                if ql.startswith("- "):
                    if not in_ul:
                        inner_parts.append("<ul>")
                        in_ul = True
                    inner_parts.append(f"<li>{_format_inline(ql[2:].strip())}</li>")
                else:
                    if in_ul:
                        inner_parts.append("</ul>")
                        in_ul = False
                    inner_parts.append(f"<p>{_format_inline(ql)}</p>")
            if in_ul:
                inner_parts.append("</ul>")
            out.append(f'<div class="{box_cls}">{"".join(inner_parts)}</div>')
            continue

        # Tablas Markdown
        if (
            "|" in stripped
            and i + 1 < n
            and re.fullmatch(r"\|?[\s:\-|]+\|?", lines[i + 1].strip())
            and "-" in lines[i + 1]
        ):
            headers = _split_table_row(lines[i])
            i += 2
            rows: list[list[str]] = []
            while i < n and lines[i].strip() and "|" in lines[i]:
                rows.append(_split_table_row(lines[i]))
                i += 1
            thead = "".join(f"<th>{_format_inline(h)}</th>" for h in headers)
            tbody_rows: list[str] = []
            for r in rows:
                tds = "".join(f"<td>{_format_inline(c)}</td>" for c in r)
                tbody_rows.append(f"<tr>{tds}</tr>")
            out.append(
                "<table>"
                f"<thead><tr>{thead}</tr></thead>"
                f"<tbody>{''.join(tbody_rows)}</tbody>"
                "</table>"
            )
            continue

        # Listas ordenadas (1. ...) o no ordenadas (- ...) con soporte de subelementos indentados
        ol_match = re.match(r"^(\d+)\.\s+(.*)$", line)
        ul_match = re.match(r"^[-*]\s+(.*)$", line)
        if ol_match or ul_match:
            tag = "ol" if ol_match else "ul"
            items_html: list[str] = []
            while i < n:
                cur = lines[i]
                if not cur.strip():
                    # Saltar líneas en blanco si a continuación sigue otro elemento de la misma lista
                    k = i + 1
                    while k < n and not lines[k].strip():
                        k += 1
                    if k < n and (
                        (tag == "ol" and re.match(r"^(\d+)\.\s+", lines[k]))
                        or (tag == "ul" and re.match(r"^[-*]\s+", lines[k]))
                    ):
                        i = k
                        continue
                    break
                cur_ol = re.match(r"^(\d+)\.\s+(.*)$", cur)
                cur_ul = re.match(r"^[-*]\s+(.*)$", cur)
                if (tag == "ol" and cur_ol) or (tag == "ul" and cur_ul):
                    item_text = cur_ol.group(2) if (tag == "ol" and cur_ol) else cur_ul.group(1)
                    sub_parts = [_format_inline(item_text.strip())]
                    i += 1
                    sub_bullets: list[str] = []
                    while i < n:
                        nxt = lines[i]
                        if not nxt.strip():
                            # Mirar si continúa contenido indentado tras línea en blanco
                            if i + 1 < n and (lines[i + 1].startswith("   ") or lines[i + 1].startswith("\t")):
                                i += 1
                                continue
                            break
                        if nxt.startswith("  ") or nxt.startswith("\t"):
                            nxt_s = nxt.strip()
                            if nxt_s.startswith("```"):
                                if sub_bullets:
                                    sub_parts.append("<ul>" + "".join(sub_bullets) + "</ul>")
                                    sub_bullets = []
                                code_lines = []
                                i += 1
                                while i < n and not lines[i].strip().startswith("```"):
                                    code_lines.append(lines[i])
                                    i += 1
                                if i < n:
                                    i += 1
                                dedented = textwrap.dedent("\n".join(code_lines))
                                sub_parts.append(
                                    f"<pre><code>{html.escape(dedented)}</code></pre>"
                                )
                            elif nxt_s.startswith(">"):
                                if sub_bullets:
                                    sub_parts.append("<ul>" + "".join(sub_bullets) + "</ul>")
                                    sub_bullets = []
                                q_lines = []
                                while i < n and lines[i].strip().startswith(">"):
                                    q_lines.append(lines[i].strip()[1:].lstrip())
                                    i += 1
                                q_html = "".join(f"<p>{_format_inline(ql)}</p>" for ql in q_lines if ql)
                                sub_parts.append(f'<div class="callout callout-info">{q_html}</div>')
                            elif re.match(r"^[-*]\s+", nxt_s):
                                sub_bullets.append(f"<li>{_format_inline(nxt_s[2:].strip())}</li>")
                                i += 1
                            else:
                                if sub_bullets:
                                    sub_parts.append("<ul>" + "".join(sub_bullets) + "</ul>")
                                    sub_bullets = []
                                sub_parts.append(f"<br>{_format_inline(nxt_s)}")
                                i += 1
                        else:
                            break
                    if sub_bullets:
                        sub_parts.append("<ul>" + "".join(sub_bullets) + "</ul>")
                    items_html.append(f"<li>{''.join(sub_parts)}</li>")
                else:
                    break
            out.append(f"<{tag}>{''.join(items_html)}</{tag}>")
            continue

        # Párrafo normal
        para_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith("#")
                or nxt.startswith(">")
                or nxt.startswith("```")
                or re.fullmatch(r"-{3,}|\*{3,}", nxt)
                or re.match(r"^(\d+)\.\s+", lines[i])
                or re.match(r"^[-*]\s+", lines[i])
            ):
                break
            para_lines.append(nxt)
            i += 1
        out.append(f"<p>{_format_inline(' '.join(para_lines))}</p>")

    return "\n".join(out)


def build_html_document(md_text: str) -> str:
    body = markdown_to_html_body(md_text)
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Guía de Instalación y Uso — Auto-Idealista</title>
<style>
  @page {{
    size: A4;
    margin: 16mm 15mm 16mm 15mm;
    @top-right {{
      content: "Auto-Idealista · Guía de Instalación y Uso";
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 8pt;
      color: #64748B;
    }}
    @bottom-left {{
      content: "Manual para usuarios de Windows";
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 8pt;
      color: #64748B;
    }}
    @bottom-right {{
      content: "Página " counter(page) " de " counter(pages);
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 8pt;
      font-weight: 600;
      color: #334155;
    }}
  }}

  @page :first {{
    @top-right {{
      content: "";
    }}
  }}

  * {{
    box-sizing: border-box;
  }}

  body {{
    font-family: "Segoe UI", "Calibri", Arial, sans-serif;
    font-size: 9.7pt;
    line-height: 1.46;
    color: #1E293B;
    margin: 0;
    padding: 0;
  }}

  .hero {{
    background: linear-gradient(135deg, #1B365D 0%, #254E85 100%);
    color: #FFFFFF;
    padding: 18px 24px 16px 24px;
    border-radius: 10px;
    margin-bottom: 14px;
  }}

  .hero-badge {{
    display: inline-block;
    background: rgba(255, 255, 255, 0.16);
    color: #E2E8F0;
    font-size: 8pt;
    font-weight: 700;
    letter-spacing: 0.08em;
    padding: 3px 9px;
    border-radius: 4px;
    margin-bottom: 8px;
  }}

  .hero h1 {{
    margin: 0;
    font-size: 20pt;
    line-height: 1.2;
    font-weight: 700;
    color: #FFFFFF;
  }}

  .hero-sub {{
    margin: 7px 0 0 0;
    font-size: 10.5pt;
    color: #CBD5E1;
    font-weight: 400;
  }}

  hr {{
    border: none;
    border-top: 1px solid #E2E8F0;
    margin: 12px 0;
  }}

  h2 {{
    font-size: 13pt;
    color: #1B365D;
    border-bottom: 2px solid #2B6CB0;
    padding-bottom: 3px;
    margin: 15px 0 8px 0;
    page-break-after: avoid;
    break-after: avoid;
  }}

  h3 {{
    font-size: 10.8pt;
    color: #1E3A5F;
    margin: 11px 0 5px 0;
    page-break-after: avoid;
    break-after: avoid;
  }}

  h4 {{
    font-size: 9.8pt;
    color: #2563EB;
    margin: 8px 0 4px 0;
    page-break-after: avoid;
    break-after: avoid;
  }}

  p {{
    margin: 0 0 6px 0;
  }}

  ul, ol {{
    margin: 3px 0 8px 0;
    padding-left: 20px;
  }}

  li {{
    margin-bottom: 4px;
  }}

  li > ul {{
    margin-top: 4px;
    margin-bottom: 4px;
  }}

  code {{
    font-family: "Consolas", "Courier New", monospace;
    font-size: 9.2pt;
    background: #F1F5F9;
    color: #0F172A;
    padding: 1px 5px;
    border-radius: 4px;
    border: 1px solid #E2E8F0;
  }}

  kbd {{
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 8.8pt;
    font-weight: 700;
    white-space: nowrap;
    background: #FFFFFF;
    color: #0F172A;
    padding: 1px 6px;
    border-radius: 4px;
    border: 1px solid #94A3B8;
    box-shadow: 0 1.5px 0 #94A3B8;
  }}

  a {{
    color: #1D4ED8;
    text-decoration: underline;
    word-break: break-word;
  }}

  a.url-pill {{
    font-family: "Consolas", "Courier New", monospace;
    font-size: 9.2pt;
    background: #EFF6FF;
    color: #1D4ED8;
    padding: 2px 6px;
    border-radius: 4px;
    border: 1px solid #BFDBFE;
    text-decoration: none;
  }}

  pre {{
    background: #0F172A;
    color: #E2E8F0;
    padding: 11px 14px;
    border-radius: 7px;
    margin: 8px 0 10px 0;
    overflow-x: hidden;
    page-break-inside: avoid;
    break-inside: avoid;
  }}

  pre code {{
    background: transparent;
    color: #E2E8F0;
    border: none;
    padding: 0;
    font-size: 9pt;
    line-height: 1.45;
  }}

  .callout {{
    border-radius: 7px;
    padding: 10px 14px;
    margin: 10px 0 12px 0;
    border-left: 4px solid #2563EB;
    page-break-inside: avoid;
    break-inside: avoid;
  }}

  .callout p:last-child, .callout ul:last-child {{
    margin-bottom: 0;
  }}

  .callout-info {{
    background: #EFF6FF;
    border-left-color: #2563EB;
    color: #1E3A8A;
  }}

  .callout-warn {{
    background: #FFFBEB;
    border-left-color: #D97706;
    color: #78350F;
  }}

  .callout-ok {{
    background: #ECFDF5;
    border-left-color: #059669;
    color: #065F46;
  }}

  table {{
    width: 100%;
    border-collapse: collapse;
    margin: 10px 0 14px 0;
    font-size: 9.4pt;
  }}

  thead {{
    display: table-header-group;
  }}

  tr {{
    page-break-inside: avoid;
    break-inside: avoid;
  }}

  th {{
    background: #1B365D;
    color: #FFFFFF;
    text-align: left;
    padding: 7px 10px;
    font-weight: 600;
    border: 1px solid #1B365D;
  }}

  td {{
    padding: 7px 10px;
    border: 1px solid #CBD5E1;
    vertical-align: top;
  }}

  tbody tr:nth-child(even) {{
    background: #F8FAFC;
  }}
</style>
</head>
<body>
{body}
</body>
</html>
"""


def compile_markdown_to_pdf(
    md_path: Path = DEFAULT_MD,
    pdf_path: Path = DEFAULT_PDF,
) -> Path:
    if not md_path.is_file():
        raise FileNotFoundError(f"No se encontró el archivo Markdown: {md_path}")

    browser = _find_browser()
    md_text = md_path.read_text(encoding="utf-8")
    html_doc = build_html_document(md_text)

    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="guia_pdf_") as tmp_dir:
        html_file = Path(tmp_dir) / "guia.html"
        html_file.write_text(html_doc, encoding="utf-8")
        user_data_dir = Path(tmp_dir) / "profile"

        cmd = [
            str(browser),
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            f"--user-data-dir={user_data_dir}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={pdf_path.resolve()}",
            html_file.resolve().as_uri(),
        ]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if result.returncode != 0 or not pdf_path.is_file() or pdf_path.stat().st_size == 0:
            raise RuntimeError(
                f"Falló la compilación del PDF con {browser.name} (código {result.returncode}):\n"
                f"{result.stderr or result.stdout}"
            )

    print(
        f"PDF generado correctamente: {pdf_path} "
        f"({pdf_path.stat().st_size / 1024:.1f} KB)"
    )
    return pdf_path


if __name__ == "__main__":
    compile_markdown_to_pdf()
