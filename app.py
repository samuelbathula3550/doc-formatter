from flask import Flask, render_template, request, jsonify, send_file
from io import BytesIO
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import html
from bs4 import BeautifulSoup
import re

import os
app = Flask(__name__, template_folder=os.path.join(os.getcwd(), "templates"))
print("Using templates from:", os.path.join(os.getcwd(), "templates"))

def html_to_docx(html_content):
    doc = Document()
    
    # Remove default Word spacing to match your web preview exactly
    style = doc.styles['Normal']
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.line_spacing = 1.0

    # Map basic color names to Hex codes (python-docx requires Hex)
    color_map = {
        'red': 'FF0000', 'blue': '0000FF', 'green': '008000', 'black': '000000',
        'white': 'FFFFFF', 'yellow': 'FFFF00', 'purple': '800080', 'orange': 'FFA500',
        'gray': '808080', 'grey': '808080'
    }

    # Split by <br> to handle line breaks exactly as your frontend generated them
    lines = re.split(r'<br\s*/?>', html_content, flags=re.IGNORECASE)
    
    for line_html in lines:
        if not line_html.strip():
            doc.add_paragraph() # Preserve empty lines
            continue
        
        line_soup = BeautifulSoup(line_html, 'html.parser')
        text_content = line_soup.get_text(strip=True)
        is_bullet = text_content.startswith('•')
        
        # Use Word's native bullet style if detected
        para = doc.add_paragraph(style='List Bullet' if is_bullet else None)
        
        # Extract alignment from the outermost div
        align = 'left'
        div_tag = line_soup.find('div')
        if div_tag and 'style' in div_tag.attrs:
            style_str = div_tag['style']
            if 'text-align:center' in style_str: align = 'center'
            elif 'text-align:right' in style_str: align = 'right'
        
        if align == 'center':
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == 'right':
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Recursive function to apply nested styles (Bold, Italic, Color, Size)
        def add_runs(element, c_bold=False, c_italic=False, c_underline=False, c_color=None, c_size=None):
            if isinstance(element, str):
                text = element
                # Remove the manual '• ' character so Word's native bullet looks clean
                if is_bullet and text.strip().startswith('•'):
                    text = text.strip()[1:].lstrip()
                
                if text:
                    run = para.add_run(text)
                    run.font.bold = c_bold
                    run.font.italic = c_italic
                    run.font.underline = c_underline
                    
                    if c_color:
                        try:
                            hex_color = color_map.get(c_color.lower(), c_color)
                            if hex_color.startswith('#'):
                                hex_color = hex_color[1:] # Remove '#' if present
                            run.font.color.rgb = RGBColor.from_string(hex_color)
                        except Exception:
                            pass # Fallback to default black if color is invalid
                    
                    if c_size:
                        # Convert px to pt (1px ≈ 0.75pt)
                        run.font.size = Pt(int(c_size * 0.75))
                return

            tag = element.name
            style_str = element.get('style', '')
            
            # Inherit and update styles based on current HTML tag
            n_bold = c_bold or tag in ['b', 'strong'] or 'font-weight:bold' in style_str
            n_italic = c_italic or tag in ['i', 'em'] or 'font-style:italic' in style_str
            n_underline = c_underline or tag == 'u' or 'text-decoration:underline' in style_str
            
            n_color = c_color
            color_match = re.search(r'color:\s*([^;]+)', style_str)
            if color_match:
                n_color = color_match.group(1).strip()
                
            n_size = c_size
            size_match = re.search(r'font-size:\s*(\d+)', style_str)
            if size_match:
                n_size = int(size_match.group(1))
                
            # Process child elements
            for child in element.children:
                add_runs(child, n_bold, n_italic, n_underline, n_color, n_size)

        # Start processing the line
        for child in line_soup.children:
            add_runs(child)
            
    return doc

def is_likely_heading(line, line_index):
    line = line.strip()
    if not line:
        return False
    
    # Simple rule: Only ALL CAPS lines are headings
    if line.isupper() and len(line) > 2:
        return True
        
    return False

def apply_formatting(text, command):
    text = html.escape(text)   # ADD THIS LINE
    text = text.replace("**", "")
    lines = text.split("\n")
    new_lines = []

    cmd = command.lower()

        # ------------------ STANDARD FORMAT PRESET ------------------
    if "standard format" in cmd:
        for line_index, line in enumerate(lines):
            formatted_line = line
            is_heading = is_likely_heading(line, line_index)
            
            if is_heading:
                formatted_line = f"<b><u>{formatted_line}</u></b>"
                style_str = "font-size:25px;"
                formatted_line = f"<div style='text-align:center;{style_str}'>{formatted_line}</div>"
            else:
                formatted_line = f"<i>{formatted_line}</i>"
                style_str = "font-size:20px;"
                formatted_line = f"<div style='text-align:left;{style_str}'>{formatted_line}</div>"
            new_lines.append(formatted_line)
        return "<br>".join(new_lines)

    # ------------------ FONT SIZE
    heading_font_size = rest_font_size = all_font_size = None
    if "heading - fontsize -" in cmd:
        try: heading_font_size = int(cmd.split("heading - fontsize -")[1].split()[0])
        except: pass
    if "rest - fontsize -" in cmd:
        try: rest_font_size = int(cmd.split("rest - fontsize -")[1].split()[0])
        except: pass
    if "all - fontsize -" in cmd:
        try: all_font_size = int(cmd.split("all - fontsize -")[1].split()[0])
        except: pass

    # ------------------ COLOR
    heading_color = rest_color = all_color = None
    if "heading - color -" in cmd:
        try: heading_color = cmd.split("heading - color -")[1].split()[0]
        except: pass
    if "rest - color -" in cmd:
        try: rest_color = cmd.split("rest - color -")[1].split()[0]
        except: pass
    if "all - color -" in cmd:
        try: all_color = cmd.split("all - color -")[1].split()[0]
        except: pass

    for line_index, line in enumerate(lines):
        if line.strip() == "":
            new_lines.append("<br>")
            continue

        formatted_line = line
        is_heading = is_likely_heading(line, line_index)

        # ------------------ BOLD / ITALIC / UNDERLINE ------------------
        if is_heading:
            if "heading - b" in cmd: formatted_line = f"<b>{formatted_line}</b>"
            if "heading - i" in cmd: formatted_line = f"<i>{formatted_line}</i>"
            if "heading - u" in cmd: formatted_line = f"<u>{formatted_line}</u>"
        else:
            if "rest - b" in cmd: formatted_line = f"<b>{formatted_line}</b>"
            if "rest - i" in cmd: formatted_line = f"<i>{formatted_line}</i>"
            if "rest - u" in cmd: formatted_line = f"<u>{formatted_line}</u>"
        if "all - b" in cmd: formatted_line = f"<b>{formatted_line}</b>"
        if "all - i" in cmd: formatted_line = f"<i>{formatted_line}</i>"
        if "all - u" in cmd: formatted_line = f"<u>{formatted_line}</u>"

        # ------------------ BULLETS ------------------
        bullet = False

        if "all - bullet" in cmd:
            bullet = True
        elif is_heading and "heading - bullet" in cmd:
            bullet = True
        elif not is_heading and "rest - bullet" in cmd:
            bullet = True

        if bullet:
            formatted_line = f"• {formatted_line}"

        # ------------------ FONT SIZE & COLOR ------------------
        font_size = None
        color = None
        if all_font_size: font_size = all_font_size
        elif is_heading and heading_font_size: font_size = heading_font_size
        elif not is_heading and rest_font_size: font_size = rest_font_size

        if all_color: color = all_color
        elif is_heading and heading_color: color = heading_color
        elif not is_heading and rest_color: color = rest_color

        if font_size or color:
            style_str = ""
            if font_size: style_str += f"font-size:{font_size}px;"
            if color: style_str += f"color:{color};"
            formatted_line = f"<span style='{style_str}'>{formatted_line}</span>"

        # ------------------ ALIGNMENT ------------------
        align_value = None
        if is_heading:
            if "heading - align - l" in cmd: align_value = "left"
            elif "heading - align - c" in cmd: align_value = "center"
            elif "heading - align - r" in cmd: align_value = "right"
        else:
            if "rest - align - l" in cmd: align_value = "left"
            elif "rest - align - c" in cmd: align_value = "center"
            elif "rest - align - r" in cmd: align_value = "right"
        if "all - align - l" in cmd: align_value = "left"
        elif "all - align - c" in cmd: align_value = "center"
        elif "all - align - r" in cmd: align_value = "right"

        if align_value:
            formatted_line = f"<div style='text-align:{align_value}'>{formatted_line}</div>"

        new_lines.append(formatted_line)

    return "<br>".join(new_lines)


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/format", methods=["POST"])
def format_text():
    data = request.json
    text = data["text"]
    command = data["command"]
    formatted_text = apply_formatting(text, command)
    return jsonify({"output": formatted_text})

@app.route("/upload", methods=["POST"])
def upload_file():
    file = request.files["file"]

    if file.filename.endswith(".txt"):
        text = file.read().decode("utf-8")

    elif file.filename.endswith(".docx"):
        doc = Document(file)
        text = "\n".join([para.text for para in doc.paragraphs])

    else:
        return jsonify({"text": "Unsupported file type"})

    return jsonify({"text": text})

@app.route("/download", methods=["POST"])
def download_file():
    data = request.json
    content = data["content"]
    filetype = data["filetype"]

    if filetype == "txt":
        soup = BeautifulSoup(content, "html.parser")
        plain_text = soup.get_text("\n")
        
        buffer = BytesIO()
        buffer.write(plain_text.encode("utf-8"))
        buffer.seek(0)

        return send_file(
            buffer,
            as_attachment=True,
            download_name="formatted_document.txt",
            mimetype="text/plain"
        )

    elif filetype == "docx":
        # Generate the document using our new precise parser
        doc = html_to_docx(content)
        
        # Save to memory buffer (no temp files needed)
        buffer = BytesIO()
        doc.save(buffer)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name="formatted_document.docx",
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    return jsonify({"error": "Unsupported file type"})
    
if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host='0.0.0.0', port=port, debug=False)