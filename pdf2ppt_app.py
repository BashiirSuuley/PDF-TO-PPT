import streamlit as st
import anthropic
import json
import base64
import tempfile
import os
import subprocess
import sys
import re

# ── Page config ───────────────────────────────────────────────
st.set_page_config(
    page_title="PDF → PowerPoint · AI Converter",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ── CSS ───────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=DM+Sans:wght@300;400;500&display=swap');
html,body,[class*=css]{font-family:'DM Sans',sans-serif;background:#0f0f0f !important;color:#e8e0d8 !important;}
.stApp{background:#0f0f0f !important;}
section[data-testid=stSidebar]{background:#0a0a0a !important;border-right:1px solid #222;}
section[data-testid=stSidebar] *{color:#aaa !important;}
.hero{background:linear-gradient(135deg,#1a1a2e 0%,#16213e 50%,#0f3460 100%);
  border-radius:16px;padding:2.5rem 2rem;margin-bottom:1.5rem;text-align:center;
  border:1px solid #1e3a5f;}
.hero h1{font-family:'Syne',sans-serif;font-size:2.4rem;font-weight:800;
  color:#fff;margin:0 0 .5rem;letter-spacing:-.02em;}
.hero p{font-size:1rem;color:#7ab3d4;margin:0;}
.step-card{background:#161616;border:1px solid #222;border-radius:12px;
  padding:1.2rem 1.4rem;margin-bottom:.8rem;}
.step-num{font-family:'Syne',sans-serif;font-size:2rem;font-weight:800;
  color:#1e90ff;line-height:1;margin-bottom:.3rem;}
.step-title{font-size:.95rem;font-weight:500;color:#fff;margin-bottom:.2rem;}
.step-desc{font-size:.82rem;color:#666;}
.theme-btn{display:flex;align-items:center;gap:10px;padding:.7rem 1rem;
  background:#161616;border:1px solid #222;border-radius:8px;
  cursor:pointer;transition:all .15s;margin-bottom:.4rem;width:100%;}
.theme-btn:hover{border-color:#1e90ff;background:rgba(30,144,255,0.05);}
.theme-btn.active{border-color:#1e90ff;background:rgba(30,144,255,0.1);}
.theme-dot{width:16px;height:16px;border-radius:50%;flex-shrink:0;}
.theme-name{font-size:.85rem;font-weight:500;color:#e8e0d8;}
.progress-bar{background:#1a1a1a;border-radius:8px;height:6px;overflow:hidden;margin:.5rem 0;}
.progress-fill{height:100%;border-radius:8px;background:linear-gradient(90deg,#1e90ff,#00c896);
  transition:width .4s ease;}
.slide-preview{background:#1a1a2e;border:1px solid #1e3a5f;border-radius:8px;
  padding:.8rem;margin-bottom:.5rem;font-size:.82rem;}
.slide-num{font-family:'Syne',sans-serif;font-size:.7rem;font-weight:700;
  color:#1e90ff;text-transform:uppercase;letter-spacing:.1em;margin-bottom:.3rem;}
.slide-title-prev{font-size:.95rem;font-weight:600;color:#fff;margin-bottom:.3rem;}
.slide-bullets{color:#7ab3d4;font-size:.78rem;line-height:1.6;}
.success-box{background:#0a1e0a;border:1px solid #1a4a1a;border-radius:12px;
  padding:1.5rem;text-align:center;}
.success-icon{font-size:3rem;margin-bottom:.5rem;}
.success-title{font-family:'Syne',sans-serif;font-size:1.4rem;font-weight:700;color:#00c896;}
.success-sub{font-size:.85rem;color:#7ab3d4;margin-top:.3rem;}
.stTextInput>div>div{background:#161616 !important;border-color:#333 !important;color:#fff !important;}
.stSelectbox>div>div{background:#161616 !important;border-color:#333 !important;color:#fff !important;}
.stSlider>div{color:#fff !important;}
#MainMenu,footer,header{visibility:hidden;}
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────
THEMES = {
    "Midnight Executive": {"bg": "1E2761", "accent": "4A90D9", "text": "FFFFFF", "sub": "CADCFC", "dark": True},
    "Ocean Depth":        {"bg": "065A82", "accent": "21B0FF", "text": "FFFFFF", "sub": "A8D8F0", "dark": True},
    "Forest Pro":         {"bg": "1B4332", "accent": "52B788", "text": "FFFFFF", "sub": "B7E4C7", "dark": True},
    "Cherry Bold":        {"bg": "990011", "accent": "FF6B6B", "text": "FFFFFF", "sub": "FFD6D6", "dark": True},
    "Charcoal Clean":     {"bg": "2D2D2D", "accent": "00D4FF", "text": "FFFFFF", "sub": "B0B0B0", "dark": True},
    "Clean White":        {"bg": "FFFFFF", "accent": "2563EB", "text": "1E1E1E", "sub": "6B7280", "dark": False},
    "Warm Ivory":         {"bg": "FAFAF5", "accent": "B85042", "text": "1E1E1E", "sub": "6B6B6B", "dark": False},
    "Teal Professional":  {"bg": "028090", "accent": "02C39A", "text": "FFFFFF", "sub": "A8E6DF", "dark": True},
}

THEME_COLORS = {
    "Midnight Executive": "#1E2761",
    "Ocean Depth":        "#065A82",
    "Forest Pro":         "#1B4332",
    "Cherry Bold":        "#990011",
    "Charcoal Clean":     "#2D2D2D",
    "Clean White":        "#F0F0F0",
    "Warm Ivory":         "#FAFAF5",
    "Teal Professional":  "#028090",
}

# ── Hero ──────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
  <h1>📄 → 📊 PDF to PowerPoint</h1>
  <p>Upload any PDF · AI extracts real content · Generates a beautiful professional presentation</p>
</div>
""", unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 🔑 Anthropic API Key")
    api_key = st.text_input("", type="password", placeholder="sk-ant-...", label_visibility="collapsed")
    st.caption("Get your key at [console.anthropic.com](https://console.anthropic.com)")
    st.markdown("---")

    st.markdown("### 🎨 Presentation Theme")
    selected_theme = st.session_state.get("theme", "Midnight Executive")
    for name, color in THEME_COLORS.items():
        active = "active" if selected_theme == name else ""
        if st.button(f"  {name}", key=f"theme_{name}"):
            st.session_state["theme"] = name
            selected_theme = name

    st.markdown("---")
    st.markdown("### ⚙️ Settings")
    num_slides = st.slider("Number of slides", 6, 20, 10)
    pres_style = st.selectbox("Presentation style", [
        "Executive Summary", "Detailed Report",
        "Academic / Research", "Business Pitch", "Training / Workshop"
    ])
    st.markdown("---")
    st.markdown("**How it works**")
    for i, step in enumerate(["Upload your PDF","AI reads every page","Content structured into slides","Beautiful PPTX downloaded"], 1):
        st.markdown(f'<div style="font-size:12px;color:#666;padding:2px 0">{i}. {step}</div>', unsafe_allow_html=True)

# ── Main columns ──────────────────────────────────────────────
col1, col2 = st.columns([1.2, 1])

with col1:
    st.markdown("### 📤 Upload PDF")
    uploaded = st.file_uploader("", type=["pdf"], label_visibility="collapsed")

    if uploaded:
        size_kb = len(uploaded.getvalue()) / 1024
        st.markdown(f"""
        <div class="step-card">
          <div class="step-num">✓</div>
          <div class="step-title">{uploaded.name}</div>
          <div class="step-desc">{size_kb:.1f} KB · Ready to convert</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("### 📋 What to include")
    incl_charts = st.checkbox("Auto-detect data for charts", value=True)
    incl_summary = st.checkbox("Executive summary slide", value=True)
    incl_conclusion = st.checkbox("Conclusion / Next steps slide", value=True)
    custom_focus = st.text_input("Focus on specific topic (optional)", placeholder="e.g. financial data, key findings...")

with col2:
    st.markdown("### 📊 Preview will appear here")
    preview_placeholder = st.empty()
    preview_placeholder.markdown("""
    <div style="background:#161616;border:1px dashed #333;border-radius:12px;
                padding:3rem 2rem;text-align:center;color:#444;font-size:.9rem">
        <div style="font-size:3rem;margin-bottom:.8rem">📊</div>
        Upload a PDF and click Generate<br>to preview your slides here
    </div>
    """, unsafe_allow_html=True)

# ── Generate button ───────────────────────────────────────────
st.markdown("---")
gen_col1, gen_col2, gen_col3 = st.columns([1,2,1])
with gen_col2:
    generate = st.button("✨ Generate PowerPoint", use_container_width=True, type="primary")

if generate:
    if not api_key:
        st.error("Please enter your Anthropic API key in the sidebar.")
        st.stop()
    if not uploaded:
        st.error("Please upload a PDF file first.")
        st.stop()

    theme = THEMES.get(selected_theme, THEMES["Midnight Executive"])

    # ── Progress UI ────────────────────────────────────────────
    status_box   = st.empty()
    progress_box = st.empty()

    def show_progress(msg, pct):
        status_box.markdown(f'<div style="text-align:center;font-size:.9rem;color:#7ab3d4;margin:.5rem 0">{msg}</div>', unsafe_allow_html=True)
        progress_box.markdown(f'<div class="progress-bar"><div class="progress-fill" style="width:{pct}%"></div></div>', unsafe_allow_html=True)

    try:
        # ── Step 1: Read PDF ───────────────────────────────────
        show_progress("📖 Reading PDF content…", 10)
        pdf_bytes  = uploaded.getvalue()
        pdf_b64    = base64.standard_b64encode(pdf_bytes).decode("utf-8")
        client     = anthropic.Anthropic(api_key=api_key)

        # ── Step 2: Extract content with Claude ────────────────
        show_progress("🧠 AI analyzing document…", 25)

        focus_instruction = f"Pay special attention to: {custom_focus}." if custom_focus else ""
        chart_instruction = "Also identify any numerical data that could become charts (tables, statistics, percentages, comparisons)." if incl_charts else ""

        extract_prompt = f"""You are an expert presentation designer. Analyze this PDF document thoroughly and extract ALL real content.

Create a structured JSON plan for a {num_slides}-slide {pres_style} presentation.

Instructions:
- Extract REAL data, facts, statistics, quotes, and findings from the document
- Do NOT invent or hallucinate any content — only use what is in the PDF
- Make each slide informative and content-rich
- {focus_instruction}
- {chart_instruction}
- {"Include a slide 1 executive summary" if incl_summary else ""}
- {"Include a final conclusion/next-steps slide" if incl_conclusion else ""}

Return ONLY valid JSON (no markdown, no explanation) in this exact format:
{{
  "title": "Main presentation title",
  "subtitle": "Subtitle or document description",
  "author": "Author if found in document",
  "slides": [
    {{
      "slide_num": 1,
      "type": "title",
      "title": "Slide title",
      "subtitle": "Subtitle",
      "body": "Optional body text"
    }},
    {{
      "slide_num": 2,
      "type": "bullets",
      "title": "Slide title",
      "bullets": ["Point 1 with real data", "Point 2", "Point 3", "Point 4"],
      "speaker_note": "Additional context"
    }},
    {{
      "slide_num": 3,
      "type": "chart",
      "title": "Slide title",
      "chart_type": "bar",
      "chart_labels": ["Label1", "Label2", "Label3"],
      "chart_values": [100, 200, 150],
      "chart_title": "Chart title",
      "body": "Context about this data"
    }},
    {{
      "slide_num": 4,
      "type": "two_col",
      "title": "Slide title",
      "left_title": "Left column heading",
      "left_points": ["Point 1", "Point 2", "Point 3"],
      "right_title": "Right column heading",
      "right_points": ["Point A", "Point B", "Point C"]
    }},
    {{
      "slide_num": 5,
      "type": "stat_callout",
      "title": "Slide title",
      "stats": [
        {{"value": "87%", "label": "Customer Satisfaction"}},
        {{"value": "$2.4M", "label": "Revenue Growth"}},
        {{"value": "3x", "label": "Market Expansion"}}
      ],
      "body": "Context text"
    }}
  ]
}}

Slide types available: title, bullets, two_col, chart, stat_callout, quote, timeline, conclusion
Use a variety of types. Make the content SPECIFIC and DATA-RICH from the actual PDF."""

        response = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=4000,
            messages=[{
                "role": "user",
                "content": [
                    {
                        "type": "document",
                        "source": {
                            "type": "base64",
                            "media_type": "application/pdf",
                            "data": pdf_b64
                        }
                    },
                    {"type": "text", "text": extract_prompt}
                ]
            }]
        )

        raw = response.content[0].text.strip()
        # Clean any markdown fences
        raw = re.sub(r"^```(?:json)?", "", raw).strip()
        raw = re.sub(r"```$", "", raw).strip()
        plan = json.loads(raw)

        show_progress("✅ Content extracted — building slides…", 50)

        # ── Show preview ───────────────────────────────────────
        preview_html = ""
        for s in plan.get("slides", [])[:6]:
            bullets_html = ""
            if s.get("bullets"):
                bullets_html = "".join(f"· {b}<br>" for b in s["bullets"][:3])
            elif s.get("stats"):
                bullets_html = " &nbsp;|&nbsp; ".join(f"{st['value']} {st['label']}" for st in s["stats"][:3])
            elif s.get("left_points"):
                bullets_html = "".join(f"· {b}<br>" for b in s.get("left_points", [])[:2])

            preview_html += f"""
            <div class="slide-preview">
              <div class="slide-num">Slide {s.get('slide_num','')} · {s.get('type','').upper()}</div>
              <div class="slide-title-prev">{s.get('title','')}</div>
              <div class="slide-bullets">{bullets_html}</div>
            </div>"""

        preview_placeholder.markdown(preview_html, unsafe_allow_html=True)

        # ── Step 3: Build PPTX with pptxgenjs ─────────────────
        show_progress("🎨 Designing slides…", 65)

        # Install pptxgenjs if needed
        subprocess.run(["npm", "install", "-g", "pptxgenjs"], capture_output=True)

        # Build JS
        slides_js = []
        bg    = theme["bg"]
        acc   = theme["accent"]
        txt   = theme["text"]
        sub   = theme["sub"]
        is_dark = theme["dark"]

        # Helper colors
        card_bg    = "1E2A3A" if is_dark else "F0F4F8"
        card_line  = acc
        title_color = txt
        body_color  = sub

        for s in plan.get("slides", []):
            stype = s.get("type", "bullets")
            stitle = s.get("title", "").replace('"', '\\"').replace("'", "\\'")
            js = ""

            # ── Title slide ────────────────────────────────────
            if stype == "title":
                subtitle = s.get("subtitle", "").replace('"', '\\"')
                author   = plan.get("author", "").replace('"', '\\"')
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  // Accent bar left
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 0.18, h: 5.625, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  // Big title
                  sl.addText("{stitle}", {{
                    x: 0.5, y: 1.4, w: 9, h: 1.8,
                    fontSize: 40, bold: true, color: "{txt}", fontFace: "Georgia",
                    valign: "middle"
                  }});
                  sl.addText("{subtitle}", {{
                    x: 0.5, y: 3.3, w: 9, h: 0.8,
                    fontSize: 18, color: "{sub}", fontFace: "Calibri", valign: "top"
                  }});
                  sl.addText("{author}", {{
                    x: 0.5, y: 4.8, w: 9, h: 0.5,
                    fontSize: 12, color: "{sub}", fontFace: "Calibri", italic: true
                  }});
                  // Bottom accent
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.5, y: 5.2, w: 2, h: 0.04, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                }}"""

            # ── Bullets slide ──────────────────────────────────
            elif stype == "bullets":
                bullets = s.get("bullets", [])
                bullet_items = ", ".join(f'{{ text: "{b.replace(chr(34), chr(39))}", options: {{ bullet: true, breakLine: true, fontSize: 15, color: "{body_color}", paraSpaceAfter: 6 }} }}' for b in bullets)
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  // Top accent
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  // Title bg card
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.4, y: 0.25, w: 9.2, h: 0.9, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 0 }} }});
                  sl.addText("{stitle}", {{
                    x: 0.6, y: 0.28, w: 8.8, h: 0.84,
                    fontSize: 24, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle", margin: 0
                  }});
                  // Bullets
                  sl.addText([{bullet_items}], {{
                    x: 0.6, y: 1.35, w: 8.8, h: 4.0,
                    fontFace: "Calibri", valign: "top"
                  }});
                  // Slide num
                  sl.addText("{s.get('slide_num','')}", {{ x: 9.2, y: 5.2, w: 0.5, h: 0.3, fontSize: 10, color: "{sub}", align: "right" }});
                }}"""

            # ── Two column ─────────────────────────────────────
            elif stype == "two_col":
                left_title  = s.get("left_title", "").replace('"', "'")
                right_title = s.get("right_title", "").replace('"', "'")
                lp = s.get("left_points", [])
                rp = s.get("right_points", [])
                left_items  = ", ".join(f'{{ text: "{b.replace(chr(34), chr(39))}", options: {{ bullet: true, breakLine: true, fontSize: 14, color: "{body_color}", paraSpaceAfter: 5 }} }}' for b in lp)
                right_items = ", ".join(f'{{ text: "{b.replace(chr(34), chr(39))}", options: {{ bullet: true, breakLine: true, fontSize: 14, color: "{body_color}", paraSpaceAfter: 5 }} }}' for b in rp)
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{stitle}", {{
                    x: 0.4, y: 0.2, w: 9.2, h: 0.7,
                    fontSize: 26, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle"
                  }});
                  // Left card
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.3, y: 1.1, w: 4.5, h: 4.1, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 1 }} }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.3, y: 1.1, w: 4.5, h: 0.5, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{left_title}", {{ x: 0.4, y: 1.12, w: 4.3, h: 0.46, fontSize: 14, bold: true, color: "FFFFFF", fontFace: "Calibri", valign: "middle", margin: 0 }});
                  sl.addText([{left_items}], {{ x: 0.4, y: 1.7, w: 4.3, h: 3.4, fontFace: "Calibri", valign: "top" }});
                  // Right card
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 5.2, y: 1.1, w: 4.5, h: 4.1, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 1 }} }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 5.2, y: 1.1, w: 4.5, h: 0.5, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{right_title}", {{ x: 5.3, y: 1.12, w: 4.3, h: 0.46, fontSize: 14, bold: true, color: "FFFFFF", fontFace: "Calibri", valign: "middle", margin: 0 }});
                  sl.addText([{right_items}], {{ x: 5.3, y: 1.7, w: 4.3, h: 3.4, fontFace: "Calibri", valign: "top" }});
                }}"""

            # ── Chart slide ────────────────────────────────────
            elif stype == "chart":
                labels  = s.get("chart_labels", ["A","B","C"])
                values  = s.get("chart_values", [1,2,3])
                ctitle  = s.get("chart_title", stitle).replace('"', "'")
                ctype   = s.get("chart_type", "bar").lower()
                body    = s.get("body", "").replace('"', "'")
                chart_t = "pres.charts.BAR" if ctype in ("bar","column") else ("pres.charts.LINE" if ctype=="line" else ("pres.charts.PIE" if ctype=="pie" else "pres.charts.BAR"))
                labels_js = json.dumps(labels)
                values_js = json.dumps(values)
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{stitle}", {{
                    x: 0.4, y: 0.2, w: 9.2, h: 0.7,
                    fontSize: 26, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle"
                  }});
                  sl.addChart({chart_t}, [{{
                    name: "{ctitle}",
                    labels: {labels_js},
                    values: {values_js}
                  }}], {{
                    x: 0.4, y: 1.0, w: 9.2, h: 3.9,
                    barDir: "col",
                    chartColors: ["{acc}", "3498DB", "2ECC71", "E74C3C", "9B59B6"],
                    chartArea: {{ fill: {{ color: "{card_bg}" }} }},
                    catAxisLabelColor: "{sub}",
                    valAxisLabelColor: "{sub}",
                    valGridLine: {{ color: "333333", size: 0.5 }},
                    catGridLine: {{ style: "none" }},
                    showValue: true,
                    dataLabelColor: "{txt}",
                    showLegend: false,
                  }});
                  sl.addText("{body}", {{
                    x: 0.4, y: 5.0, w: 9.2, h: 0.45,
                    fontSize: 11, color: "{sub}", fontFace: "Calibri", italic: true
                  }});
                }}"""

            # ── Stat callout ───────────────────────────────────
            elif stype == "stat_callout":
                stats = s.get("stats", [])
                body  = s.get("body", "").replace('"', "'")
                stat_js = ""
                positions = [0.3, 3.5, 6.7]
                for i, stat in enumerate(stats[:3]):
                    xp  = positions[i]
                    val = stat.get("value","").replace('"', "'")
                    lbl = stat.get("label","").replace('"', "'")
                    stat_js += f"""
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: {xp}, y: 1.2, w: 3.0, h: 2.8, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 1 }} }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: {xp}, y: 1.2, w: 3.0, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{val}", {{ x: {xp+0.1}, y: 1.6, w: 2.8, h: 1.2, fontSize: 44, bold: true, color: "{acc}", fontFace: "Georgia", align: "center", valign: "middle" }});
                  sl.addText("{lbl}", {{ x: {xp+0.1}, y: 2.8, w: 2.8, h: 0.8, fontSize: 13, color: "{body_color}", fontFace: "Calibri", align: "center", valign: "middle" }});"""
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{stitle}", {{
                    x: 0.4, y: 0.2, w: 9.2, h: 0.7,
                    fontSize: 26, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle"
                  }});
                  {stat_js}
                  sl.addText("{body}", {{
                    x: 0.4, y: 4.2, w: 9.2, h: 1.0,
                    fontSize: 13, color: "{sub}", fontFace: "Calibri", valign: "top"
                  }});
                }}"""

            # ── Quote slide ────────────────────────────────────
            elif stype == "quote":
                quote  = s.get("body", s.get("quote", "")).replace('"', "'")
                author = s.get("author", "").replace('"', "'")
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 0.18, h: 5.625, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("\\u201C", {{ x: 0.5, y: 0.5, w: 2, h: 1.5, fontSize: 96, color: "{acc}", fontFace: "Georgia", bold: true }});
                  sl.addText("{quote}", {{
                    x: 0.8, y: 1.2, w: 8.5, h: 2.8,
                    fontSize: 22, color: "{txt}", fontFace: "Georgia", italic: true, valign: "middle"
                  }});
                  sl.addText("— {author}", {{
                    x: 0.8, y: 4.3, w: 8.5, h: 0.6,
                    fontSize: 15, color: "{sub}", fontFace: "Calibri"
                  }});
                }}"""

            # ── Conclusion slide ───────────────────────────────
            elif stype == "conclusion":
                bullets = s.get("bullets", [])
                body    = s.get("body", "").replace('"', "'")
                bullet_items = ", ".join(f'{{ text: "{b.replace(chr(34), chr(39))}", options: {{ bullet: true, breakLine: true, fontSize: 15, color: "{body_color}", paraSpaceAfter: 8 }} }}' for b in bullets)
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 5.5, w: 10, h: 0.125, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addText("{stitle}", {{
                    x: 0.4, y: 0.2, w: 9.2, h: 0.85,
                    fontSize: 28, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle"
                  }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.4, y: 1.15, w: 9.2, h: 3.8, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 1 }} }});
                  sl.addText([{bullet_items}], {{
                    x: 0.7, y: 1.3, w: 8.7, h: 3.5, fontFace: "Calibri", valign: "top"
                  }});
                }}"""

            # ── Default fallback = bullets ─────────────────────
            else:
                bullets = s.get("bullets", [s.get("body", "")])
                bullet_items = ", ".join(f'{{ text: "{b.replace(chr(34), chr(39))}", options: {{ bullet: true, breakLine: true, fontSize: 15, color: "{body_color}", paraSpaceAfter: 6 }} }}' for b in bullets if b)
                js = f"""
                {{
                  let sl = pres.addSlide();
                  sl.background = {{ color: "{bg}" }};
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0, y: 0, w: 10, h: 0.12, fill: {{ color: "{acc}" }}, line: {{ color: "{acc}" }} }});
                  sl.addShape(pres.shapes.RECTANGLE, {{ x: 0.4, y: 0.25, w: 9.2, h: 0.9, fill: {{ color: "{card_bg}" }}, line: {{ color: "{acc}", pt: 0 }} }});
                  sl.addText("{stitle}", {{
                    x: 0.6, y: 0.28, w: 8.8, h: 0.84,
                    fontSize: 24, bold: true, color: "{title_color}", fontFace: "Georgia", valign: "middle", margin: 0
                  }});
                  sl.addText([{bullet_items}], {{
                    x: 0.6, y: 1.35, w: 8.8, h: 4.0, fontFace: "Calibri", valign: "top"
                  }});
                }}"""

            if js:
                slides_js.append(js)

        pptx_title = plan.get("title", uploaded.name).replace('"', "'")
        full_js = f"""
const pptxgen = require("pptxgenjs");
let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "{pptx_title}";
pres.author = "{plan.get('author', 'AI Generated')}";

{''.join(slides_js)}

pres.writeFile({{ fileName: "/tmp/output.pptx" }}).then(() => {{
  console.log("DONE");
}}).catch(e => {{ console.error("ERROR:", e); process.exit(1); }});
"""

        # ── Write and run JS ───────────────────────────────────
        show_progress("⚙️ Generating PPTX file…", 80)

        js_path = "/tmp/make_pptx.js"
        with open(js_path, "w") as f:
            f.write(full_js)

        result = subprocess.run(["node", js_path], capture_output=True, text=True, timeout=60)

        if result.returncode != 0:
            st.error(f"PPTX generation error: {result.stderr[:500]}")
            st.code(result.stdout[:500])
            st.stop()

        show_progress("✅ Done! Preparing download…", 100)

        # ── Read and offer download ────────────────────────────
        with open("/tmp/output.pptx", "rb") as f:
            pptx_bytes = f.read()

        status_box.empty()
        progress_box.empty()

        # Success message
        st.markdown(f"""
        <div class="success-box">
          <div class="success-icon">🎉</div>
          <div class="success-title">Presentation Ready!</div>
          <div class="success-sub">
            {len(plan.get('slides',[]))} slides · {selected_theme} theme ·
            {len(pptx_bytes)//1024} KB
          </div>
        </div>
        """, unsafe_allow_html=True)

        safe_name = re.sub(r"[^a-zA-Z0-9_\- ]", "", plan.get("title", "presentation"))[:40].strip().replace(" ", "_")
        st.download_button(
            label="⬇️ Download PowerPoint (.pptx)",
            data=pptx_bytes,
            file_name=f"{safe_name}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )

        # Full slide summary
        with st.expander("📋 View all slide content", expanded=False):
            for s in plan.get("slides", []):
                st.markdown(f"**Slide {s.get('slide_num')} — {s.get('title')}** `{s.get('type')}`")
                if s.get("bullets"):
                    for b in s["bullets"]:
                        st.markdown(f"  - {b}")
                if s.get("stats"):
                    for st_item in s["stats"]:
                        st.markdown(f"  - **{st_item['value']}** — {st_item['label']}")
                if s.get("body"):
                    st.markdown(f"  *{s['body']}*")
                st.markdown("---")

    except json.JSONDecodeError as e:
        st.error(f"Could not parse AI response as JSON. Error: {e}")
        with st.expander("Raw AI response"):
            st.code(raw[:2000])
    except anthropic.AuthenticationError:
        st.error("Invalid API key. Please check your Anthropic API key.")
    except anthropic.RateLimitError:
        st.error("Rate limit reached. Please wait a moment and try again.")
    except subprocess.TimeoutExpired:
        st.error("PPTX generation timed out. Try with fewer slides.")
    except FileNotFoundError:
        st.error("Node.js not found. Please ensure Node.js is installed on the server.")
    except Exception as e:
        st.error(f"Unexpected error: {str(e)}")
        import traceback
        st.code(traceback.format_exc())
