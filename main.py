import streamlit as st
import json
import io
import os
import google.generativeai as genai
from json_repair import repair_json
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from dotenv import load_dotenv

load_dotenv()

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="CV Generator — ATS Otimizado",
    page_icon="📄",
    layout="centered",
)

st.markdown("""
<style>
    .main { max-width: 780px; margin: 0 auto; }
    h1 { font-size: 1.8rem !important; }
    .stTextArea textarea { font-size: 0.85rem; }
    .tip { background:#f0f4ff; border-left:3px solid #4a6cf7;
           padding:0.6rem 1rem; border-radius:4px; font-size:0.85rem; margin-bottom:1rem; }
</style>
""", unsafe_allow_html=True)

st.title("📄 CV Generator — ATS Otimizado")
st.markdown("Cole seu perfil do LinkedIn e informe o cargo desejado. O app gera um `.docx` otimizado para sistemas de triagem de recrutadores (ATS).")

# ─────────────────────────────────────────────
# INPUTS
# ─────────────────────────────────────────────
st.markdown('<div class="tip">💡 <b>Como copiar seu perfil do LinkedIn:</b> Abra seu perfil no navegador → pressione <b>Ctrl+A</b> → <b>Ctrl+C</b> → cole aqui abaixo.</div>', unsafe_allow_html=True)

linkedin_text = st.text_area(
    "Cole aqui o conteúdo do seu perfil do LinkedIn (Ctrl+A → Ctrl+C → Ctrl+V)",
    height=280,
    placeholder="Cole todo o texto copiado do seu perfil LinkedIn aqui...",
)

target_role = st.text_input(
    "Para qual cargo ou tipo de cargo você quer se candidatar?",
    placeholder="Ex: Engenheiro de Software Backend, Analista de Dados Sênior, Product Manager...",
)

col1, col2 = st.columns([2, 1])
with col1:
    language = st.selectbox("Idioma do CV", ["Português (BR)", "English", "Español"])
with col2:
    include_photo_placeholder = st.checkbox("Incluir espaço para foto", value=False)

generate_btn = st.button("🚀 Gerar CV", type="primary", use_container_width=True)

# ─────────────────────────────────────────────
# CLAUDE EXTRACTION + OPTIMIZATION
# ─────────────────────────────────────────────

SYSTEM_PROMPT = """Você é um especialista em recrutamento, RH e otimização de currículos para sistemas ATS (Applicant Tracking Systems).
Sua tarefa é analisar o perfil do LinkedIn fornecido pelo usuário, extrair todas as informações relevantes,
e gerar um currículo estruturado, otimizado para o cargo-alvo, com palavras-chave estratégicas.

REGRAS OBRIGATÓRIAS:
- Retorne APENAS um JSON válido, sem nenhum texto antes ou depois.
- Não invente informações que não estejam no perfil. Se algo não existir, use string vazia ou lista vazia.
- O resumo profissional deve ser denso em palavras-chave relevantes ao cargo-alvo.
- As experiências devem ter bullets de conquistas com métricas sempre que possível.
- As habilidades devem priorizar as mais relevantes para o cargo-alvo.
- Adicione na seção de keywords somente termos que fazem sentido para o cargo e o perfil.
"""

def build_user_prompt(linkedin_text: str, target_role: str, language: str) -> str:
    return f"""PERFIL LINKEDIN:
{linkedin_text}

CARGO-ALVO: {target_role}
IDIOMA DO CV: {language}

Extraia e otimize as informações e retorne um JSON com EXATAMENTE esta estrutura:

{{
  "nome": "Nome Completo",
  "titulo_profissional": "Título otimizado para o cargo-alvo",
  "email": "email@exemplo.com",
  "telefone": "+55 11 99999-9999",
  "linkedin": "linkedin.com/in/perfil",
  "localizacao": "Cidade, Estado, País",
  "site_portfolio": "",
  "resumo_profissional": "Resumo de 3-5 linhas denso em keywords, escrito na primeira pessoa, focado no cargo-alvo. Inclua anos de experiência, principais competências e valor que entrega.",
  "competencias_tecnicas": [
    "Tecnologia / Ferramenta / Skill 1",
    "Tecnologia / Ferramenta / Skill 2"
  ],
  "competencias_comportamentais": [
    "Soft skill 1",
    "Soft skill 2"
  ],
  "experiencias": [
    {{
      "cargo": "Cargo",
      "empresa": "Empresa",
      "periodo": "Jan 2020 – Dez 2022",
      "localizacao": "São Paulo, SP",
      "tipo": "CLT / PJ / Freelance / Estágio",
      "descricao": "Uma frase descrevendo o contexto do papel.",
      "conquistas": [
        "Conquista 1 com métrica se disponível (ex: Reduzi tempo de deploy em 40%)",
        "Conquista 2",
        "Conquista 3"
      ]
    }}
  ],
  "educacao": [
    {{
      "grau": "Bacharelado / MBA / Especialização / etc.",
      "curso": "Nome do curso",
      "instituicao": "Nome da instituição",
      "periodo": "2015 – 2019",
      "descricao": ""
    }}
  ],
  "certificacoes": [
    {{
      "nome": "Nome da certificação",
      "emissor": "Empresa emissora",
      "ano": "2023"
    }}
  ],
  "idiomas": [
    {{
      "idioma": "Inglês",
      "nivel": "Avançado / Fluente / Nativo / Intermediário / Básico"
    }}
  ],
  "projetos": [
    {{
      "nome": "Nome do projeto",
      "descricao": "Uma linha descrevendo o projeto e tecnologias usadas.",
      "link": ""
    }}
  ],
  "keywords_ats": [
    "keyword1", "keyword2", "keyword3", "keyword4", "keyword5",
    "keyword6", "keyword7", "keyword8", "keyword9", "keyword10"
  ]
}}

Gere o JSON completo agora:"""


def extract_cv_data(linkedin_text: str, target_role: str, language: str) -> dict:
    genai.configure(api_key=os.getenv("GEM_API_KEY"))
    model = genai.GenerativeModel(
        model_name="gemini-2.5-flash",
        system_instruction=SYSTEM_PROMPT,
    )

    response = model.generate_content(
        build_user_prompt(linkedin_text, target_role, language),
        generation_config=genai.types.GenerationConfig(
            temperature=0.3,
            max_output_tokens=8192,
            response_mime_type="application/json",
        ),
    )

    raw = response.text.strip()

    # Strip markdown fences if model ignored response_mime_type
    if raw.startswith("```"):
        parts = raw.split("```")
        raw = parts[1] if len(parts) > 1 else raw
        if raw.startswith("json"):
            raw = raw[4:]
    raw = raw.strip().rstrip("```").strip()

    # Find outermost JSON object in case there's surrounding text
    start = raw.find("{")
    end = raw.rfind("}") + 1
    if start != -1 and end > start:
        raw = raw[start:end]

    # Try strict parse first, fall back to repair
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        repaired = repair_json(raw, return_objects=True)
        if isinstance(repaired, dict):
            return repaired
        raise


# ─────────────────────────────────────────────
# DOCX BUILDER
# ─────────────────────────────────────────────

def add_horizontal_rule(doc: Document):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "4A6CF7")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def set_font(run, name="Calibri", size=11, bold=False, italic=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_section_title(doc: Document, title: str):
    add_horizontal_rule(doc)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(title.upper())
    set_font(run, size=11, bold=True, color=(74, 108, 247))


def add_bullet(doc: Document, text: str, level: int = 0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.left_indent = Inches(0.2 + 0.2 * level)
    run = p.add_run(text)
    set_font(run, size=10)


def build_docx(data: dict, target_role: str, include_photo: bool = False) -> bytes:
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    # ── HEADER ──────────────────────────────────
    nome_p = doc.add_paragraph()
    nome_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    nome_p.paragraph_format.space_after = Pt(2)
    nome_run = nome_p.add_run(data.get("nome", ""))
    set_font(nome_run, size=22, bold=True, color=(30, 30, 30))

    titulo_p = doc.add_paragraph()
    titulo_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo_p.paragraph_format.space_after = Pt(4)
    titulo_run = titulo_p.add_run(data.get("titulo_profissional", target_role))
    set_font(titulo_run, size=12, italic=True, color=(74, 108, 247))

    # Contact line
    contact_parts = []
    if data.get("email"):
        contact_parts.append(data["email"])
    if data.get("telefone"):
        contact_parts.append(data["telefone"])
    if data.get("linkedin"):
        contact_parts.append(data["linkedin"])
    if data.get("localizacao"):
        contact_parts.append(data["localizacao"])
    if data.get("site_portfolio"):
        contact_parts.append(data["site_portfolio"])

    if contact_parts:
        contact_p = doc.add_paragraph()
        contact_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        contact_p.paragraph_format.space_after = Pt(6)
        contact_run = contact_p.add_run("  |  ".join(contact_parts))
        set_font(contact_run, size=9, color=(80, 80, 80))

    # ── RESUMO PROFISSIONAL ──────────────────────
    if data.get("resumo_profissional"):
        add_section_title(doc, "Resumo Profissional")
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(data["resumo_profissional"])
        set_font(run, size=10)

    # ── COMPETÊNCIAS ────────────────────────────
    tecnicas = data.get("competencias_tecnicas", [])
    comportamentais = data.get("competencias_comportamentais", [])
    if tecnicas or comportamentais:
        add_section_title(doc, "Competências")
        if tecnicas:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            label = p.add_run("Técnicas: ")
            set_font(label, size=10, bold=True)
            skills_run = p.add_run(" • ".join(tecnicas))
            set_font(skills_run, size=10)
        if comportamentais:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            label = p.add_run("Comportamentais: ")
            set_font(label, size=10, bold=True)
            soft_run = p.add_run(" • ".join(comportamentais))
            set_font(soft_run, size=10)

    # ── EXPERIÊNCIA PROFISSIONAL ─────────────────
    experiencias = data.get("experiencias", [])
    if experiencias:
        add_section_title(doc, "Experiência Profissional")
        for exp in experiencias:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(1)

            cargo_run = p.add_run(exp.get("cargo", ""))
            set_font(cargo_run, size=11, bold=True)

            empresa_parts = []
            if exp.get("empresa"):
                empresa_parts.append(exp["empresa"])
            if exp.get("localizacao"):
                empresa_parts.append(exp["localizacao"])
            if exp.get("tipo"):
                empresa_parts.append(exp["tipo"])

            if empresa_parts:
                empresa_run = p.add_run("  —  " + " · ".join(empresa_parts))
                set_font(empresa_run, size=10, color=(80, 80, 80))

            if exp.get("periodo"):
                periodo_p = doc.add_paragraph()
                periodo_p.paragraph_format.space_after = Pt(1)
                periodo_run = periodo_p.add_run(exp["periodo"])
                set_font(periodo_run, size=9, italic=True, color=(120, 120, 120))

            if exp.get("descricao"):
                desc_p = doc.add_paragraph()
                desc_p.paragraph_format.space_after = Pt(1)
                desc_run = desc_p.add_run(exp["descricao"])
                set_font(desc_run, size=10)

            for conquista in exp.get("conquistas", []):
                if conquista.strip():
                    add_bullet(doc, conquista)

    # ── EDUCAÇÃO ────────────────────────────────
    educacao = data.get("educacao", [])
    if educacao:
        add_section_title(doc, "Formação Acadêmica")
        for edu in educacao:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(1)

            curso_run = p.add_run(edu.get("curso", ""))
            set_font(curso_run, size=11, bold=True)

            inst_parts = []
            if edu.get("grau"):
                inst_parts.append(edu["grau"])
            if edu.get("instituicao"):
                inst_parts.append(edu["instituicao"])
            if inst_parts:
                inst_run = p.add_run("  —  " + " · ".join(inst_parts))
                set_font(inst_run, size=10, color=(80, 80, 80))

            if edu.get("periodo"):
                per_p = doc.add_paragraph()
                per_p.paragraph_format.space_after = Pt(1)
                per_run = per_p.add_run(edu["periodo"])
                set_font(per_run, size=9, italic=True, color=(120, 120, 120))

            if edu.get("descricao"):
                desc_p = doc.add_paragraph()
                desc_run = desc_p.add_run(edu["descricao"])
                set_font(desc_run, size=10)

    # ── CERTIFICAÇÕES ───────────────────────────
    certs = data.get("certificacoes", [])
    if certs:
        add_section_title(doc, "Certificações")
        for cert in certs:
            parts = [cert.get("nome", "")]
            if cert.get("emissor"):
                parts.append(cert["emissor"])
            if cert.get("ano"):
                parts.append(cert["ano"])
            add_bullet(doc, " · ".join(p for p in parts if p))

    # ── PROJETOS ────────────────────────────────
    projetos = data.get("projetos", [])
    if projetos:
        add_section_title(doc, "Projetos")
        for proj in projetos:
            if proj.get("nome"):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(4)
                p.paragraph_format.space_after = Pt(1)
                nome_r = p.add_run(proj["nome"])
                set_font(nome_r, size=10, bold=True)
                if proj.get("link"):
                    link_r = p.add_run("  " + proj["link"])
                    set_font(link_r, size=9, color=(74, 108, 247))
                if proj.get("descricao"):
                    desc_p = doc.add_paragraph()
                    desc_p.paragraph_format.space_after = Pt(1)
                    desc_r = desc_p.add_run(proj["descricao"])
                    set_font(desc_r, size=10)

    # ── IDIOMAS ─────────────────────────────────
    idiomas = data.get("idiomas", [])
    if idiomas:
        add_section_title(doc, "Idiomas")
        for idioma in idiomas:
            text = idioma.get("idioma", "")
            if idioma.get("nivel"):
                text += f" — {idioma['nivel']}"
            add_bullet(doc, text)

    # ── KEYWORDS ATS (fonte branca — invisível para humanos, lida por ATS) ──
    keywords = data.get("keywords_ats", [])
    if keywords:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(0)
        kw_run = p.add_run(" ".join(keywords))
        set_font(kw_run, size=1, color=(255, 255, 255))

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────
# MAIN LOGIC
# ─────────────────────────────────────────────

if generate_btn:
    if not linkedin_text.strip():
        st.error("Por favor, cole o conteúdo do seu perfil LinkedIn.")
    elif not target_role.strip():
        st.error("Por favor, informe o cargo desejado.")
    else:
        with st.spinner("Analisando seu perfil e otimizando o CV para ATS... (pode levar alguns segundos)"):
            try:
                cv_data = extract_cv_data(linkedin_text, target_role, language)
                docx_bytes = build_docx(cv_data, target_role, include_photo_placeholder)

                st.success("CV gerado com sucesso!")

                with st.expander("📋 Pré-visualização dos dados extraídos", expanded=False):
                    st.markdown(f"**Nome:** {cv_data.get('nome', '—')}")
                    st.markdown(f"**Título:** {cv_data.get('titulo_profissional', '—')}")
                    st.markdown(f"**Resumo:** {cv_data.get('resumo_profissional', '—')}")
                    st.markdown(f"**Competências técnicas:** {', '.join(cv_data.get('competencias_tecnicas', []))}")
                    st.markdown(f"**Experiências:** {len(cv_data.get('experiencias', []))} encontradas")
                    st.markdown(f"**Keywords ATS:** {', '.join(cv_data.get('keywords_ats', []))}")

                nome_arquivo = cv_data.get("nome", "curriculo").replace(" ", "_").lower()
                cargo_arquivo = target_role.replace(" ", "_").lower()[:30]

                st.download_button(
                    label="⬇️ Baixar CV (.docx)",
                    data=docx_bytes,
                    file_name=f"cv_{nome_arquivo}_{cargo_arquivo}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    type="primary",
                )

            except json.JSONDecodeError as e:
                st.error(f"Erro ao processar resposta do modelo. Tente novamente. Detalhe: {e}")
            except Exception as e:
                st.error(f"Erro inesperado: {e}")
                raise
