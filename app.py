import base64
import datetime
import io
import json
import os
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

# 1. إعداد الصفحة باسم المشروع (بازل)
st.set_page_config(
    page_title="بازل | نظام الاستدلال السلوكي والتخطيط الإكلينيكي",
    page_icon="◈",
    layout="centered",
    initial_sidebar_state="collapsed",
)

def get_logo_base64():
  for fname in [
      "logo.png",
      "logo.jpg",
      "logo.jpeg",
      "Logo.png",
      "Logo.jpg",
      "c4bf9664.jpeg",
      "c4bf9664.jpg",
  ]:
    if os.path.exists(fname):
      with open(fname, "rb") as f:
        return base64.b64encode(f.read()).decode(), fname
  for f in os.listdir("."):
    if f.lower().endswith((".png", ".jpg", ".jpeg")):
      with open(f, "rb") as img_f:
        return base64.b64encode(img_f.read()).decode(), f
  return None, None

logo_b64, logo_filename = get_logo_base64()

# 2. نظام التصميم الدافئ الفاخر + فرض RTL الصارم على كافة الخيارات والقوائم المنسدلة
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');

@keyframes clinicalFadeIn {
    from { opacity: 0; transform: translateY(6px); }
    to { opacity: 1; transform: translateY(0); }
}

html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    background-color: #FAF8F5 !important;
    color: #222624 !important;
}

#MainMenu, footer, header {visibility: hidden;}

/* فرض الاتجاه اليميني الصارم على النصوص والعناوين */
label, p, h1, h2, h3, h4, h5, h6, .stMarkdown, [data-testid="stWidgetLabel"] {
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    color: #2C3E35 !important;
}

/* فرض الاتجاه اليميني الصارم على جميع القوائم المنسدلة والخيارات المنبثقة */
[data-baseweb="select"], [data-baseweb="select"] > div, [data-baseweb="popover"],
ul[role="listbox"], li[role="option"], [data-testid="stSelectbox"] div {
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
}
[data-baseweb="select"] > div {
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #DCD5C9 !important;
}
li[role="option"]:hover {
    background-color: #F3EFEA !important;
    color: #2C3E35 !important;
}

/* البطاقة الرئيسية للترويسة (Hero Card) */
.hero-section {
    text-align: center !important;
    padding: 26px 20px 22px 20px;
    background: linear-gradient(155deg, #2C3E35 0%, #3A5045 100%);
    border: 1px solid #486155;
    border-bottom: 4px solid #B85D3B;
    border-radius: 18px;
    box-shadow: 0 10px 26px rgba(44, 62, 53, 0.12);
    margin-bottom: 20px;
    animation: clinicalFadeIn 0.35s ease-out;
}
.hero-logo-box {
    display: inline-block;
    background-color: #FAF8F5;
    padding: 10px 20px;
    border-radius: 14px;
    border: 1.5px solid #B85D3B;
    margin-bottom: 14px;
    box-shadow: 0 4px 12px rgba(0, 0, 0, 0.14);
    transition: transform 0.25s ease;
}
.hero-logo-box:hover {
    transform: scale(1.02);
}
.hero-logo-box img {
    max-height: 85px;
    width: auto;
    display: block;
    margin: 0 auto;
}
.hero-badge {
    display: inline-block;
    background-color: rgba(250, 248, 245, 0.1);
    color: #F2D6C9;
    border: 1px solid rgba(242, 214, 201, 0.35);
    padding: 5px 16px;
    border-radius: 50px;
    font-size: 11.5px;
    font-weight: 600;
    margin-bottom: 10px;
    letter-spacing: 0.2px;
}
.hero-brand {
    font-size: 40px;
    font-weight: 800;
    color: #FAF8F5 !important;
    margin: 0;
    letter-spacing: -0.5px;
}
.hero-title {
    font-size: 19px;
    font-weight: 700;
    color: #E5ECE8 !important;
    margin: 6px 0 8px 0;
    line-height: 1.45;
}
.hero-desc {
    color: #B9C7C0 !important;
    font-size: 13px;
    margin: 0;
}

/* ضبط حقول الإدخال */
[data-baseweb="input"], [data-baseweb="base-input"] {
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #DCD5C9 !important;
    direction: LTR !important;
    transition: border-color 0.2s ease, box-shadow 0.2s ease !important;
}
[data-baseweb="input"] input {
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    font-weight: 700 !important;
    color: #2C3E35 !important;
    padding-right: 12px !important;
}
[data-baseweb="input"]:focus-within {
    border-color: #B85D3B !important;
    box-shadow: 0 0 0 2px rgba(184, 93, 59, 0.15) !important;
}

/* أزرار الوحدات الإكلينيكية */
div.stButton > button {
    width: 100%;
    border-radius: 12px !important;
    border: 1px solid #DCD5C9 !important;
    background-color: #FFFFFF !important;
    color: #2C3E35 !important;
    padding: 12px 6px !important;
    font-size: 13px !important;
    font-weight: 700 !important;
    transition: all 0.2s cubic-bezier(0.25, 0.8, 0.25, 1) !important;
    box-shadow: 0 2px 5px rgba(44, 62, 53, 0.03) !important;
    min-height: 64px !important;
    line-height: 1.45 !important;
}
div.stButton > button:hover {
    border-color: #B85D3B !important;
    background-color: #2C3E35 !important;
    color: #FAF8F5 !important;
    transform: translateY(-2px);
    box-shadow: 0 6px 14px rgba(44, 62, 53, 0.14) !important;
}
div.stButton > button:active {
    transform: translateY(0px) scale(0.985);
}

/* أزرار التحميل الرسمية */
div.stDownloadButton > button {
    background-color: #B85D3B !important;
    color: #FFFFFF !important;
    border: 1px solid #9E4B2D !important;
    border-radius: 12px !important;
    font-weight: 700 !important;
    font-size: 14px !important;
    padding: 13px 18px !important;
    transition: all 0.2s ease !important;
    box-shadow: 0 4px 12px rgba(184, 93, 59, 0.2) !important;
}
div.stDownloadButton > button:hover {
    background-color: #9E4B2D !important;
    border-color: #2C3E35 !important;
    transform: translateY(-1px);
}

/* بطاقات المؤشرات الإكلينيكية */
[data-testid="stMetric"] {
    background-color: #FFFFFF !important;
    border: 1px solid #E5DFD5 !important;
    border-right: 4px solid #B85D3B !important;
    padding: 14px 16px !important;
    border-radius: 12px !important;
    box-shadow: 0 2px 6px rgba(44, 62, 53, 0.03) !important;
    transition: transform 0.2s ease, box-shadow 0.2s ease !important;
    animation: clinicalFadeIn 0.3s ease-out;
}
[data-testid="stMetricLabel"] p {
    color: #5C6660 !important;
    font-size: 13px !important;
    font-weight: 700 !important;
}
[data-testid="stMetricValue"] {
    color: #2C3E35 !important;
    font-weight: 800 !important;
    font-size: 26px !important;
}

/* بطاقات الاستنتاج الإكلينيكي */
.clinical-card {
    background: #FFFFFF;
    border: 1px solid #DCD5C9;
    border-right: 4px solid #B85D3B;
    padding: 13px 15px;
    border-radius: 10px;
    margin-bottom: 9px;
    color: #222624;
    font-size: 14px;
    line-height: 1.6;
    animation: clinicalFadeIn 0.35s ease-out;
}

/* رؤوس مستويات شبكة المعالم (مطابقة لورقة التسجيل) */
.lvl-header-1 {
    background-color: #F4DFC8;
    color: #5C3A18;
    border: 1px solid #E2C3A3;
    padding: 8px 14px;
    border-radius: 10px;
    font-weight: 800;
    text-align: center;
    margin: 10px 0;
}
.lvl-header-2 {
    background-color: #DCE8D8;
    color: #25402B;
    border: 1px solid #B9D1B2;
    padding: 8px 14px;
    border-radius: 10px;
    font-weight: 800;
    text-align: center;
    margin: 10px 0;
}
.lvl-header-3 {
    background-color: #DCE4EE;
    color: #1E324A;
    border: 1px solid #B8C8DC;
    padding: 8px 14px;
    border-radius: 10px;
    font-weight: 800;
    text-align: center;
    margin: 10px 0;
}

/* التبويبات */
[data-baseweb="tab-list"] {
    direction: RTL !important;
    gap: 8px;
    border-bottom: 1px solid #DCD5C9 !important;
}
button[data-baseweb="tab"] {
    font-family: 'Cairo', sans-serif !important;
    font-weight: 700 !important;
    font-size: 13px !important;
    color: #6B7570 !important;
    background-color: transparent !important;
}
button[data-baseweb="tab"][aria-selected="true"] {
    color: #2C3E35 !important;
}
[data-baseweb="tab-highlight"] {
    background-color: #B85D3B !important;
    height: 3px !important;
}

[data-testid="stTable"] {
    direction: RTL !important;
    background-color: #FFFFFF !important;
    border-radius: 12px !important;
    overflow: hidden;
    border: 1px solid #E5DFD5 !important;
}
th, td {
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
}
hr {
    border-color: #DCD5C9 !important;
    margin: 18px 0 !important;
}
</style>
""",
    unsafe_allow_html=True,
)

# التسميات العربية المعتمدة للمجالات الـ 16
DOMAIN_ARABIC_NAMES = {
    "Mand": "الطلب (Mand)",
    "Tact": "التسمية (Tact)",
    "Listener": "المستمع (Listener)",
    "VP-MTS": "الإدراك البصري والمطابقة (VP-MTS)",
    "Play": "اللعب (Play)",
    "Social": "الاجتماعي (Social)",
    "Imitation": "التقليد الحركي (Imitation)",
    "Echoic": "التقليد الصوتي (Echoic)",
    "Vocal": "السلوك الصوتي التلقائي (Vocal)",
    "LRFFC": "استجابة المستمع حسب الفئة والسمة والوظيفة (LRFFC)",
    "Intraverbal": "الحوار (Intraverbal)",
    "Group": "المجموعة والروتين الصفي (Group)",
    "Linguistic": "البنية اللغوية (Linguistic)",
    "Reading": "القراءة (Reading)",
    "Writing": "الكتابة (Writing)",
    "Math": "الرياضيات (Math)",
}

# القيم الافتراضية للمجالات الـ 16
DEFAULT_SCORES = {
    "Mand": 3.5,
    "Tact": 6.5,
    "Listener": 4.0,
    "VP-MTS": 11.5,
    "Play": 3.0,
    "Social": 2.0,
    "Imitation": 4.5,
    "Echoic": 5.5,
    "Vocal": 4.0,
    "LRFFC": 1.5,
    "Intraverbal": 1.0,
    "Group": 1.0,
    "Linguistic": 1.0,
    "Reading": 0.0,
    "Writing": 0.0,
    "Math": 0.0,
}

DEFAULT_PRE_SCORES = {
    "Mand": 1.5,
    "Tact": 3.0,
    "Listener": 2.0,
    "VP-MTS": 8.0,
    "Play": 1.5,
    "Social": 1.0,
    "Imitation": 2.5,
    "Echoic": 3.0,
    "Vocal": 2.5,
    "LRFFC": 0.5,
    "Intraverbal": 0.0,
    "Group": 0.0,
    "Linguistic": 0.0,
    "Reading": 0.0,
    "Writing": 0.0,
    "Math": 0.0,
}

DEFAULT_BARRIERS = {
    "السلوكيات السلبية": 3,
    "التحكم التعليمي والهروب": 4,
    "ضعف الطلب الوظيفي": 4,
    "ضعف التسمية": 2,
    "ضعف التقليد الحركي": 2,
    "ضعف التقليد الصوتي": 2,
    "ضعف المطابقة البصرية": 1,
    "ضعف مهارات المستمع": 3,
    "ضعف المداخلات الحوارية": 3,
    "ضعف المهارات الاجتماعية": 3,
    "الاعتماد على التلقين": 3,
    "التمرير العشوائي (Scrolling)": 2,
    "ضعف المسح البصري": 1,
    "عدم ثبات التمييز الشرطي": 2,
    "الفشل في التعميم": 3,
    "ضعف الدوافع (MOs)": 3,
    "تطلب التعزيز الفوري": 3,
    "الاعتماد على المعززات المادية": 3,
    "الانتقائية الحسية": 2,
    "سلوكيات التحفيز الذاتي": 2,
    "صعوبات النطق": 1,
    "السلوك القهري والروتين": 2,
    "فرط النشاط": 2,
    "عدم الحفاظ على التواصل البصري": 2,
}

INITIAL_OBJECTIVES = {
    "Mand": (
        "أن يبادر الطفل بطلب 10 معززات أو أنشطة مختلفة تلقائياً وبشكل وظيفي"
        " (بالكلمة أو الإشارة) عند توفر الدافعية (MO) وبدون تلقين لفظي."
    ),
    "Listener": (
        "أن يستجيب الطفل كـ مستمع لتنفيذ 15 تعليمة حركية وتمييز 25 مثيراً"
        " بصرياً من بين مصفوفة مشتتات."
    ),
    "Tact": (
        "أن يسمّي الطفل 25 عنصراً وفعلاً مألوفاً في البيئة الطبيعية عند رؤيتها"
        " دون تلقين صوتي."
    ),
    "Social": (
        "أن يبادر الطفل بالتفاعل الاجتماعي مع الأقران (المشاركة، تبادل الأدوار،"
        " أو متابعة اهتمام القرين) لـ 5 مرات في الجلسة."
    ),
    "Play": (
        "أن ينخرط الطفل في لعب وظيفي وبنائي مستقل ومتنوع لمدة 10 دقائق متواصلة"
        " دون سلوكيات نمطية."
    ),
    "Imitation": (
        "أن يقلد الطفل 15 حركة كبرى ودقيقة مع أشياء وبدونها فور عرض النموذج"
        " (S^D)."
    ),
    "Echoic": (
        "أن يكرر الطفل 20 مقطعاً صوتياً وكلمة ثنائية المقطع بوضوح وتطابق صوتي"
        " فور سماعها."
    ),
    "VP-MTS": (
        "أن يطابق الطفل 25 صورة ومجسماً غير متطابق تماماً (Non-identical) ويصنف"
        " حسب الفئة."
    ),
    "Vocal": (
        "أن يصدر الطفل 15 تنويعاً صوتياً وكلمة تلقائية وظيفية أثناء اللعب"
        " الحر خلال 30 دقيقة."
    ),
    "LRFFC": (
        "أن يختار الطفل العنصر الصحيح من مصفوفة بناءً على وظيفته أو صفته أو"
        " فئته لـ 15 مثيراً."
    ),
    "Intraverbal": (
        "أن يجيب الطفل على 15 سؤالاً حوارياً بسيطاً (ماذا، أين، من) ويكمل"
        " العبارات المألوفة دون مثير بصري."
    ),
    "Group": (
        "أن يتبع الطفل التعليمات الجماعية والروتين الصفي ضمن مجموعة من 3 أطفال"
        " لمدة 15 دقيقة دون هروب."
    ),
    "Linguistic": (
        "أن يستخدم الطفل جملاً مكونة من 3 كلمات تتضمن الصفات والضمائر وحروف"
        " الجر بشكل صحيح."
    ),
    "Reading": (
        "أن يطابق الطفل 15 كلمة مكتوبة مع صورها ويميز أصوات الحروف الأساسية."
    ),
    "Writing": (
        "أن ينسخ الطفل اسمه و10 حروف وأشكال هندسية بدقة حركية ضمن السطر."
    ),
    "Math": (
        "أن يطابق الطفل الأرقام (1-10) بالكميات المقابلة ويعدّ الأشياء وظيفياً."
    ),
}

# تهيئة حالة الجلسة
if "selected_tool" not in st.session_state:
  st.session_state.selected_tool = "تقييم VB-MAPP الشامل"
if "case_id" not in st.session_state:
  st.session_state.case_id = "4180"
if "chrono_age" not in st.session_state:
  st.session_state.chrono_age = 48
if "child_code" not in st.session_state:
  st.session_state.child_code = "أ. م."
if "eval_round" not in st.session_state:
  st.session_state.eval_round = "التقييم الأول"
if "scores" not in st.session_state:
  st.session_state.scores = DEFAULT_SCORES.copy()
if "pre_scores" not in st.session_state:
  st.session_state.pre_scores = DEFAULT_PRE_SCORES.copy()
if "barriers" not in st.session_state:
  st.session_state.barriers = DEFAULT_BARRIERS.copy()
if "pre_barriers_total" not in st.session_state:
  st.session_state.pre_barriers_total = 72
if "trials" not in st.session_state:
  st.session_state.trials = []
if "grid_cells" not in st.session_state:
  st.session_state.grid_cells = {}

# إعدادات لوحة التحكم الخاصة بالمشرفة فقط
if "admin_unlocked" not in st.session_state:
  st.session_state.admin_unlocked = False
if "admin_pin" not in st.session_state:
  st.session_state.admin_pin = "14574"
if "cfg_mastery_pct" not in st.session_state:
  st.session_state.cfg_mastery_pct = 80
if "cfg_mastery_sessions" not in st.session_state:
  st.session_state.cfg_mastery_sessions = 3
if "cfg_academic_gate" not in st.session_state:
  st.session_state.cfg_academic_gate = 75
if "cfg_clinic_name" not in st.session_state:
  st.session_state.cfg_clinic_name = "منظومة بازل للاستدلال السلوكي والتخطيط الإكلينيكي"
if "cfg_therapists" not in st.session_state:
  st.session_state.cfg_therapists = [
      "إشراف مباشر: غادة فيصل (IBA / QASP-S)",
      "أخصائي تحليل سلوك 1",
      "أخصائي تحليل سلوك 2",
  ]
if "cfg_objectives" not in st.session_state:
  st.session_state.cfg_objectives = INITIAL_OBJECTIVES.copy()

# 3. الترويسة المؤسسية الفخمة المدمجة مع الشعار باسم مشروع (بازل)
logo_html = (
    f'<div class="hero-logo-box"><img src="data:image/png;base64,{logo_b64}"'
    ' alt="Puzzle Logo"></div>'
    if logo_b64
    else ""
)

st.markdown(
    f"""
<div class="hero-section" dir="rtl">
    {logo_html}
    <div><span class="hero-badge">إشراف إكلينيكي: غادة فيصل • محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)</span></div>
    <div class="hero-brand">بازل</div>
    <div class="hero-title">{st.session_state.cfg_clinic_name}</div>
    <div class="hero-desc">منظومة سريرية متكاملة للتقييم، المقارنة القبلية والبعدية، وأرشفة ملفات الحالات</div>
</div>
""",
    unsafe_allow_html=True,
)

# 4. شريط تعريف الحالة السريع (مطابق لترويسة ورقة التسجيل: رقم الملف، العمر، الرمز، ودورة التقييم)
col_id, col_age, col_name, col_rnd = st.columns([1.2, 1.2, 1.3, 1.5])
with col_id:
  st.session_state.case_id = st.text_input(
      "رقم الملف", value=st.session_state.case_id
  )
with col_age:
  st.session_state.chrono_age = st.number_input(
      "العمر (شهور)", 1, 240, st.session_state.chrono_age
  )
with col_name:
  st.session_state.child_code = st.text_input(
      "رمز الحالة", value=st.session_state.child_code
  )
with col_rnd:
  st.session_state.eval_round = st.selectbox(
      "دورة التقييم",
      ["التقييم الأول", "التقييم الثاني", "التقييم الثالث", "التقييم الرابع"],
      index=[
          "التقييم الأول",
          "التقييم الثاني",
          "التقييم الثالث",
          "التقييم الرابع",
      ].index(st.session_state.eval_round),
  )

case_id = st.session_state.case_id
chrono_age = st.session_state.chrono_age
child_code = st.session_state.child_code

# 5. شبكة الوحدات الإكلينيكية الثماني
st.markdown(
    "<div dir='rtl' style='text-align: right; width: 100%; font-size: 14px;"
    " color: #2C3E35; margin-top: 14px; margin-bottom: 8px;"
    " font-weight: 800;'>اختر الوحدة الإكلينيكية:</div>",
    unsafe_allow_html=True,
)

r1c1, r1c2, r1c3, r1c4 = st.columns(4)
with r1c1:
  if st.button("◈\nتقييم VB-MAPP"):
    st.session_state.selected_tool = "تقييم VB-MAPP الشامل"
with r1c2:
  if st.button("⇄\nقبلي / بعدي"):
    st.session_state.selected_tool = "المقارنة القبلية والبعدية (Pre/Post)"
with r1c3:
  if st.button("◎\nخطة ITP فردية"):
    st.session_state.selected_tool = "خطة التدخل الفردية ITP"
with r1c4:
  if st.button("◫\nحفظ / استرجاع"):
    st.session_state.selected_tool = "أرشفة واسترجاع ملف الحالة"

r2c1, r2c2, r2c3, r2c4 = st.columns(4)
with r2c1:
  if st.button("▣\nتحليل العوائق"):
    st.session_state.selected_tool = "تحليل العوائق الـ 24"
with r2c2:
  if st.button("◩\nورقة بيانات"):
    st.session_state.selected_tool = "ورقة جمع البيانات DTT"
with r2c3:
  if st.button("❖\nبروتوكولات"):
    st.session_state.selected_tool = "البروتوكولات التأسيسية"
with r2c4:
  if st.button("▤\nتقرير الأسرة"):
    st.session_state.selected_tool = "تقرير ولي الأمر المبسط"

st.divider()
active = st.session_state.selected_tool
st.markdown(
    f"<h3 style='color:#2C3E35; font-weight:800; text-align:right;'>الوحدة النشطة: {active} ({st.session_state.eval_round})</h3>",
    unsafe_allow_html=True,
)

# الحسابات السريرية المشتركة
def calc_dev_age(total_pts):
  if total_pts <= 25:
    return round((total_pts / 25) * 12)
  elif total_pts <= 75:
    return round(12 + ((total_pts - 25) / 50) * 18)
  else:
    return round(30 + ((total_pts - 75) / 95) * 18)

total_milestones = sum(st.session_state.scores.values())
pre_total_milestones = sum(st.session_state.pre_scores.values())
dev_age = calc_dev_age(total_milestones)
pre_dev_age = calc_dev_age(pre_total_milestones)
clinical_gap = max(0, chrono_age - dev_age)
total_barriers = sum(st.session_state.barriers.values())
today_str = datetime.date.today().strftime("%Y-%m-%d")

def get_clinical_findings():
  findings = []
  if clinical_gap >= 18:
    findings.append(
        f"فجوة نمائية مرتفعة ({clinical_gap} شهراً): الفرق بين العمر الزمني"
        f" ({chrono_age} شهراً) والعمر التطوري ({dev_age} شهراً) يستوجب"
        " برنامج تدخل سلوكي مكثف (25–30 ساعة أسبوعياً)."
    )
  elif clinical_gap > 0:
    findings.append(
        f"فجوة نمائية متوسطة ({clinical_gap} شهراً): يُوصى بتكثيف التدريب"
        " على المهارات المحورية لسد الفجوة النمائية."
    )
  else:
    findings.append(
        "توافق نمائي جيد: مستوى الأداء الوظيفي متقارب مع العمر الزمني."
    )

  if (
      st.session_state.scores["VP-MTS"] - st.session_state.scores["Mand"]
  ) >= 5.0:
    findings.append(
        "تباين إجرائي ومهارات معزولة (Splinter Skills): تفوق ملحوظ في الإدراك"
        f" البصري والمطابقة ({st.session_state.scores['VP-MTS']} من 15) مقابل"
        f" ضعف حاد في الطلب الوظيفي ({st.session_state.scores['Mand']} من 15)؛"
        " يجب استثمار القوة البصرية كمدخل لتأسيس الطلب."
    )

  if (
      st.session_state.barriers["التحكم التعليمي والهروب"] >= 3
      or st.session_state.barriers["السلوكيات السلبية"] >= 3
  ):
    findings.append(
        "أولوية الضبط السلوكي العاجلة: ارتفاع عوائق الهروب والسلوكيات السلبية"
        " يُلزم بتطبيق بروتوكولات الألفة والانتظار وقبول الرفض قبل إدخال"
        " مطالب أكاديمية."
    )
  return findings

def init_official_doc(title_text):
  doc = Document()
  if logo_filename and os.path.exists(logo_filename):
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_logo = p_logo.add_run()
    run_logo.add_picture(logo_filename, width=Inches(1.6))
  h = doc.add_heading(title_text, 1)
  h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
  return doc

# =========================================================
# الوحدة الخاصة: لوحة التحكم الإشرافية (Private Control Panel)
# =========================================================
if active == "لوحة التحكم الإشرافية الخاصة":
  if not st.session_state.admin_unlocked:
    st.warning("منطقة مقيدة: هذه اللوحة مخصصة للمشرفة الإكلينيكية غادة فيصل فقط.")
    pin_input = st.text_input(
        "أدخلي رمز الدخول الخاص (PIN):", type="password", placeholder="•••••"
    )
    if st.button("◈ فتح لوحة التحكم"):
      if pin_input == st.session_state.admin_pin:
        st.session_state.admin_unlocked = True
        st.rerun()
      else:
        st.error("رمز الدخول غير صحيح.")
  else:
    c_top1, c_top2 = st.columns([3, 1])
    c_top1.success("وضع الإشراف والتحكم نشط (أهلاً بكِ أ. غادة فيصل)")
    if c_top2.button("🔒 قفل اللوحة"):
      st.session_state.admin_unlocked = False
      st.rerun()

    cp_tab1, cp_tab2, cp_tab3, cp_tab4 = st.tabs([
        "1. المعايير السريرية",
        "2. المؤسسة والكادر",
        "3. تخصيص الأهداف",
        "4. التدقيق المجمّع",
    ])

    with cp_tab1:
      st.subheader("ضبط قواعد الخوارزمية السريرية:")
      st.session_state.cfg_mastery_pct = st.slider(
          "معيار الإتقان المعتمد في الخطط وجلسات DTT (%)",
          70,
          100,
          st.session_state.cfg_mastery_pct,
          5,
      )
      st.session_state.cfg_mastery_sessions = st.number_input(
          "عدد الجلسات المتتالية لإثبات الإتقان",
          1,
          10,
          st.session_state.cfg_mastery_sessions,
      )
      st.session_state.cfg_academic_gate = st.number_input(
          "عتبة النقاط المطلوبة لفتح المجالات الأكاديمية (القراءة/الكتابة/الحساب)",
          30,
          150,
          st.session_state.cfg_academic_gate,
          5,
      )
      new_pin = st.text_input(
          "تغيير رمز الدخول السري للوحة التحكم (PIN):",
          value=st.session_state.admin_pin,
          type="password",
      )
      if new_pin and new_pin != st.session_state.admin_pin:
        st.session_state.admin_pin = new_pin
        st.success("تم تحديث رمز الدخول السري بنجاح.")

    with cp_tab2:
      st.subheader("هوية المؤسسة وتوثيق الكادر:")
      st.session_state.cfg_clinic_name = st.text_input(
          "المسمى الرسمي للمنظومة / المركز في الترويسة والتقارير:",
          value=st.session_state.cfg_clinic_name,
      )
      therapists_text = st.text_area(
          "قائمة الأخصائيين المعتمدين (اكتبي كل اسم في سطر مستقل):",
          value="\n".join(st.session_state.cfg_therapists),
          height=130,
      )
      st.session_state.cfg_therapists = [
          t.strip() for t in therapists_text.split("\n") if t.strip()
      ]

    with cp_tab3:
      st.subheader("تحرير القاموس السريري للأهداف السلوكية:")
      selected_dom_edit = st.selectbox(
          "اختاري المجال لتعديل صياغة هدفه القياسي:",
          list(st.session_state.cfg_objectives.keys()),
          format_func=lambda x: DOMAIN_ARABIC_NAMES.get(x, x),
      )
      updated_obj = st.text_area(
          f"صياغة الهدف القياسي لمجال ({DOMAIN_ARABIC_NAMES.get(selected_dom_edit)}):",
          value=st.session_state.cfg_objectives[selected_dom_edit],
          height=120,
      )
      if st.button("◈ حفظ صياغة الهدف"):
        st.session_state.cfg_objectives[selected_dom_edit] = updated_obj
        st.success("تم تحديث الهدف القياسي بنجاح.")

    with cp_tab4:
      st.subheader("لوحة التدقيق الإشرافي المجمّعة (Bulk Case Audit):")
      st.info(
          "ارفعي عدة ملفات حالات (.json) دفعة واحدة لاستخراج جدول إشرافي شامل"
          " وتصديره إلى Excel."
      )
      multi_files = st.file_uploader(
          "اختاري ملفات الحالات المحفوظة:",
          type=["json"],
          accept_multiple_files=True,
      )
      if multi_files:
        audit_rows = []
        for f in multi_files:
          try:
            d = json.load(f)
            sc_sum = sum(d.get("scores", {}).values())
            pre_sum = sum(d.get("pre_scores", {}).values())
            c_age = d.get("chrono_age", 0)
            d_age = calc_dev_age(sc_sum)
            audit_rows.append({
                "رقم الملف": d.get("case_id", "-"),
                "رمز الحالة": d.get("child_code", "-"),
                "دورة التقييم": d.get("eval_round", "-"),
                "العمر الزمني": c_age,
                "العمر التطوري": d_age,
                "الفجوة (شهور)": max(0, c_age - d_age),
                "الرصيد القبلي": pre_sum,
                "الرصيد الحالي": sc_sum,
                "صافي التحسن": round(sc_sum - pre_sum, 1),
                "عبء العوائق": sum(d.get("barriers", {}).values()),
            })
          except Exception:
            pass
        if audit_rows:
          df_audit = pd.DataFrame(audit_rows)
          st.table(df_audit)
          audit_buf = io.BytesIO()
          with pd.ExcelWriter(audit_buf, engine="openpyxl") as writer:
            df_audit.to_excel(
                writer, index=False, sheet_name="Supervisory_Audit"
            )
          st.download_button(
              "📥 تصدير التقرير الإشرافي الشامل (Excel)",
              data=audit_buf.getvalue(),
              file_name=f"Puzzle_Supervisory_Audit_{today_str}.xlsx",
              use_container_width=True,
          )

# =========================================================
# الوحدة 1: تقييم VB-MAPP الشامل (إدخال مباشر + شبكة المعالم المطابقة للورقة)
# =========================================================
elif active == "تقييم VB-MAPP الشامل":
  tab1, tab2, tab3, tab_grid = st.tabs([
      "المجالات الأساسية (1-6)",
      "الاجتماعية والصوتية (7-11)",
      "الأكاديمية المتقدمة (12-16)",
      "📋 شبكة تسجيل المعالم (1-15)",
  ])
  with tab1:
    c1, c2 = st.columns(2)
    st.session_state.scores["Mand"] = c1.number_input(
        "1. الطلب (Mand من 15)", 0.0, 15.0, st.session_state.scores["Mand"], 0.5
    )
    st.session_state.scores["Tact"] = c2.number_input(
        "2. التسمية (Tact من 15)",
        0.0,
        15.0,
        st.session_state.scores["Tact"],
        0.5,
    )
    st.session_state.scores["Listener"] = c1.number_input(
        "3. المستمع (Listener من 15)",
        0.0,
        15.0,
        st.session_state.scores["Listener"],
        0.5,
    )
    st.session_state.scores["VP-MTS"] = c2.number_input(
        "4. الإدراك البصري والمطابقة (VP-MTS من 15)",
        0.0,
        15.0,
        st.session_state.scores["VP-MTS"],
        0.5,
    )
    st.session_state.scores["Play"] = c1.number_input(
        "5. اللعب (Play من 15)", 0.0, 15.0, st.session_state.scores["Play"], 0.5
    )
    st.session_state.scores["Social"] = c2.number_input(
        "6. الاجتماعي (Social من 15)",
        0.0,
        15.0,
        st.session_state.scores["Social"],
        0.5,
    )

  with tab2:
    c1, c2 = st.columns(2)
    st.session_state.scores["Imitation"] = c1.number_input(
        "7. التقليد الحركي (Imitation من 10)",
        0.0,
        10.0,
        st.session_state.scores["Imitation"],
        0.5,
    )
    st.session_state.scores["Echoic"] = c2.number_input(
        "8. التقليد الصوتي (Echoic من 10)",
        0.0,
        10.0,
        st.session_state.scores["Echoic"],
        0.5,
    )
    st.session_state.scores["Vocal"] = c1.number_input(
        "9. السلوك الصوتي التلقائي (Vocal من 5)",
        0.0,
        5.0,
        st.session_state.scores["Vocal"],
        0.5,
    )
    st.session_state.scores["LRFFC"] = c2.number_input(
        "10. استجابة المستمع حسب الفئة والسمة والوظيفة (LRFFC من 10)",
        0.0,
        10.0,
        st.session_state.scores["LRFFC"],
        0.5,
    )
    st.session_state.scores["Intraverbal"] = c1.number_input(
        "11. الحوار (Intraverbal من 10)",
        0.0,
        10.0,
        st.session_state.scores["Intraverbal"],
        0.5,
    )

  with tab3:
    c1, c2 = st.columns(2)
    st.session_state.scores["Group"] = c1.number_input(
        "12. المجموعة والروتين الصفي (Group من 10)",
        0.0,
        10.0,
        st.session_state.scores["Group"],
        0.5,
    )
    st.session_state.scores["Linguistic"] = c2.number_input(
        "13. البنية اللغوية (Linguistic من 10)",
        0.0,
        10.0,
        st.session_state.scores["Linguistic"],
        0.5,
    )
    st.session_state.scores["Reading"] = c1.number_input(
        "14. القراءة (Reading من 5)",
        0.0,
        5.0,
        st.session_state.scores["Reading"],
        0.5,
    )
    st.session_state.scores["Writing"] = c2.number_input(
        "15. الكتابة (Writing من 5)",
        0.0,
        5.0,
        st.session_state.scores["Writing"],
        0.5,
    )
    st.session_state.scores["Math"] = c1.number_input(
        "16. الرياضيات (Math من 5)", 0.0, 5.0, st.session_state.scores["Math"], 0.5
    )

  with tab_grid:
    st.info(
        "شبكة تسجيل المعالم التفصيلية (مطابقة لورقة التسجيل الرسمية): اختاري"
        " المجال وسجلي درجة كل معلم (1 = متقن، 0.5 = جزئي، 0 = غير متقن) ليتم"
        " جمع الدرجة الكلية تلقائياً."
    )
    grid_domain = st.selectbox(
        "اختاري المجال لتسجيل معالمه تفصيلياً:",
        list(DOMAIN_ARABIC_NAMES.keys()),
        format_func=lambda x: DOMAIN_ARABIC_NAMES[x],
    )

    # تحديد المعالم المتاحة لكل مجال حسب المستويات الثلاثة في ورقة التسجيل
    level_1_domains = [
        "Mand",
        "Tact",
        "Listener",
        "VP-MTS",
        "Play",
        "Social",
        "Imitation",
        "Echoic",
        "Vocal",
    ]
    level_2_domains = [
        "Mand",
        "Tact",
        "Listener",
        "VP-MTS",
        "Play",
        "Social",
        "Imitation",
        "Echoic",
        "LRFFC",
        "Intraverbal",
        "Group",
        "Linguistic",
    ]
    level_3_domains = [
        "Mand",
        "Tact",
        "Listener",
        "VP-MTS",
        "Play",
        "Social",
        "LRFFC",
        "Intraverbal",
        "Group",
        "Linguistic",
        "Reading",
        "Writing",
        "Math",
    ]

    if grid_domain not in st.session_state.grid_cells:
      st.session_state.grid_cells[grid_domain] = {
          i: 0.0 for i in range(1, 16)
      }

    if grid_domain in level_1_domains:
      st.markdown(
          "<div class='lvl-header-1'>المستوى الأول (معالم 1 – 5)</div>",
          unsafe_allow_html=True,
      )
      cols_l1 = st.columns(5)
      for idx, m_num in enumerate(range(1, 6)):
        with cols_l1[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(
              f"معلم {m_num}",
              [0.0, 0.5, 1.0],
              index=[0.0, 0.5, 1.0].index(
                  st.session_state.grid_cells[grid_domain].get(m_num, 0.0)
              ),
              key=f"g_{grid_domain}_{m_num}",
          )

    if grid_domain in level_2_domains:
      st.markdown(
          "<div class='lvl-header-2'>المستوى الثاني (معالم 6 – 10)</div>",
          unsafe_allow_html=True,
      )
      cols_l2 = st.columns(5)
      for idx, m_num in enumerate(range(6, 11)):
        with cols_l2[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(
              f"معلم {m_num}",
              [0.0, 0.5, 1.0],
              index=[0.0, 0.5, 1.0].index(
                  st.session_state.grid_cells[grid_domain].get(m_num, 0.0)
              ),
              key=f"g_{grid_domain}_{m_num}",
          )

    if grid_domain in level_3_domains:
      st.markdown(
          "<div class='lvl-header-3'>المستوى الثالث (معالم 11 – 15)</div>",
          unsafe_allow_html=True,
      )
      cols_l3 = st.columns(5)
      for idx, m_num in enumerate(range(11, 16)):
        with cols_l3[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(
              f"معلم {m_num}",
              [0.0, 0.5, 1.0],
              index=[0.0, 0.5, 1.0].index(
                  st.session_state.grid_cells[grid_domain].get(m_num, 0.0)
              ),
              key=f"g_{grid_domain}_{m_num}",
          )

    grid_sum = sum(st.session_state.grid_cells[grid_domain].values())
    if st.button(
        f"◈ اعتماد مجموع الشبكة ({grid_sum} نقطة) وتحديث درجة"
        f" {DOMAIN_ARABIC_NAMES[grid_domain]}"
    ):
      st.session_state.scores[grid_domain] = grid_sum
      st.success(
          f"تم تحديث درجة مجال {DOMAIN_ARABIC_NAMES[grid_domain]} إلى {grid_sum}"
          " نقطة بنجاح!"
      )
      st.rerun()

  m_r1c1, m_r1c2 = st.columns(2)
  m_r1c1.metric("رصيد المعالم الكلي", f"{sum(st.session_state.scores.values())} من 170")
  m_r1c2.metric("العمر التطوري التقديري", f"{dev_age} شهراً")

  m_r2c1, m_r2c2 = st.columns(2)
  m_r2c1.metric("الفجوة النمائية", f"{clinical_gap} شهراً")
  m_r2c2.metric("عبء العوائق السلوكية", f"{total_barriers} من 96")

  plt.close("all")
  fig, ax = plt.subplots(figsize=(9, 6))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor("#FAF8F5")
  labels = list(st.session_state.scores.keys())[::-1]
  vals = [st.session_state.scores[k] for k in labels]
  ax.barh(labels, vals, color="#2C3E35", height=0.62)
  ax.axvline(5, color="#B85D3B", linestyle="--", linewidth=1.2, label="Level 1 (5)")
  ax.axvline(10, color="#5E7A6B", linestyle="--", linewidth=1.2, label="Level 2 (10)")
  ax.axvline(15, color="#8C6D46", linestyle="-.", linewidth=1.2, label="Level 3 (15)")
  ax.set_xlim(0, 16.5)
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.spines["left"].set_color("#DCD5C9")
  ax.spines["bottom"].set_color("#DCD5C9")
  ax.tick_params(colors="#2C3E35", labelsize=9.5)
  ax.set_title(
      f"Puzzle Clinical Engine | Case {case_id} VB-MAPP Profile ({today_str})",
      color="#2C3E35",
      fontweight="bold",
      pad=12,
  )
  ax.legend(loc="lower right", facecolor="#FFFFFF", edgecolor="#DCD5C9")
  st.pyplot(fig)

  findings = get_clinical_findings()
  st.markdown(
      "<h4 style='color:#2C3E35; font-weight:800; text-align:right; margin-top:14px;'>الاستنتاج الإكلينيكي وتحديد الأولويات:</h4>",
      unsafe_allow_html=True,
  )
  for f in findings:
    st.markdown(
        f"<div dir='rtl' class='clinical-card'>{f}</div>",
        unsafe_allow_html=True,
    )

  doc = init_official_doc(
      f"{st.session_state.cfg_clinic_name} | تقرير التقييم السريري الشامل - ملف {case_id}"
  )
  doc.add_paragraph(
      f"تاريخ التقرير: {today_str} | دورة التقييم: {st.session_state.eval_round}"
      f" | رمز الحالة: {child_code} | العمر الزمني: {chrono_age} شهراً"
  )
  doc.add_paragraph(
      f"رصيد المعالم: {sum(st.session_state.scores.values())} من 170 | العمر"
      f" التطوري التقديري: {dev_age} شهراً | الفجوة النمائية: {clinical_gap}"
      f" شهراً | عبء العوائق: {total_barriers} من 96"
  )
  doc.add_heading("الاستنتاجات الإكلينيكية والتوصيات:", 2)
  for f in findings:
    doc.add_paragraph(f, style="List Bullet")
  doc.add_heading("تفصيل الدرجات عبر المجالات الـ 16:", 2)
  for k, v in st.session_state.scores.items():
    doc.add_paragraph(f"{DOMAIN_ARABIC_NAMES[k]}: {v}", style="List Bullet")
  doc.add_paragraph("\n---")
  doc.add_paragraph(
      f"صادر عن {st.session_state.cfg_clinic_name} | إشراف: غادة فيصل – محلل"
      " سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)."
  )
  buf = io.BytesIO()
  doc.save(buf)
  st.download_button(
      "📥 تحميل التقرير السريري الرسمي الموثق (Word)",
      data=buf.getvalue(),
      file_name=f"Puzzle_VBMAPP_{case_id}_{today_str}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 2: المقارنة القبلية والبعدية (Pre/Post Assessment)
# =========================================================
elif active == "المقارنة القبلية والبعدية (Pre/Post)":
  st.info(
      "قارني بين التقييم القبلي (خط الأساس Baseline) والتقييم البعدي الحالي"
      " لقياس فاعلية التدخل ومعدل اكتساب المهارات."
  )

  with st.expander("تعديل درجات التقييم القبلي (Baseline)", expanded=False):
    cols_pre = st.columns(2)
    for idx, k in enumerate(st.session_state.pre_scores.keys()):
      max_v = (
          15.0
          if k in ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social"]
          else (
              10.0
              if k
              in [
                  "Imitation",
                  "Echoic",
                  "LRFFC",
                  "Intraverbal",
                  "Group",
                  "Linguistic",
              ]
              else 5.0
          )
      )
      with cols_pre[idx % 2]:
        st.session_state.pre_scores[k] = st.number_input(
            f"قبلي: {DOMAIN_ARABIC_NAMES[k]}",
            0.0,
            max_v,
            st.session_state.pre_scores[k],
            0.5,
            key=f"pre_{k}",
        )
    st.session_state.pre_barriers_total = st.number_input(
        "إجمالي العوائق القبلي (من 96)",
        0,
        96,
        st.session_state.pre_barriers_total,
    )

  delta_pts = round(total_milestones - pre_total_milestones, 1)
  delta_age = dev_age - pre_dev_age
  delta_barriers = total_barriers - st.session_state.pre_barriers_total

  m1, m2 = st.columns(2)
  m1.metric(
      "تطور رصيد المعالم",
      f"{total_milestones} من 170",
      delta=f"{delta_pts:+.1f} نقطة",
  )
  m2.metric(
      "نمو العمر التطوري",
      f"{dev_age} شهراً",
      delta=f"{delta_age:+d} شهور",
  )

  m3, m4 = st.columns(2)
  m3.metric(
      "التغير في عبء العوائق",
      f"{total_barriers} من 96",
      delta=f"{delta_barriers:+d} نقطة",
      delta_color="inverse",
  )
  m4.metric(
      "نسبة النمو الإجمالية",
      f"{round((delta_pts / max(1, pre_total_milestones)) * 100, 1)}%",
  )

  plt.close("all")
  fig_cmp, ax_cmp = plt.subplots(figsize=(9, 7))
  fig_cmp.patch.set_facecolor("#FFFFFF")
  ax_cmp.set_facecolor("#FAF8F5")
  domains_list = list(st.session_state.scores.keys())[::-1]
  y_pos = np.arange(len(domains_list))
  pre_vals = [st.session_state.pre_scores[k] for k in domains_list]
  post_vals = [st.session_state.scores[k] for k in domains_list]

  ax_cmp.barh(
      y_pos - 0.18,
      pre_vals,
      height=0.36,
      color="#B8B0A4",
      label="Pre-Assessment (القبلي)",
  )
  ax_cmp.barh(
      y_pos + 0.18,
      post_vals,
      height=0.36,
      color="#2C3E35",
      label="Post-Assessment (البعدي)",
  )
  ax_cmp.set_yticks(y_pos)
  ax_cmp.set_yticklabels(domains_list)
  ax_cmp.set_xlim(0, 16)
  ax_cmp.spines["top"].set_visible(False)
  ax_cmp.spines["right"].set_visible(False)
  ax_cmp.set_title(
      f"Puzzle Clinical Engine | Case {case_id} Pre vs. Post ({today_str})",
      color="#2C3E35",
      fontweight="bold",
  )
  ax_cmp.legend(loc="lower right", facecolor="#FFFFFF", edgecolor="#DCD5C9")
  ax_cmp.grid(axis="x", linestyle=":", alpha=0.6)
  st.pyplot(fig_cmp)

  doc_cmp = init_official_doc(
      f"{st.session_state.cfg_clinic_name} | تقرير المقارنة القبلية والبعدية - ملف {case_id}"
  )
  doc_cmp.add_paragraph(
      f"التاريخ: {today_str} | دورة التقييم: {st.session_state.eval_round} |"
      f" رمز الحالة: {child_code} | العمر الزمني: {chrono_age} شهراً"
  )
  doc_cmp.add_paragraph(
      f"الرصيد القبلي: {pre_total_milestones} من 170 (العمر التطوري:"
      f" {pre_dev_age} شهراً) ⬅ الرصيد البعدي: {total_milestones} من 170 (العمر"
      f" التطوري: {dev_age} شهراً)"
  )
  doc_cmp.add_paragraph(
      f"صافي المكتسبات النمائية: {delta_pts:+.1f} نقطة | التغير في العوائق:"
      f" {delta_barriers:+d} نقطة"
  )
  doc_cmp.add_heading("تفصيل الفروق حسب المجال:", 2)
  for k in st.session_state.scores.keys():
    diff = st.session_state.scores[k] - st.session_state.pre_scores[k]
    doc_cmp.add_paragraph(
        f"{DOMAIN_ARABIC_NAMES[k]}: قبلي ({st.session_state.pre_scores[k]}) ⬅"
        f" بعدي ({st.session_state.scores[k]}) | الفارق: {diff:+.1f}",
        style="List Bullet",
    )
  doc_cmp.add_paragraph(
      f"\nصادر عن {st.session_state.cfg_clinic_name} | إشراف: غادة فيصل – محلل"
      " سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)."
  )
  cmp_buf = io.BytesIO()
  doc_cmp.save(cmp_buf)
  st.download_button(
      "📥 تحميل تقرير المقارنة القبلية والبعدية (Word)",
      data=cmp_buf.getvalue(),
      file_name=f"Puzzle_PrePost_{case_id}_{today_str}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 3: توليد خطة التدخل الفردية (ITP)
# =========================================================
elif active == "خطة التدخل الفردية ITP":
  st.success(
      "تم ترتيب الأهداف وفق التسلسل النمائي الصارم (إعطاء الأولوية للمهارات"
      " التواصلية والتأسيسية قبل المجالات الأكاديمية):"
  )

  foundational_keys = [
      "Mand",
      "Listener",
      "Imitation",
      "Echoic",
      "Play",
      "Social",
      "Tact",
      "VP-MTS",
      "Vocal",
  ]
  intermediate_keys = ["LRFFC", "Intraverbal", "Group", "Linguistic"]
  academic_keys = ["Reading", "Writing", "Math"]

  candidates = [
      (k, st.session_state.scores[k])
      for k in foundational_keys
      if st.session_state.scores[k] < 10.0
  ]
  if len(candidates) < 5:
    candidates += [
        (k, st.session_state.scores[k])
        for k in intermediate_keys
        if st.session_state.scores[k] < 8.0
    ]
  if (
      total_milestones >= st.session_state.cfg_academic_gate
      and len(candidates) < 5
  ):
    candidates += [(k, st.session_state.scores[k]) for k in academic_keys]

  priority_domains = sorted(candidates, key=lambda x: x[1])[:5]

  itp_rows = []
  criterion_suffix = (
      f" بمعيار إتقان {st.session_state.cfg_mastery_pct}% عبر"
      f" {st.session_state.cfg_mastery_sessions} جلسات متتالية لضمان التعميم."
  )
  for dom, sc in priority_domains:
    base_obj = st.session_state.cfg_objectives.get(dom, "")
    itp_rows.append({
        "المجال المستهدف": DOMAIN_ARABIC_NAMES[dom],
        "الرصيد الحالي": sc,
        "الهدف السلوكي القابل للقياس (SMART)": base_obj + criterion_suffix,
    })

  st.table(pd.DataFrame(itp_rows))

  if total_milestones < st.session_state.cfg_academic_gate:
    st.caption(
        "ملاحظة سريرية: تم تأجيل أهداف القراءة والكتابة والرياضيات تلقائياً"
        " لعدم استيفاء الطفل متطلبات الجاهزية التواصلية واللغوية"
        f" ({st.session_state.cfg_academic_gate} نقطة)."
    )

  doc_itp = init_official_doc(
      f"{st.session_state.cfg_clinic_name} | خطة التدخل الفردية (ITP) - ملف {case_id} ({today_str})"
  )
  for r in itp_rows:
    doc_itp.add_heading(
        f"المجال: {r['المجال المستهدف']} (الرصيد: {r['الرصيد الحالي']})", 2
    )
    doc_itp.add_paragraph(r["الهدف السلوكي القابل للقياس (SMART)"])
  doc_itp.add_paragraph(
      f"\nصادر عن {st.session_state.cfg_clinic_name} | إشراف: غادة فيصل – محلل"
      " سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)."
  )
  buf_itp = io.BytesIO()
  doc_itp.save(buf_itp)
  st.download_button(
      "📥 تحميل خطة ITP المعتمدة (Word)",
      data=buf_itp.getvalue(),
      file_name=f"Puzzle_ITP_{case_id}_{today_str}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 4: أرشفة واسترجاع ملف الحالة (حفظ / استرجاع)
# =========================================================
elif active == "أرشفة واسترجاع ملف الحالة":
  st.info(
      "احفظي ملف الحالة الرقمي على جهازكِ لاسترجاعه في أي جلسة متابعة قادمة"
      " دون الحاجة لإعادة إدخال الدرجات يدوياً."
  )

  case_payload = {
      "system": "Puzzle-Clinical-System",
      "date_saved": today_str,
      "eval_round": st.session_state.eval_round,
      "case_id": case_id,
      "chrono_age": chrono_age,
      "child_code": child_code,
      "scores": st.session_state.scores,
      "pre_scores": st.session_state.pre_scores,
      "barriers": st.session_state.barriers,
      "pre_barriers_total": st.session_state.pre_barriers_total,
      "trials": st.session_state.trials,
  }
  json_str = json.dumps(case_payload, ensure_ascii=False, indent=2)

  st.download_button(
      label=f"◫ حفظ وتنزيل ملف الحالة رقم ({case_id}) للاسترجاع مستقبلاً",
      data=json_str.encode("utf-8"),
      file_name=f"Puzzle_Case_{case_id}_{today_str}.json",
      mime="application/json",
      use_container_width=True,
  )

  st.divider()

  st.subheader("استرجاع ملف حالة محفوظ سابقاً:")
  uploaded_case = st.file_uploader(
      "ارفعي ملف الحالة (.json) الذي تم حفظه مسبقاً:", type=["json"]
  )
  if uploaded_case is not None:
    try:
      loaded_data = json.load(uploaded_case)
      if st.button("◈ تحميل البيانات إلى النظام الآن"):
        st.session_state.case_id = loaded_data.get("case_id", "4180")
        st.session_state.chrono_age = loaded_data.get("chrono_age", 48)
        st.session_state.child_code = loaded_data.get("child_code", "أ. م.")
        st.session_state.eval_round = loaded_data.get(
            "eval_round", "التقييم الأول"
        )
        st.session_state.scores = loaded_data.get(
            "scores", DEFAULT_SCORES.copy()
        )
        st.session_state.pre_scores = loaded_data.get(
            "pre_scores", DEFAULT_PRE_SCORES.copy()
        )
        st.session_state.barriers = loaded_data.get(
            "barriers", DEFAULT_BARRIERS.copy()
        )
        st.session_state.pre_barriers_total = loaded_data.get(
            "pre_barriers_total", 72
        )
        st.session_state.trials = loaded_data.get("trials", [])
        st.success(
            f"تم استرجاع بيانات الملف ({st.session_state.case_id}) المحفوظ"
            f" بتاريخ {loaded_data.get('date_saved')} بنجاح!"
        )
        st.rerun()
    except Exception:
      st.error(
          "تعذر قراءة الملف؛ يرجى التأكد من رفع ملف حالة صادر من منظومة بازل"
          " بصيغة JSON."
      )

# =========================================================
# الوحدة 5: تحليل العوائق السلوكية الـ 24
# =========================================================
elif active == "تحليل العوائق الـ 24":
  st.info(
      "مقياس التقييم من 0 (لا يوجد عائق) إلى 4 (عائق شديد يعيق اكتساب"
      " المهارات)."
  )
  cols = st.columns(2)
  for idx, (b_name, b_val) in enumerate(st.session_state.barriers.items()):
    with cols[idx % 2]:
      st.session_state.barriers[b_name] = st.slider(
          b_name, 0, 4, b_val, key=f"b_{idx}"
      )

  high_barriers = {
      k: v for k, v in st.session_state.barriers.items() if v >= 3
  }
  st.metric("إجمالي عبء العوائق", f"{sum(st.session_state.barriers.values())} من 96")

  st.subheader("العوائق الحرجة ذات الأولوية (درجة 3 أو 4):")
  if high_barriers:
    for hb, score in high_barriers.items():
      st.warning(
          f"**{hb} ({score} من 4):** يتطلب خطة تدخل سلوكي وظيفي (BIP) وبروتوكول"
          " تأسيسي قبل التوسع في المطالب المعرفية."
      )
  else:
    st.success("لا توجد عوائق سلوكية حرجة مرتفعة حالياً.")

# =========================================================
# الوحدة 6: ورقة جمع البيانات الرقمية أثناء الجلسة (DTT)
# =========================================================
elif active == "ورقة جمع البيانات DTT":
  therapist_name = st.selectbox(
      "الأخصائي المنفذ للجلسة:", st.session_state.cfg_therapists
  )
  target_skill = st.text_input(
      "الهدف التدريبي في الجلسة", value="الطلب الوظيفي (Mand) لـ 5 معززات"
  )
  prompt_level = st.selectbox(
      "مستوى التلقين المخطط",
      ["مستقل (Independent)", "تلقين لفظي جزئي", "تلقين إيمائي", "تلقين جسدي كامل"],
  )

  st.markdown("**تسجيل المحاولات الفوري:**")
  b1, b2, b3, b4 = st.columns(4)
  if b1.button("◈ مستقل (+)"):
    st.session_state.trials.append("+")
  if b2.button("◎ بتلقين (P)"):
    st.session_state.trials.append("P")
  if b3.button("▣ خطأ (-)"):
    st.session_state.trials.append("-")
  if b4.button("⇄ مسح"):
    st.session_state.trials = []

  total_t = len(st.session_state.trials)
  if total_t > 0:
    ind_count = st.session_state.trials.count("+")
    mastery_pct = round((ind_count / total_t) * 100, 1)
    target_gate = st.session_state.cfg_mastery_pct

    m1, m2 = st.columns(2)
    m1.metric("إجمالي المحاولات", total_t)
    m2.metric("نسبة الاستقلالية", f"{mastery_pct}% (المعيار ≥{target_gate}%)")
    st.write("سجل المحاولات:", " | ".join(st.session_state.trials))

    dtt_buf = io.BytesIO()
    df_dtt = pd.DataFrame({
        "رقم المحاولة": list(range(1, total_t + 1)),
        "الاستجابة": st.session_state.trials,
        "الهدف": [target_skill] * total_t,
        "الأخصائي": [therapist_name] * total_t,
        "التاريخ": [today_str] * total_t,
        "رقم الملف": [case_id] * total_t,
    })
    with pd.ExcelWriter(dtt_buf, engine="openpyxl") as writer:
      df_dtt.to_excel(writer, index=False, sheet_name="DTT_Session")
    st.download_button(
        "📥 تصدير سجل الجلسة (Excel)",
        data=dtt_buf.getvalue(),
        file_name=f"Puzzle_DTT_{case_id}_{today_str}.xlsx",
        use_container_width=True,
    )
  else:
    st.caption("لم يتم تسجيل أي محاولات في هذه الجلسة بعد.")

# =========================================================
# الوحدة 7: البروتوكولات التأسيسية
# =========================================================
elif active == "البروتوكولات التأسيسية":
  proto = st.selectbox(
      "اختاري البروتوكول السلوكي لعرض خطواته التنفيذية:",
      [
          "بروتوكول الانتظار الوظيفي (Waiting Protocol)",
          "بروتوكول قبول الرفض والتوقف (Accepting 'No')",
          "بروتوكول التحكم التعليمي وبناء الألفة (Pairing)",
          "بروتوكول سحب التلقين الزمني (Time Delay)",
      ],
  )
  if "الانتظار" in proto:
    st.markdown("""
        **الهدف الإكلينيكي:** زيادة تحمل الطفل للانتظار دون ظهور سلوكيات هروب أو نوبات غضب.
        1. **الخط الأساسي:** البدء بمدة انتظار قصيرة جداً (2 - 3 ثوانٍ) بعد طلب الطفل للمعزز.
        2. **الإشارة البصرية:** استخدام بطاقة "انتظر" مع عدّ تنازلي هادئ بالأصابع.
        3. **التعزيز التفاضلي (DRO):** تسليم المعزز فوراً عند مرور المدة بهدوء وتجاهل الاحتجاج البسيط.
        4. **التدرج:** زيادة المدة تدريجياً (5ث ← 10ث ← 20ث ← 30ث) بعد نجاح 3 جلسات متتالية.
        """)
  elif "الرفض" in proto:
    st.markdown("""
        **الهدف الإكلينيكي:** تعليم الطفل تقبل كلمة (لا) أو انتهاء النشاط والانتقال لبديل متاح.
        1. **تقديم البديل الفوري:** عدم قول (لا) مجردة في البداية، بل ربطها ببديل محبب ("لا، التلفاز مغلق، يمكنك اللعب بالسيارة").
        2. **التعزيز الفوري للتقبل:** تعزيز هدوء الطفل أو اختياره للبديل خلال ثانيتين.
        3. **الانتقال السلس:** استخدام مؤقت بصري (Visual Timer) قبل انتهاء النشاط بـ 10 ثوانٍ.
        """)
  elif "الألفة" in proto:
    st.markdown("""
        **الهدف الإكلينيكي:** ربط وجود المعالج وبيئة الجلسة بالمعززات غير المشروطة قبل وضع أي مطالب تعليمية.
        1. تقديم 70% من المعززات مجاناً دون أوامر خلال أول 3 جلسات.
        2. تقليد لعب الطفل والانضمام لنشاطه دون مقاطعته أو سحب الألعاب منه.
        3. إدخال مطالب بسيطة جداً ذات احتمال استجابة مرتفع (High-P) تدريجياً.
        """)
  else:
    st.markdown("""
        **الهدف الإكلينيكي:** كسر الاعتماد على التلقين ونقل التحكم للمثير الطبيعي.
        1. **التلقين الفوري (0 ثانية):** تقديم المثير ثم التلقين المباشر لـ 3 محاولات لضمان النجاح.
        2. **التأخير الزمني الثابت (3-5 ثوانٍ):** عرض المثير والانتظار بصمت لـ 4 ثوانٍ لإعطاء فرصة للمبادرة المستقلة.
        3. **التعزيز التفاضلي:** تقديم معزز أقوى للاستجابة المستقلة مقارنة بالاستجابة الملقّنة.
        """)

# =========================================================
# الوحدة 8: تقرير ولي الأمر المبسط (Family Report)
# =========================================================
elif active == "تقرير ولي الأمر المبسط":
  strongest = sorted(
      st.session_state.scores.items(), key=lambda x: x[1], reverse=True
  )[:3]
  weakest = sorted(
      [
          (k, v)
          for k, v in st.session_state.scores.items()
          if k in ["Mand", "Listener", "Social", "Play", "Tact", "Imitation"]
      ],
      key=lambda x: x[1],
  )[:3]

  report_text = f"""
عزيزي ولي أمر الطفل ({child_code})، تحية طيبة وبعد،

بناءً على التقييم السلوكي الشامل الذي أُجري للطفل عبر منظومة (بازل) بتاريخ {today_str} (العمر الزمني: {chrono_age} شهراً)، نشارككم ملخص نقاط القوة وأولويات المرحلة القادمة:

1. أبرز نقاط القوة لدى طفلكم حالياً:
يُظهر الطفل تميزاً واضحاً في مهارات ({DOMAIN_ARABIC_NAMES[strongest[0][0]]})، ({DOMAIN_ARABIC_NAMES[strongest[1][0]]})، و({DOMAIN_ARABIC_NAMES[strongest[2][0]]})، وهي مهارات نعتمد عليها كركيزة أساسية لتطوير تواصله اليومي.

2. المهارات التأسيسية التي سنركز عليها في المركز والمنزل:
سنعمل معاً خلال الفترة القادمة على تنمية مهارات ({DOMAIN_ARABIC_NAMES[weakest[0][0]]})، ({DOMAIN_ARABIC_NAMES[weakest[1][0]]})، و({DOMAIN_ARABIC_NAMES[weakest[2][0]]}) لمساعدة الطفل على التعبير عن احتياجاته باستقلالية أكبر.

3. دور الأسرة الداعم في المنزل:
* تشجيع الطفل على استخدام الكلمة أو الإشارة لطلب الأشياء المحببة قبل إعطائها له مباشرة.
* الحفاظ على روتين يومي هادئ وتعزيز محاولات التواصل الإيجابية فوراً.

مع خالص التقدير،
غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)
"""
  st.text_area(
      "نص التقرير الجاهز للنسخ أو الإرسال عبر واتساب:",
      value=report_text.strip(),
      height=340,
  )

# =========================================================
# تذييل الصفحة + بوابة الإدارة الإشرافية الخاصة (مخفية بأناقة في الأسفل)
# =========================================================
st.divider()
f_col1, f_col2 = st.columns([4, 1])
with f_col1:
  st.markdown(
      "<div style='font-size:12px; color:#6B7570; padding-top:8px;'>منظومة بازل"
      " الإكلينيكية • جميع الحقوق محفوظة لإشراف أ. غادة فيصل</div>",
      unsafe_allow_html=True,
  )
with f_col2:
  if st.button("⚙", help="لوحة التحكم الخاصة"):
    st.session_state.selected_tool = "لوحة التحكم الإشرافية الخاصة"
    st.rerun()
