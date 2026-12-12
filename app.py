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
    page_title="بازل | منظومة التقييم والتخطيط السلوكي المتكاملة",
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

# 2. نظام التصميم المؤسسي الدافئ + فرض RTL الصارم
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

label, p, h1, h2, h3, h4, h5, h6, .stMarkdown, [data-testid="stWidgetLabel"] {
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    color: #2C3E35 !important;
}

/* فرض RTL على القوائم المنسدلة والخيارات */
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

/* الترويسة الرئيسية */
.hero-section {
    text-align: center !important;
    padding: 24px 18px 20px 18px;
    background: linear-gradient(155deg, #2C3E35 0%, #3A5045 100%);
    border: 1px solid #486155;
    border-bottom: 4px solid #B85D3B;
    border-radius: 18px;
    box-shadow: 0 10px 26px rgba(44, 62, 53, 0.12);
    margin-bottom: 18px;
    animation: clinicalFadeIn 0.35s ease-out;
}
.hero-logo-box {
    display: inline-block;
    background-color: #FAF8F5;
    padding: 8px 18px;
    border-radius: 14px;
    border: 1.5px solid #B85D3B;
    margin-bottom: 12px;
}
.hero-logo-box img {
    max-height: 78px;
    width: auto;
    display: block;
    margin: 0 auto;
}
.hero-badge {
    display: inline-block;
    background-color: rgba(250, 248, 245, 0.1);
    color: #F2D6C9;
    border: 1px solid rgba(242, 214, 201, 0.35);
    padding: 4px 14px;
    border-radius: 50px;
    font-size: 11px;
    font-weight: 600;
    margin-bottom: 8px;
}
.hero-brand {
    font-size: 36px;
    font-weight: 800;
    color: #FAF8F5 !important;
    margin: 0;
}
.hero-title {
    font-size: 18px;
    font-weight: 700;
    color: #E5ECE8 !important;
    margin: 4px 0 6px 0;
}
.hero-desc {
    color: #B9C7C0 !important;
    font-size: 12.5px;
    margin: 0;
}

/* بطاقة التعريف الإرشادية لكل وحدة */
.guide-box {
    background-color: #F3EFEA;
    border: 1px solid #DCD5C9;
    border-right: 4px solid #2C3E35;
    padding: 12px 16px;
    border-radius: 10px;
    margin-bottom: 14px;
    font-size: 13.5px;
    line-height: 1.65;
    color: #222624;
}

.section-header-pill {
    background-color: #EBE5DC;
    color: #2C3E35;
    border-right: 4px solid #B85D3B;
    padding: 6px 14px;
    border-radius: 8px;
    font-size: 14px;
    font-weight: 800;
    margin: 14px 0 8px 0;
}

/* حقول الإدخال */
[data-baseweb="input"], [data-baseweb="base-input"] {
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #DCD5C9 !important;
    direction: LTR !important;
}
[data-baseweb="input"] input {
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    font-weight: 700 !important;
    color: #2C3E35 !important;
    padding-right: 12px !important;
}

/* أزرار الوحدات الإكلينيكية */
div.stButton > button {
    width: 100%;
    border-radius: 12px !important;
    border: 1px solid #DCD5C9 !important;
    background-color: #FFFFFF !important;
    color: #2C3E35 !important;
    padding: 10px 4px !important;
    font-size: 12.5px !important;
    font-weight: 700 !important;
    transition: all 0.2s ease !important;
    box-shadow: 0 2px 5px rgba(44, 62, 53, 0.03) !important;
    min-height: 60px !important;
    line-height: 1.4 !important;
}
div.stButton > button:hover {
    border-color: #B85D3B !important;
    background-color: #2C3E35 !important;
    color: #FAF8F5 !important;
    transform: translateY(-2px);
}

/* أزرار التحميل */
div.stDownloadButton > button {
    background-color: #B85D3B !important;
    color: #FFFFFF !important;
    border: 1px solid #9E4B2D !important;
    border-radius: 12px !important;
    font-weight: 700 !important;
    font-size: 14px !important;
    padding: 12px 16px !important;
}
div.stDownloadButton > button:hover {
    background-color: #9E4B2D !important;
}

/* بطاقات المؤشرات */
[data-testid="stMetric"] {
    background-color: #FFFFFF !important;
    border: 1px solid #E5DFD5 !important;
    border-right: 4px solid #B85D3B !important;
    padding: 12px 14px !important;
    border-radius: 12px !important;
    animation: clinicalFadeIn 0.3s ease-out;
}
[data-testid="stMetricValue"] {
    color: #2C3E35 !important;
    font-weight: 800 !important;
    font-size: 24px !important;
}

.clinical-card {
    background: #FFFFFF;
    border: 1px solid #DCD5C9;
    border-right: 4px solid #B85D3B;
    padding: 12px 14px;
    border-radius: 10px;
    margin-bottom: 8px;
    color: #222624;
    font-size: 13.5px;
    line-height: 1.6;
}

.lvl-header-1 { background-color: #F4DFC8; color: #5C3A18; border: 1px solid #E2C3A3; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }
.lvl-header-2 { background-color: #DCE8D8; color: #25402B; border: 1px solid #B9D1B2; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }
.lvl-header-3 { background-color: #DCE4EE; color: #1E324A; border: 1px solid #B8C8DC; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }

[data-baseweb="tab-list"] { direction: RTL !important; gap: 6px; border-bottom: 1px solid #DCD5C9 !important; }
button[data-baseweb="tab"] { font-family: 'Cairo', sans-serif !important; font-weight: 700 !important; font-size: 12.5px !important; color: #6B7570 !important; }
button[data-baseweb="tab"][aria-selected="true"] { color: #2C3E35 !important; }
[data-baseweb="tab-highlight"] { background-color: #B85D3B !important; height: 3px !important; }

[data-testid="stTable"] { direction: RTL !important; background-color: #FFFFFF !important; border-radius: 10px; border: 1px solid #E5DFD5 !important; }
th, td { text-align: right !important; font-family: 'Cairo', sans-serif !important; font-size: 13px !important; }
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

# محاور تقييم الجاهزية الانتقالية الـ 18 (1 - 5 لكل محور = 90 نقطة)
TRANSITION_AXES = [
    "1. الدرجة الكلية للمعالم النمائية (Overall Milestones)",
    "2. الدرجة الكلية لعوائق التعلم (Overall Barriers)",
    "3. السلوكيات التنافسية وغير الملائمة (Negative Behaviors)",
    "4. مهارات الصف والتعلم الجماعي (Classroom & Group Skills)",
    "5. المهارات الاجتماعية والتفاعل مع الأقران (Social & Peer Play)",
    "6. العمل المستقل وإكمال المهام (Independent Work)",
    "7. التعميم عبر المثيرات والبيئات والأشخاص (Generalization)",
    "8. مدى تنوع وقوة المعززات (Range of Reinforcers)",
    "9. سرعة اكتساب المهارات الجديدة (Skill Acquisition Rate)",
    "10. الاحتفاظ بالمهارات المكتسبة واستدامتها (Retention)",
    "11. التعلم في بيئة طبيعية ومفتوحة (Natural Environment Learning)",
    "12. الاستجابة لتغيير الروتين والمشتتات (Response to Change)",
    "13. الاستجابة دون الاعتماد على التلقين (Spontaneous / Prompt Fading)",
    "14. اللعب التخيلي والرمزي المستقل (Play & Leisure Skills)",
    "15. مهارات العناية بالذات والاستقلالية (Self-Care & Daily Living)",
    "16. مهارات الأمان والسلامة (Safety Skills)",
    "17. التنقل والحركة داخل المبنى التعليمي (Location Transitions)",
    "18. استخدام أدوات التقييم الذاتي وضبط النفس (Self-Management)",
]

# أزواج العرض المزدوج الـ 15 المطابقة لنموذج Paired Stimulus (6 items)
PAIRED_TRIALS_TEMPLATE = [
    (1, "A", "B"),
    (2, "C", "A"),
    (3, "A", "D"),
    (4, "E", "A"),
    (5, "A", "F"),
    (6, "B", "C"),
    (7, "D", "B"),
    (8, "B", "E"),
    (9, "F", "B"),
    (10, "C", "D"),
    (11, "E", "C"),
    (12, "C", "F"),
    (13, "D", "E"),
    (14, "F", "D"),
    (15, "E", "F"),
]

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
    "السلوكيات التنافسية غير الملائمة": 3,
    "التحكم التعليمي والهروب": 4,
    "ضعف عمليات الدافعية (MOs)": 3,
    "الاعتماد على المساعدة والتلقين": 3,
    "المصاداة غير الوظيفية": 2,
    "ضعف ضبط المثير": 2,
    "النشاط الحركي الزائد": 2,
    "ضعف الطلب الوظيفي": 4,
    "ضعف التسمية": 2,
    "ضعف التقليد الحركي": 2,
    "ضعف التقليد الصوتي": 2,
    "ضعف المطابقة البصرية": 1,
    "ضعف مهارات المستمع": 3,
    "ضعف المداخلات الحوارية": 3,
    "ضعف المهارات الاجتماعية": 3,
    "التمرير العشوائي (Scrolling)": 2,
    "ضعف المسح البصري": 1,
    "عدم ثبات التمييز الشرطي": 2,
    "الفشل في التعميم": 3,
    "تطلب التعزيز الفوري": 3,
    "الاعتماد على المعززات المادية": 3,
    "الانتقائية الحسية": 2,
    "سلوكيات التحفيز الذاتي": 2,
    "السلوك القهري والروتين": 2,
}

INITIAL_OBJECTIVES = {
    "Mand": "أن يبادر الطفل بطلب 10 معززات أو أنشطة مختلفة تلقائياً وبشكل وظيفي (بالكلمة أو الإشارة) عند توفر الدافعية (MO) وبدون تلقين لفظي.",
    "Listener": "أن يستجيب الطفل كـ مستمع لتنفيذ 15 تعليمة حركية وتمييز 25 مثيراً بصرياً من بين مصفوفة مشتتات.",
    "Tact": "أن يسمّي الطفل 25 عنصراً وفعلاً مألوفاً في البيئة الطبيعية عند رؤيتها دون تلقين صوتي.",
    "Social": "أن يبادر الطفل بالتفاعل الاجتماعي مع الأقران (المشاركة، تبادل الأدوار، أو متابعة اهتمام القرين) لـ 5 مرات في الجلسة.",
    "Play": "أن ينخرط الطفل في لعب وظيفي وبنائي مستقل ومتنوع لمدة 10 دقائق متواصلة دون سلوكيات نمطية.",
    "Imitation": "أن يقلد الطفل 15 حركة كبرى ودقيقة مع أشياء وبدونها فور عرض النموذج (S^D).",
    "Echoic": "أن يكرر الطفل 20 مقطعاً صوتياً وكلمة ثنائية المقطع بوضوح وتطابق صوتي فور سماعها.",
    "VP-MTS": "أن يطابق الطفل 25 صورة ومجسماً غير متطابق تماماً (Non-identical) ويصنف حسب الفئة.",
    "Vocal": "أن يصدر الطفل 15 تنويعاً صوتياً وكلمة تلقائية وظيفية أثناء اللعب الحر خلال 30 دقيقة.",
    "LRFFC": "أن يختار الطفل العنصر الصحيح من مصفوفة بناءً على وظيفته أو صفته أو فئته لـ 15 مثيراً.",
    "Intraverbal": "أن يجيب الطفل على 15 سؤالاً حوارياً بسيطاً (ماذا، أين، من) ويكمل العبارات المألوفة دون مثير بصري.",
    "Group": "أن يتبع الطفل التعليمات الجماعية والروتين الصفي ضمن مجموعة من 3 أطفال لمدة 15 دقيقة دون هروب.",
    "Linguistic": "أن يستخدم الطفل جملاً مكونة من 3 كلمات تتضمن الصفات والضمائر وحروف الجر بشكل صحيح.",
    "Reading": "أن يطابق الطفل 15 كلمة مكتوبة مع صورها ويميز أصوات الحروف الأساسية.",
    "Writing": "أن ينسخ الطفل اسمه و10 حروف وأشكال هندسية بدقة حركية ضمن السطر.",
    "Math": "أن يطابق الطفل الأرقام (1-10) بالكميات المقابلة ويعدّ الأشياء وظيفياً.",
}

# تهيئة حالة الجلسة
if "selected_tool" not in st.session_state:
  st.session_state.selected_tool = "1. تقييم المعالم النمائية (170)"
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
if "transition_scores" not in st.session_state:
  st.session_state.transition_scores = {ax: 2 for ax in TRANSITION_AXES}
if "trials" not in st.session_state:
  st.session_state.trials = []
if "grid_cells" not in st.session_state:
  st.session_state.grid_cells = {}

# حالة تقييم المعززات (SPA)
if "spa_items_6" not in st.session_state:
  st.session_state.spa_items_6 = {
      "A": "فقاعات الصابون",
      "B": "سيارة ضوئية",
      "C": "مكعبات تركيب",
      "D": "كرة مطاطية",
      "E": "كتاب صوتي",
      "F": "صلصال",
  }
if "spa_paired_choices" not in st.session_state:
  st.session_state.spa_paired_choices = {i: "A" for i in range(1, 16)}
if "spa_top_reinforcers" not in st.session_state:
  st.session_state.spa_top_reinforcers = ["فقاعات الصابون", "سيارة ضوئية"]

# حالة ملحقات التدريب (1 - 5)
if "tracking_items" not in st.session_state:
  st.session_state.tracking_items = [
      {
          "المجال": "الطلب (Mand)",
          "الهدف / المثير (SD)": "طلب ماء / عصير تلقائياً",
          "تاريخ التقديم": "التقييم",
          "نتائج الفحص الأسبوعي": ["Y", "Y"],
          "تاريخ الإتقان": "قيد التدريب",
          "ملاحظات التعميم": "مع الأخصائي والأم",
      },
      {
          "المجال": "التسمية (Tact)",
          "الهدف / المثير (SD)": "ما هذا؟ (تفاحة / سيارة / كرة)",
          "تاريخ التقديم": "2026-12-01",
          "نتائج الفحص الأسبوعي": ["Y", "Y", "Y"],
          "تاريخ الإتقان": "2026-12-10",
          "ملاحظات التعميم": "معمم عبر 3 بيئات",
      },
  ]
if "mastered_items" not in st.session_state:
  st.session_state.mastered_items = [
      "مطابقة الألوان الأساسية (أحمر، أزرق، أصفر)",
      "تقليد التصفيق ورفع اليدين",
      "تسمية: تفاحة، سيارة، كرة",
  ]
if "cumulative_history" not in st.session_state:
  st.session_state.cumulative_history = [
      {"الأسبوع": "خط الأساس", "التاريخ": "2026-11-15", "المهارات المتقنة التراكمية": 12, "ملاحظة": "بداية البرنامج"},
      {"الأسبوع": "أسبوع 1", "التاريخ": "2026-11-22", "المهارات المتقنة التراكمية": 15, "ملاحظة": "انتظام التدريب"},
      {"الأسبوع": "أسبوع 2", "التاريخ": "2026-11-29", "المهارات المتقنة التراكمية": 19, "ملاحظة": "تعميم الطلب"},
      {"الأسبوع": "أسبوع 3", "التاريخ": "2026-12-06", "المهارات المتقنة التراكمية": 24, "ملاحظة": "إتقان 5 أهداف"},
  ]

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

# 3. الترويسة المؤسسية الفخمة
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
    <div class="hero-desc">المرحلة الأولى: التقييمات الإكلينيكية والمعززات • المرحلة الثانية: ملحقات التدريب والمتابعة</div>
</div>
""",
    unsafe_allow_html=True,
)

# 4. شريط تعريف الحالة
col_id, col_age, col_name, col_rnd = st.columns([1.2, 1.2, 1.3, 1.5])
with col_id:
  st.session_state.case_id = st.text_input("رقم الملف", value=st.session_state.case_id)
with col_age:
  st.session_state.chrono_age = st.number_input("العمر (شهور)", 1, 240, st.session_state.chrono_age)
with col_name:
  st.session_state.child_code = st.text_input("رمز الحالة", value=st.session_state.child_code)
with col_rnd:
  st.session_state.eval_round = st.selectbox(
      "دورة التقييم",
      ["التقييم الأول", "التقييم الثاني", "التقييم الثالث", "التقييم الرابع"],
      index=["التقييم الأول", "التقييم الثاني", "التقييم الثالث", "التقييم الرابع"].index(st.session_state.eval_round),
  )

case_id = st.session_state.case_id
chrono_age = st.session_state.chrono_age
child_code = st.session_state.child_code

# 5. التنظيم الهيكلي: أولاً التقييمات الإكلينيكية (4 بطاقات)
st.markdown("<div class='section-header-pill'>المرحلة الأولى: منظومة التقييمات الإكلينيكية وتحديد المعززات</div>", unsafe_allow_html=True)
e1, e2, e3, e4 = st.columns(4)
with e1:
  if st.button("◈ 1. المعالم\n(170 معلماً)"):
    st.session_state.selected_tool = "1. تقييم المعالم النمائية (170)"
with e2:
  if st.button("▣ 2. العوائق\n(24 عائقاً)"):
    st.session_state.selected_tool = "2. تقييم عوائق التعلم (24)"
with e3:
  if st.button("🧭 3. الانتقالية\n(18 محوراً)"):
    st.session_state.selected_tool = "3. تقييم الجاهزية الانتقالية (18)"
with e4:
  if st.button("★ 4. المعززات\n(نماذج SPA)"):
    st.session_state.selected_tool = "4. تقييم المثيرات المفضلة كمعززات (SPA)"

# ثانياً: ملحقات التدريب وبرامج التدخل (6 بطاقات)
st.markdown("<div class='section-header-pill'>المرحلة الثانية: برامج التدخل وملحقات التدريب (1–5)</div>", unsafe_allow_html=True)
t1, t2, t3 = st.columns(3)
with t1:
  if st.button("◎ خطة البرامج (ITP)\n(حد أقصى 5 برامج)"):
    st.session_state.selected_tool = "خطة البرامج التدريبية (ITP)"
with t2:
  if st.button("📑 الملحقات التدريبية\n(نماذج 1 إلى 5)"):
    st.session_state.selected_tool = "ملحقات التدريب والنماذج (1-5)"
with t3:
  if st.button("◩ جمع البيانات DTT\n(تسجيل الجلسة)"):
    st.session_state.selected_tool = "ورقة جمع البيانات DTT"

t4, t5, t6 = st.columns(3)
with t4:
  if st.button("❖ تدريب البطاقات\n(قاعدة 80/20)"):
    st.session_state.selected_tool = "دليل تدريب البطاقات وقاعدة 80/20"
with t5:
  if st.button("⇄ قبلي / بعدي\n(قياس الأثر)"):
    st.session_state.selected_tool = "المقارنة القبلية والبعدية"
with t6:
  if st.button("▤ تقرير الأسرة\nوالأرشفة الرقمية"):
    st.session_state.selected_tool = "تقرير الأسرة وأرشفة الملف"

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
total_transition = sum(st.session_state.transition_scores.values())
today_str = datetime.date.today().strftime("%Y-%m-%d")

def get_placement_recommendation(t_score):
  if t_score <= 35:
    return "التنسيب المنخفض (18 – 35 نقطة): يتطلب تدخلاً سلوكياً مكثفاً فردياً (1:1) في بيئة عالية الضبط والهيكلة للتركيز على المعالم التأسيسية وخفض عوائق التعلم."
  elif t_score <= 60:
    return "التنسيب المتوسط (36 – 60 نقطة): يؤهل الطفل للدمج الجزئي أو الالتحاق بصفوف التمكين والتربية الخاصة الصغيرة، مع مساندة فردية للأنشطة الأكاديمية والاجتماعية المعقدة."
  else:
    return "التنسيب المرتفع (61 – 90 نقطة): جاهزية متقدمة للانتقال نحو الدمج الكامل في الصفوف الاعتيادية (LRE)، مع إمكانية توفير دعم ميسر (Shadow Teacher) أو استشارات دورية فقط."

def get_clinical_findings():
  findings = []
  if clinical_gap >= 18:
    findings.append(f"فجوة نمائية مرتفعة ({clinical_gap} شهراً): الفرق بين العمر الزمني ({chrono_age} شهراً) والعمر التطوري ({dev_age} شهراً) يستوجب برنامج تدخل سلوكي مكثف (25–30 ساعة أسبوعياً).")
  elif clinical_gap > 0:
    findings.append(f"فجوة نمائية متوسطة ({clinical_gap} شهراً): يُوصى بتكثيف التدريب على المهارات المحورية لسد الفجوة النمائية.")
  else:
    findings.append("توافق نمائي جيد: مستوى الأداء الوظيفي متقارب مع العمر الزمني.")

  if (st.session_state.scores["VP-MTS"] - st.session_state.scores["Mand"]) >= 5.0:
    findings.append(f"تباين إجرائي ومهارات معزولة (Splinter Skills): تفوق ملحوظ في الإدراك البصري والمطابقة ({st.session_state.scores['VP-MTS']} من 15) مقابل ضعف حاد في الطلب الوظيفي ({st.session_state.scores['Mand']} من 15)؛ يجب استثمار القوة البصرية كمدخل لتأسيس الطلب.")

  critical_b = [k for k, v in st.session_state.barriers.items() if v >= 3]
  if critical_b:
    findings.append(f"عوائق حرجة (درجة 3–4) في {len(critical_b)} محاور أبرزها ({', '.join(critical_b[:3])}): تتطلب خطة تدخل سلوكي مخصصة (BIP) قبل أو بالتوازي مع تدريس المعالم النمائية.")

  findings.append(f"توصية التنسيب التعليمي (LRE): {get_placement_recommendation(total_transition)}")
  return findings

def init_official_doc(title_text):
  doc = Document()
  if logo_filename and os.path.exists(logo_filename):
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_logo = p_logo.add_run()
    run_logo.add_picture(logo_filename, width=Inches(1.5))
  h = doc.add_heading(title_text, 1)
  h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
  return doc

# =========================================================
# لوحة التحكم الإشرافية الخاصة
# =========================================================
if active == "لوحة التحكم الإشرافية الخاصة":
  if not st.session_state.admin_unlocked:
    st.warning("منطقة مقيدة: هذه اللوحة مخصصة للمشرفة الإكلينيكية غادة فيصل فقط.")
    pin_input = st.text_input("أدخلي رمز الدخول الخاص (PIN):", type="password", placeholder="•••••")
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

    cp_tab1, cp_tab2, cp_tab3 = st.tabs(["1. المعايير السريرية", "2. المؤسسة والكادر", "3. تخصيص الأهداف"])
    with cp_tab1:
      st.session_state.cfg_mastery_pct = st.slider("معيار الإتقان (%)", 70, 100, st.session_state.cfg_mastery_pct, 5)
      st.session_state.cfg_mastery_sessions = st.number_input("عدد استجابات Y المتتالية للإتقان", 1, 10, st.session_state.cfg_mastery_sessions)
      st.session_state.cfg_academic_gate = st.number_input("عتبة النقاط لفتح المجالات الأكاديمية", 30, 150, st.session_state.cfg_academic_gate, 5)
      new_pin = st.text_input("تغيير رمز الدخول السري (PIN):", value=st.session_state.admin_pin, type="password")
      if new_pin and new_pin != st.session_state.admin_pin:
        st.session_state.admin_pin = new_pin
        st.success("تم تحديث رمز الدخول السري.")
    with cp_tab2:
      st.session_state.cfg_clinic_name = st.text_input("المسمى الرسمي للمنظومة:", value=st.session_state.cfg_clinic_name)
      therapists_text = st.text_area("قائمة الأخصائيين المعتمدين:", value="\n".join(st.session_state.cfg_therapists), height=120)
      st.session_state.cfg_therapists = [t.strip() for t in therapists_text.split("\n") if t.strip()]
    with cp_tab3:
      selected_dom_edit = st.selectbox("المجال:", list(st.session_state.cfg_objectives.keys()), format_func=lambda x: DOMAIN_ARABIC_NAMES.get(x, x))
      updated_obj = st.text_area("صياغة الهدف القياسي:", value=st.session_state.cfg_objectives[selected_dom_edit], height=110)
      if st.button("◈ حفظ صياغة الهدف"):
        st.session_state.cfg_objectives[selected_dom_edit] = updated_obj
        st.success("تم الحفظ بنجاح.")

# =========================================================
# 1. تقييم المعالم النمائية (170 معلماً)
# =========================================================
elif active == "1. تقييم المعالم النمائية (170)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>التعريف وآلية التطبيق:</strong> يقيس هذا الركن المهارات اللفظية والتعلمية والاجتماعية عبر <strong>170 معلماً</strong> موزعة على 3 مستويات نمائية (من 0 إلى 48 شهراً). تُمنح <strong>(1)</strong> نقطة للإتقان التام، <strong>(0.5)</strong> للإتقان الجزئي، و<strong>(0)</strong> عند الغياب عبر الملاحظة المباشرة أو الفحص.
      </div>
      """,
      unsafe_allow_html=True,
  )

  tab1, tab2, tab3, tab_grid = st.tabs([
      "المجالات الأساسية (1-6)",
      "الاجتماعية والصوتية (7-11)",
      "الأكاديمية المتقدمة (12-16)",
      "📋 شبكة تسجيل المعالم (1-15)",
  ])
  with tab1:
    c1, c2 = st.columns(2)
    st.session_state.scores["Mand"] = c1.number_input("1. الطلب (Mand من 15)", 0.0, 15.0, st.session_state.scores["Mand"], 0.5)
    st.session_state.scores["Tact"] = c2.number_input("2. التسمية (Tact من 15)", 0.0, 15.0, st.session_state.scores["Tact"], 0.5)
    st.session_state.scores["Listener"] = c1.number_input("3. المستمع (Listener من 15)", 0.0, 15.0, st.session_state.scores["Listener"], 0.5)
    st.session_state.scores["VP-MTS"] = c2.number_input("4. الإدراك البصري والمطابقة (VP-MTS من 15)", 0.0, 15.0, st.session_state.scores["VP-MTS"], 0.5)
    st.session_state.scores["Play"] = c1.number_input("5. اللعب (Play من 15)", 0.0, 15.0, st.session_state.scores["Play"], 0.5)
    st.session_state.scores["Social"] = c2.number_input("6. الاجتماعي (Social من 15)", 0.0, 15.0, st.session_state.scores["Social"], 0.5)

  with tab2:
    c1, c2 = st.columns(2)
    st.session_state.scores["Imitation"] = c1.number_input("7. التقليد الحركي (Imitation من 10)", 0.0, 10.0, st.session_state.scores["Imitation"], 0.5)
    st.session_state.scores["Echoic"] = c2.number_input("8. التقليد الصوتي (Echoic من 10)", 0.0, 10.0, st.session_state.scores["Echoic"], 0.5)
    st.session_state.scores["Vocal"] = c1.number_input("9. السلوك الصوتي التلقائي (Vocal من 5)", 0.0, 5.0, st.session_state.scores["Vocal"], 0.5)
    st.session_state.scores["LRFFC"] = c2.number_input("10. استجابة المستمع حسب الفئة والسمة والوظيفة (LRFFC من 10)", 0.0, 10.0, st.session_state.scores["LRFFC"], 0.5)
    st.session_state.scores["Intraverbal"] = c1.number_input("11. الحوار (Intraverbal من 10)", 0.0, 10.0, st.session_state.scores["Intraverbal"], 0.5)

  with tab3:
    c1, c2 = st.columns(2)
    st.session_state.scores["Group"] = c1.number_input("12. المجموعة والروتين الصفي (Group من 10)", 0.0, 10.0, st.session_state.scores["Group"], 0.5)
    st.session_state.scores["Linguistic"] = c2.number_input("13. البنية اللغوية (Linguistic من 10)", 0.0, 10.0, st.session_state.scores["Linguistic"], 0.5)
    st.session_state.scores["Reading"] = c1.number_input("14. القراءة (Reading من 5)", 0.0, 5.0, st.session_state.scores["Reading"], 0.5)
    st.session_state.scores["Writing"] = c2.number_input("15. الكتابة (Writing من 5)", 0.0, 5.0, st.session_state.scores["Writing"], 0.5)
    st.session_state.scores["Math"] = c1.number_input("16. الرياضيات (Math من 5)", 0.0, 5.0, st.session_state.scores["Math"], 0.5)

  with tab_grid:
    grid_domain = st.selectbox("اختاري المجال لتسجيل معالمه تفصيلياً:", list(DOMAIN_ARABIC_NAMES.keys()), format_func=lambda x: DOMAIN_ARABIC_NAMES[x])
    level_1_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "Imitation", "Echoic", "Vocal"]
    level_2_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "Imitation", "Echoic", "LRFFC", "Intraverbal", "Group", "Linguistic"]
    level_3_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "LRFFC", "Intraverbal", "Group", "Linguistic", "Reading", "Writing", "Math"]

    if grid_domain not in st.session_state.grid_cells:
      st.session_state.grid_cells[grid_domain] = {i: 0.0 for i in range(1, 16)}

    if grid_domain in level_1_domains:
      st.markdown("<div class='lvl-header-1'>المستوى الأول (0–18 شهراً | معالم 1 – 5)</div>", unsafe_allow_html=True)
      cols_l1 = st.columns(5)
      for idx, m_num in enumerate(range(1, 6)):
        with cols_l1[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"معلم {m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    if grid_domain in level_2_domains:
      st.markdown("<div class='lvl-header-2'>المستوى الثاني (18–30 شهراً | معالم 6 – 10)</div>", unsafe_allow_html=True)
      cols_l2 = st.columns(5)
      for idx, m_num in enumerate(range(6, 11)):
        with cols_l2[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"معلم {m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    if grid_domain in level_3_domains:
      st.markdown("<div class='lvl-header-3'>المستوى الثالث (30–48 شهراً | معالم 11 – 15)</div>", unsafe_allow_html=True)
      cols_l3 = st.columns(5)
      for idx, m_num in enumerate(range(11, 16)):
        with cols_l3[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"معلم {m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    grid_sum = sum(st.session_state.grid_cells[grid_domain].values())
    if st.button(f"◈ اعتماد مجموع الشبكة ({grid_sum} نقطة) وتحديث {DOMAIN_ARABIC_NAMES[grid_domain]}"):
      st.session_state.scores[grid_domain] = grid_sum
      st.success("تم التحديث بنجاح!")
      st.rerun()

  m1, m2 = st.columns(2)
  m1.metric("رصيد المعالم النمائية", f"{sum(st.session_state.scores.values())} من 170")
  m2.metric("العمر التطوري التقديري", f"{dev_age} شهراً (فجوة {clinical_gap} ش)")

  m3, m4 = st.columns(2)
  m3.metric("عبء عوائق التعلم", f"{total_barriers} من 96")
  m4.metric("الجاهزية الانتقالية", f"{total_transition} من 90")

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
  ax.set_title(f"Puzzle Clinical Engine | Case {case_id} VB-MAPP Profile ({today_str})", color="#2C3E35", fontweight="bold")
  ax.legend(loc="lower right")
  st.pyplot(fig)

  findings = get_clinical_findings()
  st.markdown("<h4 style='color:#2C3E35; font-weight:800;'>الاستنتاج الإكلينيكي وتحديد الأولويات:</h4>", unsafe_allow_html=True)
  for f in findings:
    st.markdown(f"<div dir='rtl' class='clinical-card'>{f}</div>", unsafe_allow_html=True)

  doc = init_official_doc(f"{st.session_state.cfg_clinic_name} | التقرير السريري الشامل - ملف {case_id}")
  doc.add_paragraph(f"التاريخ: {today_str} | دورة التقييم: {st.session_state.eval_round} | رمز الحالة: {child_code} | العمر الزمني: {chrono_age} شهراً")
  doc.add_paragraph(f"المعالم النمائية: {sum(st.session_state.scores.values())} من 170 (العمر التطوري: {dev_age} شهراً) | عوائق التعلم: {total_barriers} من 96 | الجاهزية الانتقالية: {total_transition} من 90")
  doc.add_heading("الاستنتاجات الإكلينيكية والتوصيات:", 2)
  for f in findings:
    doc.add_paragraph(f, style="List Bullet")
  doc.add_heading("تفصيل الدرجات عبر المجالات الـ 16:", 2)
  for k, v in st.session_state.scores.items():
    doc.add_paragraph(f"{DOMAIN_ARABIC_NAMES[k]}: {v}", style="List Bullet")
  buf = io.BytesIO()
  doc.save(buf)
  st.download_button("📥 تحميل التقرير السريري الثلاثي الرسمي (Word)", data=buf.getvalue(), file_name=f"Puzzle_TriReport_{case_id}_{today_str}.docx", use_container_width=True)

# =========================================================
# 2. تقييم عوائق التعلم (24 عائقاً)
# =========================================================
elif active == "2. تقييم عوائق التعلم (24)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>التعريف وآلية التطبيق:</strong> يفحص هذا القسم <strong>24 عائقاً</strong> سلوكياً ونمائياً على مقياس من (0 إلى 4):<br>
      • <strong>(0–1):</strong> العائق غائب أو في حده الأدنى.<br>
      • <strong>(2):</strong> العائق متوسط التأثير، ويحتاج لتعديل أساليب التدريس وضبط المثيرات.<br>
      • <strong>(3–4):</strong> العائق حرج وشديد، ويتطلب خطة تدخل سلوكي مخصصة (BIP) قبل أو بالتوازي مع تدريس المعالم.
      </div>
      """,
      unsafe_allow_html=True,
  )
  cols = st.columns(2)
  for idx, (b_name, b_val) in enumerate(st.session_state.barriers.items()):
    with cols[idx % 2]:
      st.session_state.barriers[b_name] = st.slider(b_name, 0, 4, b_val, key=f"b_{idx}")

  high_barriers = {k: v for k, v in st.session_state.barriers.items() if v >= 3}
  m1, m2 = st.columns(2)
  m1.metric("إجمالي عبء عوائق التعلم", f"{sum(st.session_state.barriers.values())} من 96")
  m2.metric("العوائق الحرجة (درجة 3–4)", f"{len(high_barriers)} عوائق")

  if high_barriers:
    st.subheader("العوائق الحرجة ذات الأولوية الإكلينيكية المباشرة (3–4):")
    for hb, score in high_barriers.items():
      st.warning(f"**{hb} ({score} من 4):** يتطلب خطة تدخل سلوكي مخصصة (BIP) قبل أو بالتوازي مع تدريس المعالم النمائية.")

# =========================================================
# 3. تقييم الجاهزية الانتقالية (18 محوراً)
# =========================================================
elif active == "3. تقييم الجاهزية الانتقالية (18)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>التعريف وآلية التطبيق:</strong> يمثل هذا التقييم معياراً إكلينيكياً دقيقاً لتحديد التنسيب التعليمي الأنسب ونقل الطفل نحو بيئة تعليمية أقل تقييداً (LRE) عبر <strong>18 محوراً</strong> (من 1 إلى 5 نقاط = 90 نقطة):<br>
      • <strong>(18–35 نقطة):</strong> تدخل سلوكي مكثف فردي (1:1). | <strong>(36–60 نقطة):</strong> دمج جزئي أو صفوف تربية خاصة صغيرة. | <strong>(61–90 نقطة):</strong> جاهزية متقدمة للدمج الكامل.
      </div>
      """,
      unsafe_allow_html=True,
  )
  cols_tr = st.columns(2)
  for idx, ax_name in enumerate(TRANSITION_AXES):
    with cols_tr[idx % 2]:
      st.session_state.transition_scores[ax_name] = st.slider(ax_name, 1, 5, st.session_state.transition_scores[ax_name], key=f"tr_{idx}")

  t_total = sum(st.session_state.transition_scores.values())
  placement_msg = get_placement_recommendation(t_total)

  m1, m2 = st.columns(2)
  m1.metric("درجة الجاهزية الانتقالية الكلية", f"{t_total} من 90")
  level_label = "منخفض (1:1 مكثف)" if t_total <= 35 else ("متوسط (دمج جزئي)" if t_total <= 60 else "مرتفع (دمج كامل LRE)")
  m2.metric("مستوى التنسيب التعليمي", level_label)

  st.markdown(f"<div dir='rtl' class='clinical-card'><strong>قرار التنسيب التعليمي الموصى به:</strong><br>{placement_msg}</div>", unsafe_allow_html=True)

  doc_tr = init_official_doc(f"{st.session_state.cfg_clinic_name} | تقرير الجاهزية الانتقالية والتنسيب (LRE) - ملف {case_id}")
  doc_tr.add_paragraph(f"التاريخ: {today_str} | رمز الحالة: {child_code} | الدرجة الكلية: {t_total} من 90")
  doc_tr.add_paragraph(placement_msg)
  for ax_name, val in st.session_state.transition_scores.items():
    doc_tr.add_paragraph(f"{ax_name}: {val} من 5", style="List Bullet")
  buf_tr = io.BytesIO()
  doc_tr.save(buf_tr)
  st.download_button("📥 تحميل تقرير الجاهزية الانتقالية (Word)", data=buf_tr.getvalue(), file_name=f"Puzzle_Transition_{case_id}_{today_str}.docx", use_container_width=True)

# =========================================================
# 4. تقييم المثيرات المفضلة كمعززات (SPA) – النماذج الأربعة
# =========================================================
elif active == "4. تقييم المثيرات المفضلة كمعززات (SPA)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>دليل تقييم المثيرات المفضلة كمعززات (Stimulus Preference Assessment - SPA):</strong><br>
      إجراءات ممنهجة مبنية على الملاحظة والتجربة لبناء قائمة بالمعززات المحتملة مرتبة هرمياً من الأعلى تفضيلاً <strong>(HP)</strong> إلى المتوسطة <strong>(MP)</strong> فالمنخفضة <strong>(LP)</strong>.<br>
      <strong>تنبيه إكلينيكي:</strong> تجنب الجمع بين الطعام والألعاب في تقييم واحد (لأن الأطفال يختارون الطعام أولاً)، وارتدِ القفازات عند تقييم المأكولات، وتذكّر أن نتائج SPA تحدد <em>«معززات محتملة»</em> يجب اختبار أثرها الفعلي على زيادة السلوك لاحقاً.
      </div>
      """,
      unsafe_allow_html=True,
  )

  spa_t1, spa_t2, spa_t3, spa_t4 = st.tabs([
      "1. العرض المزدوج (6 عناصر)",
      "2. المثير المفرد (حتى 10)",
      "3. الاختيار من متعدد (MSWO/MSW)",
      "4. السلوك الحر (15 دقيقة)",
  ])

  # نموذج 1: التقييم عن طريق العرض الزوجي للمثيرات (Paired Stimulus - 6 items)
  with spa_t1:
    st.markdown(
        """
        <div class='guide-box'>
        <strong>التقديم المزدوج / الاختيار الإجباري (Paired Stimulus - Forced Choice):</strong><br>
        مناسب للمتعلمين القادرين على الاختيار بين عنصرين ولكنهم غير قادرين على مسح مصفوفات كبيرة. يُعرض عنصران معاً في <strong>15 محاولة</strong>، يُسمح للطفل باختيار واحد فقط (15–30 ثانية للعبة أو قطعة صغيرة للطعام) ويُزال الآخر. تُحسب النسبة بالمعادلة: <code>(عدد مرات الاختيار ÷ 5 مرات عرض) × 100%</code>.
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("**تسمية المثيرات الستة (Items A – F):**")
    c_i1, c_i2, c_i3 = st.columns(3)
    st.session_state.spa_items_6["A"] = c_i1.text_input("Item A", value=st.session_state.spa_items_6["A"])
    st.session_state.spa_items_6["B"] = c_i2.text_input("Item B", value=st.session_state.spa_items_6["B"])
    st.session_state.spa_items_6["C"] = c_i3.text_input("Item C", value=st.session_state.spa_items_6["C"])
    c_i4, c_i5, c_i6 = st.columns(3)
    st.session_state.spa_items_6["D"] = c_i4.text_input("Item D", value=st.session_state.spa_items_6["D"])
    st.session_state.spa_items_6["E"] = c_i5.text_input("Item E", value=st.session_state.spa_items_6["E"])
    st.session_state.spa_items_6["F"] = c_i6.text_input("Item F", value=st.session_state.spa_items_6["F"])

    st.markdown("**تسجيل اختيارات المحاولات الـ 15 (مطابق للنموذج الرسمي):**")
    cols_tr_p = st.columns(3)
    for idx, (t_num, opt1, opt2) in enumerate(PAIRED_TRIALS_TEMPLATE):
      with cols_tr_p[idx % 3]:
        label_1 = f"{opt1} ({st.session_state.spa_items_6[opt1]})"
        label_2 = f"{opt2} ({st.session_state.spa_items_6[opt2]})"
        choice = st.selectbox(
            f"محاولة {t_num}: {opt1} مقابل {opt2}",
            [opt1, opt2, "لم يختر"],
            index=[opt1, opt2, "لم يختر"].index(st.session_state.spa_paired_choices.get(t_num, opt1)),
            format_func=lambda x, o1=opt1, o2=opt2: (
                f"{o1}: {st.session_state.spa_items_6[o1]}" if x == o1 else (f"{o2}: {st.session_state.spa_items_6[o2]}" if x == o2 else "لم يختر")
            ),
            key=f"spap_{t_num}",
        )
        st.session_state.spa_paired_choices[t_num] = choice

    # حساب النتائج والنسب المئوية
    counts = {k: list(st.session_state.spa_paired_choices.values()).count(k) for k in ["A", "B", "C", "D", "E", "F"]}
    ranked_paired = sorted(counts.items(), key=lambda x: x[1], reverse=True)

    res_rows = []
    for code, cnt in ranked_paired:
      pct = round((cnt / 5) * 100, 1)
      tier = "عالي التفضيل (HP)" if pct >= 60 else ("متوسط التفضيل (MP)" if pct >= 40 else "منخفض التفضيل (LP)")
      res_rows.append({
          "الرمز": code,
          "المثير": st.session_state.spa_items_6[code],
          "مرات الاختيار (من 5)": cnt,
          "النسبة المئوية": f"{pct}%",
          "التصنيف الهرمي": tier,
      })
    st.table(pd.DataFrame(res_rows))

    # تحديث قائمة المعززات العليا تلقائياً لاستخدامها في الخطط والجلسات
    st.session_state.spa_top_reinforcers = [st.session_state.spa_items_6[c] for c, cnt in ranked_paired[:3] if cnt > 0]

    doc_spa1 = init_official_doc(f"نموذج التقييم بالعرض الزوجي للمثيرات (Paired Stimulus) - ملف {case_id}")
    doc_spa1.add_paragraph(f"Child: {child_code} | Date: {today_str} | الطريقة: (عدد مرات الاختيار ÷ عدد مرات العرض) × 100%")
    for r in res_rows:
      doc_spa1.add_paragraph(f"Item {r['الرمز']} ({r['المثير']}): {r['مرات الاختيار (من 5)']} مرات ({r['النسبة المئوية']}) - {r['التصنيف الهرمي']}")
    buf_spa1 = io.BytesIO()
    doc_spa1.save(buf_spa1)
    st.download_button("📥 تحميل نموذج العرض الزوجي (Word)", data=buf_spa1.getvalue(), file_name=f"SPA_PairedStimulus_{case_id}_{today_str}.docx", use_container_width=True)

  # نموذج 2: عرض المثير بشكل مفرد (Single Stimulus - up to 10 items)
  with spa_t2:
    st.markdown(
        """
        <div class='guide-box'>
        <strong>عرض المثير بشكل مفرد (Single Stimulus – طريقة الاختيار المتتالية):</strong><br>
        مناسب للأطفال غير القادرين على الاختيار بين عنصرين أو الذين يظهرون سلوكاً صعباً عند سحب الألعاب. يُعرض مثير واحد على طاولة فارغة ويُمنح الطفل (3–5 ثوانٍ) للوصول إليه، ثم يُقاس زمن الانخراط (5–10 ثوانٍ أو أكثر) مع تسجيل سلوك الهروب/المشكلة <code>(AR/PB)</code>.
        </div>
        """,
        unsafe_allow_html=True,
    )
    ss_rows = []
    for i in range(1, 7):
      c1, c2, c3, c4 = st.columns([2, 1.5, 1.2, 1.3])
      item_name = c1.text_input(f"المثير {i}", value=st.session_state.spa_items_6.get(chr(64 + i), f"مثير {i}"), key=f"ss_n_{i}")
      resp_type = c2.selectbox("الاستجابة", ["اقترب وانخرط", "لم يقترب", "هروب / مشكلة (AR/PB)"], key=f"ss_r_{i}")
      dur_sec = c3.number_input("المدة (ثانية)", 0, 300, 15 if resp_type == "اقترب وانخرط" else 0, key=f"ss_d_{i}")
      tier_ss = "منخفض (LP)" if resp_type != "اقترب وانخرط" else ("عالي التفضيل (HP)" if dur_sec >= 20 else "متوسط (MP)")
      c4.markdown(f"<div style='padding-top:28px; font-weight:700; font-size:12px;'>{tier_ss}</div>", unsafe_allow_html=True)
      ss_rows.append({"المثير": item_name, "الاستجابة": resp_type, "مدة الانخراط (ث)": dur_sec, "التصنيف": tier_ss})
    st.table(pd.DataFrame(ss_rows))

  # نموذج 3: الاختيار من متعدد بدون استبدال ومع استبدال (MSWO / MSW)
  with spa_t3:
    st.markdown(
        """
        <div class='guide-box'>
        <strong>الاختيار من متعدد (MSWO بدون استبدال / MSW مع استبدال – 5 عناصر):</strong><br>
        تُعرض مصفوفة من 5 عناصر في خط مستقيم ويُطلب من الطفل «اختر واحدة». في <strong>MSWO</strong> لا يُعاد العنصر المختار فتُرتب العناصر حسب مجموع رتب المحاولات (الأقل مجموعاً = الأعلى تفضيلاً HP لأنه اختير أولاً). في <strong>MSW</strong> يُستبدل العنصر المختار مع حجب الرؤية أثناء التبديل.
        </div>
        """,
        unsafe_allow_html=True,
    )
    ms_mode = st.radio("نوع الاختيار من متعدد:", ["بدون استبدال (MSWO - 5 محاولات)", "مع استبدال (MSW)"], horizontal=True)
    items_5 = {k: st.session_state.spa_items_6[k] for k in ["A", "B", "C", "D", "E"]}
    ms_cols = st.columns(5)
    ms_selections = {}
    for idx, t_n in enumerate(range(1, 6)):
      with ms_cols[idx]:
        ms_selections[t_n] = st.selectbox(
            f"محاولة {t_n} ({6 - t_n} عناصر)",
            ["A", "B", "C", "D", "E"],
            index=idx,
            format_func=lambda x: f"{x}: {items_5[x]}",
            key=f"mswo_{t_n}",
        )
    ms_summary = []
    for code, name in items_5.items():
      chosen_trials = [t for t, c in ms_selections.items() if c == code]
      sum_trials = sum(chosen_trials) if chosen_trials else 6
      pct_ms = round((len(chosen_trials) / 5) * 100, 1)
      ms_summary.append({
          "الرمز": code,
          "المثير": name,
          "رتب الاختيار": str(chosen_trials) if chosen_trials else "لم يُختر",
          "مجموع المحاولات": sum_trials,
          "نسبة الاختيار": f"{pct_ms}%",
      })
    st.table(pd.DataFrame(sorted(ms_summary, key=lambda x: x["مجموع المحاولات"])))

  # نموذج 4: ملاحظة السلوك الحر (Free Operant Observation)
  with spa_t4:
    st.markdown(
        """
        <div class='guide-box'>
        <strong>ملاحظة السلوك الحر (Free Operant Observation – 15 دقيقة):</strong><br>
        مناسب للأطفال الذين ينخرطون في سلوك صعب عند أخذ الألعاب المفضلة بعيداً، لأنه <strong>لا يتم إزالة أي عنصر</strong> بعد المشاركة (لا يُطبق مع المأكولات). تُوضع الألعاب في الغرفة ويُراقب الطفل لمدة 15 دقيقة دون توجيه مع تسجيل مدة وعدد مرات التفاعل.
        </div>
        """,
        unsafe_allow_html=True,
    )
    fo_c1, fo_c2, fo_c3 = st.columns(3)
    fo_item = fo_c1.text_input("النشاط / اللعبة المختارة بحرية:", value="المكعبات المغناطيسية")
    fo_min = fo_c2.number_input("إجمالي مدة التفاعل (دقائق من 15):", 0.0, 15.0, 6.5, 0.5)
    fo_freq = fo_c3.number_input("عدد مرات العودة للعنصر:", 0, 50, 4)
    st.metric("نسبة الانخراط الحر من الجلسة", f"{round((fo_min / 15) * 100, 1)}%")

# =========================================================
# المرحلة الثانية - 1: خطة البرامج التدريبية (ITP)
# =========================================================
elif active == "خطة البرامج التدريبية (ITP)":
  st.markdown(
      f"""
      <div class='guide-box'>
      <strong>إرشادات تصميم البرامج التدريبية:</strong> يشير «البرنامج» إلى المجال المستهدف، وتُوصي القاعدة الإكلينيكية بتدريب الطالب على <strong>ما لا يزيد عن 5 برامج نشطة</strong> في المرة الواحدة، مع توظيف المعززات العليا المكتشفة في تقييم SPA: <strong>({', '.join(st.session_state.spa_top_reinforcers)})</strong>.
      </div>
      """,
      unsafe_allow_html=True,
  )

  foundational_keys = ["Mand", "Listener", "Imitation", "Echoic", "Play", "Social", "Tact", "VP-MTS", "Vocal"]
  intermediate_keys = ["LRFFC", "Intraverbal", "Group", "Linguistic"]
  academic_keys = ["Reading", "Writing", "Math"]

  candidates = [(k, st.session_state.scores[k]) for k in foundational_keys if st.session_state.scores[k] < 10.0]
  if len(candidates) < 5:
    candidates += [(k, st.session_state.scores[k]) for k in intermediate_keys if st.session_state.scores[k] < 8.0]
  if total_milestones >= st.session_state.cfg_academic_gate and len(candidates) < 5:
    candidates += [(k, st.session_state.scores[k]) for k in academic_keys]

  priority_domains = sorted(candidates, key=lambda x: x[1])[:5]
  itp_rows = []
  criterion_suffix = f" بمعيار إتقان {st.session_state.cfg_mastery_pct}% عبر {st.session_state.cfg_mastery_sessions} جلسات متتالية والتعميم عبر الأشخاص والبيئات."
  for idx, (dom, sc) in enumerate(priority_domains, 1):
    base_obj = st.session_state.cfg_objectives.get(dom, "")
    itp_rows.append({
        "البرنامج": f"برنامج {idx}: {DOMAIN_ARABIC_NAMES[dom]}",
        "الرصيد": sc,
        "الهدف السلوكي (SMART)": base_obj + criterion_suffix,
    })

  st.table(pd.DataFrame(itp_rows))

  doc_itp = init_official_doc(f"{st.session_state.cfg_clinic_name} | خطة البرامج التدريبية (ITP) - ملف {case_id}")
  doc_itp.add_paragraph(f"المعززات المفضلة المعتمدة في التدريب (HP): {', '.join(st.session_state.spa_top_reinforcers)}")
  for r in itp_rows:
    doc_itp.add_heading(f"{r['البرنامج']} (الرصيد: {r['الرصيد']})", 2)
    doc_itp.add_paragraph(r["الهدف السلوكي (SMART)"])
  buf_itp = io.BytesIO()
  doc_itp.save(buf_itp)
  st.download_button("📥 تحميل خطة البرامج التدريبية المعتمدة (Word)", data=buf_itp.getvalue(), file_name=f"Puzzle_ITP_{case_id}_{today_str}.docx", use_container_width=True)

# =========================================================
# المرحلة الثانية - 2: ملحقات التدريب والنماذج (1 - 5)
# =========================================================
elif active == "ملحقات التدريب والنماذج (1-5)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>تسلسل العمل بعد التقييم وإنتاج الملحقات الخمسة:</strong><br>
      1. تُنقل العناصر المتقنة في التقييم إلى <strong>ملحق (5)</strong>. | 2. تُسجل الأهداف غير المتقنة أو الجزئية (0.5) في <strong>ملحق (2) ورقة تتبع المهارات</strong>. | 3. تُفحص أسبوعياً قبل التدريب في <strong>ملحق (4) (Y/N)</strong>، وعند تحقيق 3 استجابات (Y) متتالية تُرحّل تلقائياً إلى <strong>ملحق (5)</strong> و<strong>ملحق (3) الرسم التراكمي</strong>.
      </div>
      """,
      unsafe_allow_html=True,
  )

  app_t1, app_t2, app_t3, app_t4, app_t5 = st.tabs([
      "ملحق (1): نموذج التقييم",
      "ملحق (2): تتبع المهارات",
      "ملحق (3): الرسم التراكمي",
      "ملحق (4): الفحص الأسبوعي (Y/N)",
      "ملحق (5): العناصر المتقنة (1-100)",
  ])

  with app_t1:
    st.markdown("<div class='guide-box'><strong>ملحق (1) – نموذج تسجيل البيانات الرئيسي:</strong> يوثق درجات الطالب عبر المستويات الثلاثة (الأول 1–5، الثاني 6–10، الثالث 11–15) لدورة التقييم الحالية.</div>", unsafe_allow_html=True)
    df_m1 = pd.DataFrame([
        {
            "المجال": DOMAIN_ARABIC_NAMES[k],
            "المستوى 1 (1-5)": min(5.0, st.session_state.scores[k]),
            "المستوى 2 (6-10)": max(0.0, min(5.0, st.session_state.scores[k] - 5.0)) if k not in ["Vocal", "Reading", "Writing", "Math"] else "-",
            "المستوى 3 (11-15)": max(0.0, st.session_state.scores[k] - 10.0) if k in ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social"] else (st.session_state.scores[k] if k in ["Reading", "Writing", "Math"] else "-"),
            "المجموع": st.session_state.scores[k],
        }
        for k in st.session_state.scores.keys()
    ])
    st.table(df_m1)
    buf_m1 = io.BytesIO()
    with pd.ExcelWriter(buf_m1, engine="openpyxl") as writer:
      df_m1.to_excel(writer, index=False, sheet_name="Appendix_1_Master_Grid")
    st.download_button("📥 تصدير ملحق (1): نموذج تسجيل البيانات (Excel)", data=buf_m1.getvalue(), file_name=f"Appendix1_MasterGrid_{case_id}_{today_str}.xlsx", use_container_width=True)

  with app_t2:
    st.markdown("<div class='guide-box'><strong>ملحق (2) – ورقة تتبع المهارات (Skill Tracking Sheet):</strong> مخصصة لتوثيق المهارات التي يتم العمل عليها حالياً (الجزئية 0.5 أو الأهداف الجديدة) مع تاريخ التقديم وتاريخ الإتقان وتفاصيل التعميم.</div>", unsafe_allow_html=True)
    with st.expander("➕ إضافة هدف جديد إلى ورقة تتبع المهارات", expanded=False):
      new_dom = st.selectbox("البرنامج / المجال:", list(DOMAIN_ARABIC_NAMES.values()), key="trk_dom")
      new_sd = st.text_input("الهدف التدريبي / المثير التمييزي (SD):", placeholder="مثال: ما هذا؟ (قطة)")
      new_intro = st.text_input("تاريخ التقديم (اكتبي 'التقييم' أو التاريخ):", value=today_str)
      new_gen = st.text_input("ملاحظات التعميم (الأشخاص / البيئات):", value="قيد التدريب")
      if st.button("◈ إضافة الهدف لورقة التتبع") and new_sd:
        st.session_state.tracking_items.append({
            "المجال": new_dom,
            "الهدف / المثير (SD)": new_sd,
            "تاريخ التقديم": new_intro,
            "نتائج الفحص الأسبوعي": [],
            "تاريخ الإتقان": "قيد التدريب",
            "ملاحظات التعميم": new_gen,
        })
        st.rerun()

    df_m2 = pd.DataFrame([
        {
            "#": idx + 1,
            "المجال": item["المجال"],
            "Target (الهدف)": item["الهدف / المثير (SD)"],
            "Date Introduced": item["تاريخ التقديم"],
            "Date Mastered": item["تاريخ الإتقان"],
            "التعميم": item["ملاحظات التعميم"],
        }
        for idx, item in enumerate(st.session_state.tracking_items)
    ])
    st.table(df_m2)

    doc_m2 = init_official_doc(f"ملحق (2): ورقة تتبع المهارات (Skill Tracking Sheet) - ملف {case_id}")
    for idx, item in enumerate(st.session_state.tracking_items, 1):
      doc_m2.add_paragraph(f"{idx}. [{item['المجال']}] الهدف: {item['الهدف / المثير (SD)']} | التقديم: {item['تاريخ التقديم']} | الإتقان: {item['تاريخ الإتقان']} | التعميم: {item['ملاحظات التعميم']}")
    buf_m2 = io.BytesIO()
    doc_m2.save(buf_m2)
    st.download_button("📥 تحميل ملحق (2): ورقة تتبع المهارات (Word)", data=buf_m2.getvalue(), file_name=f"Appendix2_SkillTracking_{case_id}_{today_str}.docx", use_container_width=True)

  with app_t3:
    st.markdown("<div class='guide-box'><strong>ملحق (3) – الرسم البياني التراكمي للمهارات المكتسبة:</strong> يوضح التراكم الأسبوعي للمهارات المتقنة بدءاً من خط الأساس (Y-axis) عبر الزمن (X-axis). يجب أن يبقى الخط تصاعدياً أو ثابتاً، وأي انخفاض يشير لمشكلة في الاحتفاظ تستدعي المراجعة.</div>", unsafe_allow_html=True)
    with st.expander("➕ تسجيل نقطة بيانات أسبوعية جديدة", expanded=False):
      wk_lbl = st.text_input("الأسبوع / الفترة الزمنية:", value=f"أسبوع {len(st.session_state.cumulative_history)}")
      cum_val = st.number_input("إجمالي المهارات المتقنة التراكمية (Y-axis):", 0, 500, st.session_state.cumulative_history[-1]["المهارات المتقنة التراكمية"] + 3)
      wk_note = st.selectbox("حالة الأسبوع / ملاحظات:", ["انتظام التدريب", "إتقان أهداف جديدة", "عطلة نهاية أسبوع / إجازة", "غياب الطالب (A)", "لا توجد بيانات (ND)"])
      if st.button("◈ إضافة النقطة للرسم التراكمي"):
        st.session_state.cumulative_history.append({
            "الأسبوع": wk_lbl,
            "التاريخ": today_str,
            "المهارات المتقنة التراكمية": cum_val,
            "ملاحظة": wk_note,
        })
        st.rerun()

    plt.close("all")
    fig_cum, ax_cum = plt.subplots(figsize=(8.5, 4.5))
    fig_cum.patch.set_facecolor("#FFFFFF")
    ax_cum.set_facecolor("#FAF8F5")
    x_labels = [f"{r['الأسبوع']}\n({r['التاريخ']})" for r in st.session_state.cumulative_history]
    y_vals = [r["المهارات المتقنة التراكمية"] for r in st.session_state.cumulative_history]
    ax_cum.plot(x_labels, y_vals, marker="o", color="#2C3E35", linewidth=2.5, markersize=8)
    for i, txt in enumerate(y_vals):
      ax_cum.annotate(f"{txt}", (x_labels[i], y_vals[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontweight="bold", color="#B85D3B")
    ax_cum.set_ylim(0, max(y_vals + [30]) + 10)
    ax_cum.set_ylabel("Cumulative # of Skills Acquired")
    ax_cum.set_title(f"Cumulative Acquisition Graph | Case {case_id}", color="#2C3E35", fontweight="bold")
    ax_cum.grid(True, linestyle=":", alpha=0.6)
    st.pyplot(fig_cum)
    st.table(pd.DataFrame(st.session_state.cumulative_history))

  with app_t4:
    st.markdown("<div class='guide-box'><strong>ملحق (4) – ورقة فحص المهارات الأسبوعية (Probe Data Sheet):</strong> يُجرى الفحص قبل بدء التدريب دون أي مساعدة: <strong>(Y)</strong> استجابة صحيحة خلال 2–3 ثوانٍ، <strong>(N)</strong> خطأ أو تأخر، <strong>(A)</strong> غياب، <strong>(ND)</strong> لا توجد بيانات.</div>", unsafe_allow_html=True)
    for idx, item in enumerate(st.session_state.tracking_items):
      probes_str = " - ".join(item["نتائج الفحص الأسبوعي"]) if item["نتائج الفحص الأسبوعي"] else "لا يوجد فحص بعد"
      st.markdown(f"**{idx + 1}. {item['الهدف / المثير (SD)']}** ({item['المجال']}) | السجل: `{probes_str}` | الحالة: **{item['تاريخ الإتقان']}**")
      p_c1, p_c2, p_c3, p_c4 = st.columns(4)
      if p_c1.button("⭕ Y (صحيح)", key=f"py_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("Y")
        req_y = st.session_state.cfg_mastery_sessions
        if len(item["نتائج الفحص الأسبوعي"]) >= req_y and all(x == "Y" for x in item["نتائج الفحص الأسبوعي"][-req_y:]):
          item["تاريخ الإتقان"] = today_str
          if item["الهدف / المثير (SD)"] not in st.session_state.mastered_items:
            st.session_state.mastered_items.append(item["الهدف / المثير (SD)"])
        st.rerun()
      if p_c2.button("❌ N (خطأ)", key=f"pn_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("N")
        st.rerun()
      if p_c3.button("A (غياب)", key=f"pa_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("A")
        st.rerun()
      if p_c4.button("ND (لا بيانات)", key=f"pnd_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("ND")
        st.rerun()

  with app_t5:
    st.markdown("<div class='guide-box'><strong>ملحق (5) – ملخص العناصر المتقنة (Summary of Mastered Items 1–100):</strong> يجمع كافة العناصر التي أتقنها الطالب في التقييم والتدريب لتجهيز صندوق البطاقات «المعروفة» (قاعدة 80/20).</div>", unsafe_allow_html=True)
    new_m_item = st.text_input("إضافة عنصر متقن يدوياً من التقييم:", placeholder="اكتبي المهارة أو البطاقة المتقنة...")
    if st.button("◈ إضافة إلى ملخص العناصر المتقنة") and new_m_item:
      st.session_state.mastered_items.append(new_m_item)
      st.rerun()

    df_m5 = pd.DataFrame([{"الرقم (1-100)": i + 1, "العنصر / المهارة المتقنة (Mastered Target)": m} for i, m in enumerate(st.session_state.mastered_items)])
    st.table(df_m5)

    doc_m5 = init_official_doc(f"ملحق (5): ملخص العناصر المتقنة (Summary of Mastered Items) - ملف {case_id}")
    doc_m5.add_paragraph(f"Student: {child_code} | Date: {today_str} | Total Mastered: {len(st.session_state.mastered_items)} / 100")
    for i, m in enumerate(st.session_state.mastered_items, 1):
      doc_m5.add_paragraph(f"{i}. {m}")
    buf_m5 = io.BytesIO()
    doc_m5.save(buf_m5)
    st.download_button("📥 تحميل ملحق (5): ملخص العناصر المتقنة (Word)", data=buf_m5.getvalue(), file_name=f"Appendix5_MasteredItems_{case_id}_{today_str}.docx", use_container_width=True)

# =========================================================
# المرحلة الثانية - 3: ورقة جمع البيانات DTT
# =========================================================
elif active == "ورقة جمع البيانات DTT":
  st.markdown(
      f"""
      <div class='guide-box'>
      <strong>التعريف وآلية التطبيق:</strong> أداة تسجيل فوري للمحاولات المنفصلة أثناء الجلسة الفردية، مع تذكير بالمعززات العليا المعتمدة للطالب: <strong>({', '.join(st.session_state.spa_top_reinforcers)})</strong>.
      </div>
      """,
      unsafe_allow_html=True,
  )
  therapist_name = st.selectbox("الأخصائي المنفذ للجلسة:", st.session_state.cfg_therapists)
  target_skill = st.text_input("الهدف التدريبي في الجلسة", value="الطلب الوظيفي (Mand) لـ 5 معززات")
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
    m1, m2 = st.columns(2)
    m1.metric("إجمالي المحاولات", total_t)
    m2.metric("نسبة الاستقلالية", f"{mastery_pct}% (المعيار ≥{st.session_state.cfg_mastery_pct}%)")
    st.write("سجل المحاولات:", " | ".join(st.session_state.trials))

# =========================================================
# المرحلة الثانية - 4: دليل تدريب البطاقات وقاعدة 80/20
# =========================================================
elif active == "دليل تدريب البطاقات وقاعدة 80/20":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>دليل تنظيم الجلسة والبطاقات التعليمية:</strong> لضمان طلاقة الأداء ومنع الإحباط أو فقدان السيطرة التعليمية أثناء التدريب، يُرجى الالتزام بضوابط عرض البطاقات وضبط البيئة.
      </div>
      """,
      unsafe_allow_html=True,
  )
  proto = st.selectbox(
      "اختاري الدليل التنفيذي:",
      [
          "1. تدريب البطاقات وقاعدة 80/20 وتنظيم الحقائب",
          "2. ضبط البيئة وتقديم المعززات أثناء الجلسة",
          "3. بروتوكول الانتظار الوظيفي (Waiting Protocol)",
          "4. بروتوكول قبول الرفض والتوقف (Accepting 'No')",
      ],
  )
  if "80/20" in proto:
    st.markdown("""
        * **قاعدة 80/20:** امزج **80%** بطاقات «معروفة/متقنة» (من ملحق 5) مع **20%** أهداف جديدة قيد التدريب للحفاظ على الزخم السلوكي.
        * **الفصل والتنظيم:** تُحفظ الأهداف قيد التدريب في كيس بسحّاب مستقل وعليه حرف **(T)** والحرف الأول من اسم الطالب، منفصلاً عن صندوق البطاقات المتقنة.
        * **البدء والتتبع:** ابدأ البطاقات من الأمام للخلف وضع إشارة «ابدأ من هنا» على البطاقة الأولى، واحتفظ بصور المطابقة في أكياس منفصلة.
        * **البيئة الطبيعية (NET):** لا تُنشئ بطاقات لمهام مثل تجميع الألغاز أو القفز على الترامبولين؛ بل تُمارس في أوقات اللعب الحر والبيئة الطبيعية.
        """)
  elif "ضبط البيئة" in proto:
    st.markdown("""
        * جهّز جميع المواد والبطاقات قبل إحضار الطالب إلى الجلسة لتجنب السلوكيات المشكلة وفقدان السيطرة التعليمية.
        * اجعل المعززات جاهزة في متناول يدك (لا في متناول الطالب)، وتأكد من قيمتها ودافعية الطالب لها.
        * لا تُقدّم أي تعزيز إذا كان الطالب منخرطاً في سلوك مشكل.
        * تأكد من ملاءمة الطاولة وجلوس الطالب بوضعية تتيح له رؤية المواد بوضوح وتسمح لك بالوصول المريح لتقديم المساعدة الجسدية عند الحاجة.
        """)
  elif "الانتظار" in proto:
    st.markdown("1. البدء بمدة انتظار قصيرة (2–3 ثوانٍ) بعد الطلب.\n2. استخدام بطاقة 'انتظر' مع عدّ تنازلي هادئ.\n3. التعزيز التفاضلي (DRO) عند الهدوء والتدرج إلى 30 ثانية.")
  else:
    st.markdown("1. تقديم بديل محبب مباشرة مع كلمة (لا).\n2. التعزيز الفوري للتقبل خلال ثانيتين.\n3. استخدام مؤقت بصري قبل انتهاء النشاط بـ 10 ثوانٍ.")

# =========================================================
# المرحلة الثانية - 5: المقارنة القبلية والبعدية
# =========================================================
elif active == "المقارنة القبلية والبعدية":
  st.markdown("<div class='guide-box'><strong>التعريف:</strong> قياس التقدم التعليمي للطالب بين بداية العام الدراسي (خط الأساس Baseline) ونهايته عبر المقارنة البصرية والرقمية للمجالات الـ 16.</div>", unsafe_allow_html=True)
  with st.expander("تعديل درجات التقييم القبلي (Baseline)", expanded=False):
    cols_pre = st.columns(2)
    for idx, k in enumerate(st.session_state.pre_scores.keys()):
      max_v = 15.0 if k in ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social"] else (10.0 if k in ["Imitation", "Echoic", "LRFFC", "Intraverbal", "Group", "Linguistic"] else 5.0)
      with cols_pre[idx % 2]:
        st.session_state.pre_scores[k] = st.number_input(f"قبلي: {DOMAIN_ARABIC_NAMES[k]}", 0.0, max_v, st.session_state.pre_scores[k], 0.5, key=f"pre_{k}")

  delta_pts = round(total_milestones - pre_total_milestones, 1)
  delta_age = dev_age - pre_dev_age
  m1, m2 = st.columns(2)
  m1.metric("تطور رصيد المعالم", f"{total_milestones} من 170", delta=f"{delta_pts:+.1f} نقطة")
  m2.metric("نمو العمر التطوري", f"{dev_age} شهراً", delta=f"{delta_age:+d} شهور")

  plt.close("all")
  fig_cmp, ax_cmp = plt.subplots(figsize=(9, 7))
  fig_cmp.patch.set_facecolor("#FFFFFF")
  ax_cmp.set_facecolor("#FAF8F5")
  domains_list = list(st.session_state.scores.keys())[::-1]
  y_pos = np.arange(len(domains_list))
  ax_cmp.barh(y_pos - 0.18, [st.session_state.pre_scores[k] for k in domains_list], height=0.36, color="#B8B0A4", label="القبلي (Pre)")
  ax_cmp.barh(y_pos + 0.18, [st.session_state.scores[k] for k in domains_list], height=0.36, color="#2C3E35", label="البعدي (Post)")
  ax_cmp.set_yticks(y_pos)
  ax_cmp.set_yticklabels(domains_list)
  ax_cmp.set_xlim(0, 16)
  ax_cmp.spines["top"].set_visible(False)
  ax_cmp.spines["right"].set_visible(False)
  ax_cmp.legend(loc="lower right")
  st.pyplot(fig_cmp)

# =========================================================
# المرحلة الثانية - 6: تقرير الأسرة وأرشفة الملف
# =========================================================
elif active == "تقرير الأسرة وأرشفة الملف":
  st.markdown("<div class='guide-box'><strong>التعريف:</strong> توليد ملخص مبسط لمشاركته مع الأسرة، وحفظ/استرجاع الملف الرقمي الشامل للحالة بكافة تقييماتها وملحقاتها.</div>", unsafe_allow_html=True)
  strongest = sorted(st.session_state.scores.items(), key=lambda x: x[1], reverse=True)[:3]
  weakest = sorted([(k, v) for k, v in st.session_state.scores.items() if k in ["Mand", "Listener", "Social", "Play", "Tact", "Imitation"]], key=lambda x: x[1])[:3]
  report_text = f"""
عزيزي ولي أمر الطفل ({child_code})، تحية طيبة وبعد،

بناءً على التقييم السلوكي الشامل الذي أُجري للطفل عبر منظومة (بازل) بتاريخ {today_str} ({st.session_state.eval_round})، نشارككم ملخص النتائج وأولويات المرحلة القادمة:

1. أبرز نقاط القوة لدى طفلكم حالياً:
يُظهر الطفل تميزاً في مهارات ({DOMAIN_ARABIC_NAMES[strongest[0][0]]})، ({DOMAIN_ARABIC_NAMES[strongest[1][0]]})، و({DOMAIN_ARABIC_NAMES[strongest[2][0]]}).

2. البرامج التأسيسية ذات الأولوية في المرحلة القادمة:
سنركز على تنمية مهارات ({DOMAIN_ARABIC_NAMES[weakest[0][0]]})، ({DOMAIN_ARABIC_NAMES[weakest[1][0]]})، و({DOMAIN_ARABIC_NAMES[weakest[2][0]]}) وتعميمها في المنزل والمركز.

3. المعززات المفضلة التي تحفز الطفل أثناء التدريب:
({', '.join(st.session_state.spa_top_reinforcers)}).

4. توصية البيئة التعليمية والتنسيب:
{get_placement_recommendation(total_transition)}

مع خالص التقدير،
غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)
"""
  st.text_area("نص تقرير الأسرة الجاهز:", value=report_text.strip(), height=280)

  st.divider()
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
      "transition_scores": st.session_state.transition_scores,
      "spa_items_6": st.session_state.spa_items_6,
      "spa_paired_choices": st.session_state.spa_paired_choices,
      "tracking_items": st.session_state.tracking_items,
      "mastered_items": st.session_state.mastered_items,
      "cumulative_history": st.session_state.cumulative_history,
  }
  json_str = json.dumps(case_payload, ensure_ascii=False, indent=2)
  st.download_button(label=f"◫ حفظ وتنزيل ملف الحالة الشامل رقم ({case_id})", data=json_str.encode("utf-8"), file_name=f"Puzzle_FullCase_{case_id}_{today_str}.json", mime="application/json", use_container_width=True)

  uploaded_case = st.file_uploader("استرجاع ملف حالة محفوظ سابقاً (.json):", type=["json"])
  if uploaded_case is not None:
    try:
      loaded_data = json.load(uploaded_case)
      if st.button("◈ تحميل كافة بيانات الحالة والملحقات الآن"):
        st.session_state.case_id = loaded_data.get("case_id", "4180")
        st.session_state.chrono_age = loaded_data.get("chrono_age", 48)
        st.session_state.child_code = loaded_data.get("child_code", "أ. م.")
        st.session_state.scores = loaded_data.get("scores", DEFAULT_SCORES.copy())
        st.session_state.pre_scores = loaded_data.get("pre_scores", DEFAULT_PRE_SCORES.copy())
        st.session_state.barriers = loaded_data.get("barriers", DEFAULT_BARRIERS.copy())
        st.session_state.transition_scores = loaded_data.get("transition_scores", {ax: 2 for ax in TRANSITION_AXES})
        st.session_state.spa_items_6 = loaded_data.get("spa_items_6", st.session_state.spa_items_6)
        st.session_state.tracking_items = loaded_data.get("tracking_items", [])
        st.session_state.mastered_items = loaded_data.get("mastered_items", [])
        st.session_state.cumulative_history = loaded_data.get("cumulative_history", [])
        st.success("تم استرجاع ملف الحالة وكافة التقييمات والملحقات بنجاح!")
        st.rerun()
    except Exception:
      st.error("تعذر قراءة الملف.")

# =========================================================
# تذييل الصفحة + بوابة الإدارة الإشرافية الخاصة
# =========================================================
st.divider()
f_col1, f_col2 = st.columns([4, 1])
with f_col1:
  st.markdown("<div style='font-size:12px; color:#6B7570; padding-top:8px;'>منظومة بازل الإكلينيكية • جميع الحقوق محفوظة لإشراف أ. غادة فيصل</div>", unsafe_allow_html=True)
with f_col2:
  if st.button("⚙", help="لوحة التحكم الخاصة"):
    st.session_state.selected_tool = "لوحة التحكم الإشرافية الخاصة"
    st.rerun()
