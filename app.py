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
    page_title="بازل | منظومة الاستدلال السلوكي والتدخل الإكلينيكي",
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

ALL_MODULES_META = [
    {
        "id": "1. تقييم المعالم النمائية (170)",
        "stage": "eval",
        "stage_ar": "التقييمات الإكلينيكية",
        "title": "1. تقييم المعالم النمائية (170 معلماً)",
        "sub": "المستويات الثلاثة والشبكة التفصيلية",
    },
    {
        "id": "2. تقييم عوائق التعلم (24)",
        "stage": "eval",
        "stage_ar": "التقييمات الإكلينيكية",
        "title": "2. تقييم عوائق التعلم (24 عائقاً)",
        "sub": "تحديد أولويات التدخل السلوكي (BIP)",
    },
    {
        "id": "3. تقييم الجاهزية الانتقالية (18)",
        "stage": "eval",
        "stage_ar": "التقييمات الإكلينيكية",
        "title": "3. تقييم الجاهزية الانتقالية (18 محوراً)",
        "sub": "تحديد التنسيب التعليمي (LRE)",
    },
    {
        "id": "4. تقييم المثيرات المفضلة كمعززات (SPA)",
        "stage": "eval",
        "stage_ar": "التقييمات الإكلينيكية",
        "title": "4. تقييم المعززات (SPA)",
        "sub": "المفرد، المزدوج، المتعدد، والسلوك الحر",
    },
    {
        "id": "5. خطة البرامج التدريبية (ITP)",
        "stage": "train",
        "stage_ar": "برامج التدريب والملحقات",
        "title": "5. خطة البرامج التدريبية (ITP)",
        "sub": "ترتيب الأولويات وبناء البرامج النشطة",
    },
    {
        "id": "6. التدريب (DTT / DTI) وتصحيح الأخطاء",
        "stage": "train",
        "stage_ar": "برامج التدريب والملحقات",
        "title": "6. التدريب (DTT / DTI) وتصحيح الأخطاء",
        "sub": "المساعدات، الاقتران، المراحل، ونموذج 10 محاولات",
    },
    {
        "id": "7. ملحقات التدريب والنماذج (1-5)",
        "stage": "train",
        "stage_ar": "برامج التدريب والملحقات",
        "title": "7. ملحقات التدريب الرسمية (1 – 5)",
        "sub": "التتبع، الرسم التراكمي، الفحص Y/N، المتقن",
    },
    {
        "id": "8. المقارنة القبلية والبعدية",
        "stage": "train",
        "stage_ar": "برامج التدريب والملحقات",
        "title": "8. المقارنة القبلية والبعدية",
        "sub": "قياس الأثر النمائي بين بداية ونهاية العام",
    },
    {
        "id": "9. تقرير الأسرة وأرشفة الملف",
        "stage": "train",
        "stage_ar": "برامج التدريب والملحقات",
        "title": "9. تقرير الأسرة والأرشفة الرقمية",
        "sub": "تصدير ملخص الأسرة وحفظ ملف الحالة",
    },
]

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
  st.session_state.selected_tool = "القائمة الرئيسية"
if "menu_drawer_open" not in st.session_state:
  st.session_state.menu_drawer_open = False
if "case_id" not in st.session_state:
  st.session_state.case_id = "PZ-4180"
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
if "transition_scores" not in st.session_state:
  st.session_state.transition_scores = {ax: 2 for ax in TRANSITION_AXES}
if "grid_cells" not in st.session_state:
  st.session_state.grid_cells = {}

# سجل الحالات السري الخاص بالمشرفة فقط
if "student_registry" not in st.session_state:
  st.session_state.student_registry = {
      "PZ-4180": {
          "full_name": "أحمد محمد (نموذج تجريبي)",
          "initials": "أ. م.",
          "age_months": 48,
          "guardian": "والد الطالب",
          "notes": "ملف قيد المتابعة الإكلينيكية",
      },
      "PZ-4181": {
          "full_name": "سارة خالد (نموذج تجريبي)",
          "initials": "س. خ.",
          "age_months": 36,
          "guardian": "والدة الطالبة",
          "notes": "بداية التقييم الأولي",
      },
  }
if "reveal_real_name_in_reports" not in st.session_state:
  st.session_state.reveal_real_name_in_reports = False

# ألوان الصورة المعتمدة (Scientific Editorial Palette: Deep Slate Indigo + Warm Coral + Warm Alabaster)
if "admin_unlocked" not in st.session_state:
  st.session_state.admin_unlocked = False
if "admin_pin" not in st.session_state:
  st.session_state.admin_pin = "14574"
if "cfg_primary_color" not in st.session_state:
  st.session_state.cfg_primary_color = "#1B2A4A"  # الأزرق الأردوازي العميق من الصورة
if "cfg_accent_color" not in st.session_state:
  st.session_state.cfg_accent_color = "#E87A5D"  # المرجاني الدافئ من الصورة
if "cfg_bg_color" not in st.session_state:
  st.session_state.cfg_bg_color = "#F7F5F0"  # العاجي الدافئ الناعم من الصورة
if "cfg_hover_color" not in st.session_state:
  st.session_state.cfg_hover_color = "#EEF1F8"  # الأزرق الثلجي البارد للتمرير
if "cfg_enabled_modules" not in st.session_state:
  st.session_state.cfg_enabled_modules = {m["id"]: True for m in ALL_MODULES_META}
if "cfg_max_programs" not in st.session_state:
  st.session_state.cfg_max_programs = 5
if "cfg_mastery_pct" not in st.session_state:
  st.session_state.cfg_mastery_pct = 80
if "cfg_mastery_sessions" not in st.session_state:
  st.session_state.cfg_mastery_sessions = 3
if "cfg_academic_gate" not in st.session_state:
  st.session_state.cfg_academic_gate = 75
if "cfg_clinic_name" not in st.session_state:
  st.session_state.cfg_clinic_name = "منظومة الاستدلال السلوكي والتدخل الإكلينيكي"
if "cfg_supervisor_badge" not in st.session_state:
  st.session_state.cfg_supervisor_badge = "غادة فيصل • محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)"
if "cfg_therapists" not in st.session_state:
  st.session_state.cfg_therapists = [
      "إشراف مباشر: غادة فيصل (IBA / QASP-S)",
      "أخصائي تحليل سلوك 1",
      "أخصائي تحليل سلوك 2",
  ]
if "cfg_objectives" not in st.session_state:
  st.session_state.cfg_objectives = INITIAL_OBJECTIVES.copy()

# بقية حالات البيانات
if "dtt_block_trials" not in st.session_state:
  st.session_state.dtt_block_trials = [
      {"المحاولة": i, "الاستجابة": "C", "نوع المساعدة": "-", "ملاحظات": ""}
      for i in range(1, 11)
  ]
if "dtt_session_notes" not in st.session_state:
  st.session_state.dtt_session_notes = ""
if "dtt_next_step" not in st.session_state:
  st.session_state.dtt_next_step = "الانتقال إلى MT2 مع مشتت غير معروف"
if "dtt_dc_status" not in st.session_state:
  st.session_state.dtt_dc_status = False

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
      {"الأسبوع": "أسبوع 1", "التاريخ": "2026-11-01", "المهارات المتقنة التراكمية": 2, "الحالة": "اعتيادي", "ملاحظة": "إتقان هدفين"},
      {"الأسبوع": "أسبوع 2", "التاريخ": "2026-11-08", "المهارات المتقنة التراكمية": 5, "الحالة": "اعتيادي", "ملاحظة": "إتقان 3 أهداف جديدة"},
      {"الأسبوع": "أسبوع 3", "التاريخ": "2026-11-15", "المهارات المتقنة التراكمية": None, "الحالة": "غياب أسبوع كامل (Break)", "ملاحظة": "غياب الطالب - كسر خط البيانات"},
      {"الأسبوع": "أسبوع 4", "التاريخ": "2026-11-22", "المهارات المتقنة التراكمية": 9, "الحالة": "اعتيادي", "ملاحظة": "العودة وإتقان 4 أهداف"},
      {"الأسبوع": "أسبوع 5", "التاريخ": "2026-11-29", "المهارات المتقنة التراكمية": 9, "الحالة": "حضور جزئي (Plateau)", "ملاحظة": "حضر جلسة واحدة من 3"},
  ]

# 2. CSS المستوحى من الصورة (Top App Bar + Circular Hero + Breadcrumb + Editorial Typography)
p_col = st.session_state.cfg_primary_color
a_col = st.session_state.cfg_accent_color
bg_col = st.session_state.cfg_bg_color
hov_col = st.session_state.cfg_hover_color

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');

@keyframes editorialFade {{
    from {{ opacity: 0; transform: translateY(5px); }}
    to {{ opacity: 1; transform: translateY(0); }}
}}

html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    background-color: #FFFFFF !important;
    color: {p_col} !important;
}}

#MainMenu, footer, header {{visibility: hidden;}}

label, p, h1, h2, h3, h4, h5, h6, .stMarkdown, [data-testid="stWidgetLabel"] {{
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    color: {p_col} !important;
}}

[data-baseweb="select"], [data-baseweb="select"] > div, [data-baseweb="popover"],
ul[role="listbox"], li[role="option"], [data-testid="stSelectbox"] div {{
    direction: RTL !important;
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
}}
[data-baseweb="select"] > div {{
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #E2E6F0 !important;
}}

/* الشريط العلوي المؤسسي المطابق للصورة (Top App Bar) */
.top-navbar {{
    background-color: {p_col};
    color: #FFFFFF;
    padding: 14px 20px;
    border-radius: 14px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
    box-shadow: 0 4px 14px rgba(27, 42, 74, 0.14);
}}
.top-navbar-brand {{
    font-size: 20px;
    font-weight: 800;
    color: #FFFFFF !important;
    letter-spacing: -0.3px;
}}
.top-navbar-sub {{
    font-size: 11.5px;
    color: #CBD5E1 !important;
    font-weight: 600;
}}

/* بطاقة الشعار الدائرية الدافئة المطابقة للصورة (Hero Visual Showcase) */
.editorial-hero-card {{
    background: radial-gradient(circle at center, #FFFFFF 0%, {bg_col} 100%);
    border: 1px solid #EAE6DF;
    border-radius: 18px;
    padding: 24px 16px 20px 16px;
    text-align: center !important;
    margin-bottom: 14px;
    animation: editorialFade 0.35s ease-out;
}}
.circular-logo-ring {{
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 144px;
    height: 144px;
    border-radius: 50%;
    background-color: #FFFFFF;
    border: 2px solid {p_col};
    box-shadow: 0 0 0 6px rgba(232, 122, 93, 0.14), 0 10px 24px rgba(27, 42, 74, 0.08);
    padding: 16px;
    margin-bottom: 14px;
}}
.circular-logo-ring img {{
    max-width: 100%;
    max-height: 100%;
    object-fit: contain;
}}

/* شارة التصنيف المطابقة للصورة (Category Pill Badge) */
.category-pill {{
    display: inline-block;
    background-color: #EEF1F8;
    color: #3B4D80 !important;
    padding: 4px 14px;
    border-radius: 50px;
    font-size: 12px;
    font-weight: 700;
    margin-bottom: 8px;
}}

.editorial-main-title {{
    font-size: 26px;
    font-weight: 800;
    color: {p_col} !important;
    line-height: 1.35;
    margin: 4px 0 8px 0;
    text-align: center !important;
}}

/* شريط المسار (Breadcrumb) المطابق للصورة */
.breadcrumb-bar {{
    font-size: 12.5px;
    color: #64748B;
    padding: 6px 4px;
    margin-bottom: 10px;
    border-bottom: 1px solid #F1F5F9;
}}
.breadcrumb-bar span {{
    color: {p_col};
    font-weight: 700;
}}

/* بطاقة المشرف بالصورة الرمزية الدائرية المطابقة للصورة (Author Meta Row) */
.author-meta-row {{
    display: flex;
    align-items: center;
    gap: 12px;
    background-color: {bg_col};
    border: 1px solid #EAE6DF;
    border-radius: 14px;
    padding: 10px 14px;
    margin-bottom: 16px;
}}
.author-avatar {{
    width: 40px;
    height: 40px;
    border-radius: 50%;
    background-color: #EEF1F8;
    color: {p_col};
    font-weight: 800;
    font-size: 14px;
    display: flex;
    align-items: center;
    justify-content: center;
    border: 1.5px solid {a_col};
    flex-shrink: 0;
}}

/* القائمة المنسدلة الرئيسية (Navigation Drawer Box) */
.drawer-panel {{
    background-color: {bg_col};
    border: 1px solid #E2DDD5;
    border-top: 3px solid {a_col};
    border-radius: 16px;
    padding: 16px;
    margin-bottom: 18px;
    box-shadow: 0 12px 28px rgba(27, 42, 74, 0.08);
    animation: editorialFade 0.25s ease-out;
}}

.guide-box {{
    background-color: {bg_col};
    border: 1px solid #E6E2DA;
    border-right: 4px solid {a_col};
    padding: 13px 16px;
    border-radius: 12px;
    margin-bottom: 14px;
    font-size: 13.5px;
    line-height: 1.7;
    color: {p_col};
}}

.section-header-pill {{
    background-color: #EEF1F8;
    color: {p_col};
    border-right: 4px solid {a_col};
    padding: 8px 16px;
    border-radius: 10px;
    font-size: 14px;
    font-weight: 800;
    margin: 16px 0 10px 0;
}}

[data-baseweb="input"], [data-baseweb="base-input"] {{
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #E2E6F0 !important;
    direction: LTR !important;
}}
[data-baseweb="input"] input {{
    text-align: right !important;
    font-family: 'Cairo', sans-serif !important;
    font-weight: 700 !important;
    color: {p_col} !important;
    padding-right: 12px !important;
}}

/* أزرار الوحدات والتنقل - ألوان باردة واضحة القراءة */
div.stButton > button {{
    width: 100%;
    border-radius: 12px !important;
    border: 1px solid #DCE2EE !important;
    background-color: #FFFFFF !important;
    color: {p_col} !important;
    padding: 11px 10px !important;
    font-size: 13px !important;
    font-weight: 700 !important;
    transition: all 0.18s ease !important;
    box-shadow: 0 2px 6px rgba(27, 42, 74, 0.03) !important;
    min-height: 48px !important;
    line-height: 1.45 !important;
}}
div.stButton > button:hover {{
    border-color: {p_col} !important;
    background-color: {hov_col} !important;
    color: {p_col} !important;
    transform: translateY(-1px);
}}
div.stButton > button:active,
div.stButton > button:focus,
div.stButton > button:focus:not(:active) {{
    border-color: {a_col} !important;
    background-color: #E3E8F4 !important;
    color: {p_col} !important;
    outline: none !important;
}}
div.stButton > button p, div.stButton > button span, div.stButton > button div {{
    color: {p_col} !important;
}}

div.stDownloadButton > button {{
    background-color: {a_col} !important;
    color: #FFFFFF !important;
    border: none !important;
    border-radius: 12px !important;
    font-weight: 700 !important;
    font-size: 14px !important;
    padding: 13px 18px !important;
    box-shadow: 0 4px 14px rgba(232, 122, 93, 0.25) !important;
}}
div.stDownloadButton > button p, div.stDownloadButton > button span {{
    color: #FFFFFF !important;
}}

[data-testid="stMetric"] {{
    background-color: {bg_col} !important;
    border: 1px solid #EAE6DF !important;
    border-top: 3px solid {a_col} !important;
    padding: 14px 16px !important;
    border-radius: 14px !important;
}}
[data-testid="stMetricValue"] {{
    color: {p_col} !important;
    font-weight: 800 !important;
    font-size: 23px !important;
}}

.clinical-card {{
    background: #FFFFFF;
    border: 1px solid #E2E6F0;
    border-right: 4px solid {a_col};
    padding: 14px 16px;
    border-radius: 12px;
    margin-bottom: 10px;
    color: {p_col};
    font-size: 13.5px;
    line-height: 1.65;
}}

.lvl-header-1 {{ background-color: #FCECE8; color: #8A3A24; border: 1px solid #F5C6B8; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }}
.lvl-header-2 {{ background-color: #EEF1F8; color: #1B2A4A; border: 1px solid #CFD8EB; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }}
.lvl-header-3 {{ background-color: #E6F0EC; color: #1D4A3A; border: 1px solid #C2DDD3; padding: 7px; border-radius: 8px; font-weight: 800; text-align: center; margin: 8px 0; }}

[data-baseweb="tab-list"] {{ direction: RTL !important; gap: 6px; border-bottom: 1px solid #E2E6F0 !important; }}
button[data-baseweb="tab"] {{ font-family: 'Cairo', sans-serif !important; font-weight: 700 !important; font-size: 12.5px !important; color: #64748B !important; }}
button[data-baseweb="tab"][aria-selected="true"] {{ color: {p_col} !important; }}
[data-baseweb="tab-highlight"] {{ background-color: {a_col} !important; height: 3px !important; }}

[data-testid="stTable"] {{ direction: RTL !important; background-color: #FFFFFF !important; border-radius: 12px; border: 1px solid #E2E6F0 !important; }}
th, td {{ text-align: right !important; font-family: 'Cairo', sans-serif !important; font-size: 13px !important; }}
</style>
""",
    unsafe_allow_html=True,
)

# 3. الشريط العلوي المؤسسي + زر القائمة الرئيسية (☰)
nav_c1, nav_c2 = st.columns([3.8, 1.2])
with nav_c1:
  st.markdown(
      """
      <div class='top-navbar'>
          <div>
              <div class='top-navbar-brand'>بازل | Puzzle</div>
              <div class='top-navbar-sub'>Clinical Behavioral Intelligence</div>
          </div>
          <div style='font-size:12px; color:#F5B7A6; font-weight:700;'>● منظومة إكلينيكية</div>
      </div>
      """,
      unsafe_allow_html=True,
  )
with nav_c2:
  menu_label = "✕ إغلاق" if st.session_state.menu_drawer_open else "☰ القائمة"
  if st.button(menu_label, key="toggle_main_drawer", help="فتح أو إغلاق القائمة الرئيسية للتنقل السريع"):
    st.session_state.menu_drawer_open = not st.session_state.menu_drawer_open
    st.rerun()

# القائمة الرئيسية المنبثقة عند الضغط على (☰ القائمة)
if st.session_state.menu_drawer_open:
  st.markdown("<div class='drawer-panel'>", unsafe_allow_html=True)
  st.markdown(f"<div style='font-weight:800; font-size:15px; color:{p_col}; margin-bottom:10px;'>☰ القائمة الرئيسية السريعة لمنظومة بازل</div>", unsafe_allow_html=True)

  d_col1, d_col2 = st.columns(2)
  with d_col1:
    if st.button("⌂ الصفحة الرئيسية والشعار", key="drw_home"):
      st.session_state.selected_tool = "القائمة الرئيسية"
      st.session_state.menu_drawer_open = False
      st.rerun()
    for m in [mod for mod in ALL_MODULES_META if mod["stage"] == "eval" and st.session_state.cfg_enabled_modules.get(mod["id"], True)]:
      if st.button(f"◈ {m['title']}", key=f"drw_{m['id']}"):
        st.session_state.selected_tool = m["id"]
        st.session_state.menu_drawer_open = False
        st.rerun()
  with d_col2:
    for m in [mod for mod in ALL_MODULES_META if mod["stage"] == "train" and st.session_state.cfg_enabled_modules.get(mod["id"], True)]:
      if st.button(f"❖ {m['title']}", key=f"drw_{m['id']}"):
        st.session_state.selected_tool = m["id"]
        st.session_state.menu_drawer_open = False
        st.rerun()
    if st.button("⚙ لوحة التحكم وسجل الأسماء السري", key="drw_admin"):
      st.session_state.selected_tool = "لوحة التحكم الإشرافية الخاصة"
      st.session_state.menu_drawer_open = False
      st.rerun()
  st.markdown("</div>", unsafe_allow_html=True)

# 4. بطاقة الشعار الدائرية الدافئة + العنوان التحريري (تظهر في الرئيسية)
active = st.session_state.selected_tool
today_str = datetime.date.today().strftime("%Y-%m-%d")

if active == "القائمة الرئيسية":
  logo_img_tag = f'<img src="data:image/png;base64,{logo_b64}" alt="Puzzle Logo">' if logo_b64 else '<span style="font-size:34px; font-weight:800;">بازل</span>'
  st.markdown(
      f"""
      <div class='editorial-hero-card'>
          <div class='circular-logo-ring'>{logo_img_tag}</div>
          <div><span class='category-pill'>تحليل السلوك التطبيقي • التقييم والتدخل الإكلينيكي</span></div>
          <div class='editorial-main-title'>{st.session_state.cfg_clinic_name}</div>
      </div>
      """,
      unsafe_allow_html=True,
  )

# شريط المسار (Breadcrumb) المطابق للصورة
curr_stage_name = "الواجهة الرئيسية"
for m in ALL_MODULES_META:
  if m["id"] == active:
    curr_stage_name = m["stage_ar"]
if active == "لوحة التحكم الإشرافية الخاصة":
  curr_stage_name = "الإدارة الإشرافية"

st.markdown(
    f"<div class='breadcrumb-bar'>الرئيسية &nbsp;›&nbsp; {curr_stage_name} &nbsp;›&nbsp; <span>{active}</span></div>",
    unsafe_allow_html=True,
)

# بطاقة المشرف بالصورة الرمزية الدائرية (Author Meta Row)
st.markdown(
    f"""
    <div class='author-meta-row'>
        <div class='author-avatar'>غ ف</div>
        <div style='font-size:12px; line-height:1.5;'>
            <div style='font-weight:800; color:{p_col};'>{st.session_state.cfg_supervisor_badge}</div>
            <div style='color:#64748B;'>تاريخ الجلسة: {today_str} • دورة التقييم: {st.session_state.eval_round}</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 5. شريط تعريف الحالة الذكي (يربط الكود بالسجل السري مع حماية الاسم)
registered_codes = list(st.session_state.student_registry.keys())
col_sel, col_id, col_age, col_rnd = st.columns([1.4, 1.2, 1.1, 1.4])

with col_sel:
  chosen_reg = st.selectbox("ملف مسجّل", ["-- ملف جديد / حر --"] + registered_codes, key="reg_selector")
  if chosen_reg != "-- ملف جديد / حر --" and chosen_reg != st.session_state.case_id:
    st.session_state.case_id = chosen_reg
    st.session_state.child_code = st.session_state.student_registry[chosen_reg]["initials"]
    st.session_state.chrono_age = st.session_state.student_registry[chosen_reg]["age_months"]
    st.rerun()

with col_id:
  st.session_state.case_id = st.text_input("كود الطالب (المشفّر)", value=st.session_state.case_id)
with col_age:
  st.session_state.chrono_age = st.number_input("العمر (شهور)", 1, 240, st.session_state.chrono_age)
with col_rnd:
  st.session_state.eval_round = st.selectbox(
      "دورة التقييم",
      ["التقييم الأول", "التقييم الثاني", "التقييم الثالث", "التقييم الرابع"],
      index=["التقييم الأول", "التقييم الثاني", "التقييم الثالث", "التقييم الرابع"].index(st.session_state.eval_round),
  )

case_id = st.session_state.case_id
chrono_age = st.session_state.chrono_age

reg_info = st.session_state.student_registry.get(case_id)
if reg_info:
  st.session_state.child_code = reg_info["initials"]
  if st.session_state.admin_unlocked:
    display_identity = f"{reg_info['full_name']} (كود: {case_id})"
    privacy_status = "🔓 وضع المشرفة نشط: الاسم الحقيقي مرئي لكِ فقط"
  else:
    display_identity = f"حالة مشفّرة [{case_id}] • الرمز: {reg_info['initials']}"
    privacy_status = "🔒 حماية الخصوصية نشطة"
else:
  display_identity = f"ملف [{case_id}] • الرمز: {st.session_state.child_code}"
  privacy_status = "🔒 وضع الخصوصية نشط"

child_code = display_identity if (reg_info and st.session_state.admin_unlocked and st.session_state.reveal_real_name_in_reports) else f"{st.session_state.child_code} ({case_id})"

st.markdown(
    f"<div style='background:#EEF1F8; border-radius:10px; padding:8px 14px; font-size:12.5px; margin-bottom:14px; display:flex; justify-content:space-between;'><span><strong>الملف النشط:</strong> {display_identity}</span><span>{privacy_status}</span></div>",
    unsafe_allow_html=True,
)

# بناء تسلسل الصفحات النشطة للـ Pagination
ACTIVE_PAGES_SEQUENCE = ["القائمة الرئيسية"] + [
    m["id"]
    for m in ALL_MODULES_META
    if st.session_state.cfg_enabled_modules.get(m["id"], True)
]

def render_nav_bar(key_suffix="top"):
  if active in ACTIVE_PAGES_SEQUENCE and active != "القائمة الرئيسية":
    curr_idx = ACTIVE_PAGES_SEQUENCE.index(active)
    total_pages = len(ACTIVE_PAGES_SEQUENCE) - 1
    n1, n2, n3, n4 = st.columns([1.4, 1.1, 1.4, 1.1])
    with n1:
      if st.button("→ القائمة الرئيسية", key=f"home_{key_suffix}"):
        st.session_state.selected_tool = "القائمة الرئيسية"
        st.rerun()
    with n2:
      if curr_idx > 1:
        if st.button("▶ السابق", key=f"prev_{key_suffix}"):
          st.session_state.selected_tool = ACTIVE_PAGES_SEQUENCE[curr_idx - 1]
          st.rerun()
    with n3:
      st.markdown(
          f"<div style='background:#EEF1F8; border-radius:10px; padding:9px; text-align:center; font-size:12.5px; font-weight:700;'>صفحة {curr_idx} من {total_pages}</div>",
          unsafe_allow_html=True,
      )
    with n4:
      if curr_idx < total_pages:
        if st.button("التالي ◀", key=f"next_{key_suffix}"):
          st.session_state.selected_tool = ACTIVE_PAGES_SEQUENCE[curr_idx + 1]
          st.rerun()
  elif active == "لوحة التحكم الإشرافية الخاصة":
    if st.button("→ رجوع للقائمة الرئيسية", key=f"home_adm_{key_suffix}"):
      st.session_state.selected_tool = "القائمة الرئيسية"
      st.rerun()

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
# الصفحة الرئيسية (المؤشرات + الوحدات المنظمة)
# =========================================================
if active == "القائمة الرئيسية":
  m_top1, m_top2, m_top3, m_top4 = st.columns(4)
  m_top1.metric("المعالم", f"{total_milestones} من 170")
  m_top2.metric("العوائق", f"{total_barriers} من 96")
  m_top3.metric("الانتقالية", f"{total_transition} من 90")
  m_top4.metric("العمر التطوري", f"{dev_age} ش")

  eval_mods = [
      m
      for m in ALL_MODULES_META
      if m["stage"] == "eval"
      and st.session_state.cfg_enabled_modules.get(m["id"], True)
  ]
  train_mods = [
      m
      for m in ALL_MODULES_META
      if m["stage"] == "train"
      and st.session_state.cfg_enabled_modules.get(m["id"], True)
  ]

  if eval_mods:
    st.markdown("<div class='section-header-pill'>المرحلة الأولى: منظومة التقييمات الإكلينيكية وتحديد المعززات</div>", unsafe_allow_html=True)
    cols_e = st.columns(2)
    for idx, mod in enumerate(eval_mods):
      with cols_e[idx % 2]:
        if st.button(f"◈ {mod['title']}\n{mod['sub']}", key=f"btn_{mod['id']}"):
          st.session_state.selected_tool = mod["id"]
          st.rerun()

  if train_mods:
    st.markdown("<div class='section-header-pill'>المرحلة الثانية: برامج التدريب (DTT / DTI) والملحقات الرسمية</div>", unsafe_allow_html=True)
    cols_t = st.columns(2)
    for idx, mod in enumerate(train_mods):
      with cols_t[idx % 2]:
        if st.button(f"❖ {mod['title']}\n{mod['sub']}", key=f"btn_{mod['id']}"):
          st.session_state.selected_tool = mod["id"]
          st.rerun()

else:
  render_nav_bar("top")
  st.markdown(
      f"<h3 style='color:{p_col}; font-weight:800; text-align:right; margin-top:10px;'>{active}</h3>",
      unsafe_allow_html=True,
  )

# =========================================================
# لوحة التحكم الإشرافية الديناميكية + سجل الحالات السري
# =========================================================
if active == "لوحة التحكم الإشرافية الخاصة":
  if not st.session_state.admin_unlocked:
    st.warning("منطقة مقيدة: هذه اللوحة وسجل الأسماء السري مخصصان للمشرفة الإكلينيكية غادة فيصل فقط.")
    pin_input = st.text_input("أدخلي رمز الدخول الخاص (PIN):", type="password", placeholder="•••••")
    if st.button("◈ فتح لوحة التحكم الديناميكية"):
      if pin_input == st.session_state.admin_pin:
        st.session_state.admin_unlocked = True
        st.rerun()
      else:
        st.error("رمز الدخول غير صحيح.")
  else:
    c_top1, c_top2 = st.columns([3, 1])
    c_top1.success("لوحة التحكم الديناميكية وسجل الأسماء السري نشطان (أهلاً أ. غادة فيصل)")
    if c_top2.button("🔒 قفل اللوحة"):
      st.session_state.admin_unlocked = False
      st.rerun()

    cp_t0, cp_t1, cp_t2, cp_t3, cp_t4, cp_t5 = st.tabs([
        "0. سجل الأسماء السري",
        "1. الوحدات الحية",
        "2. الألوان والمظهر",
        "3. المعايير السريرية",
        "4. المؤسسة والأهداف",
        "5. النسخ والتدقيق",
    ])

    with cp_t0:
      st.subheader("سجل مطابقة الأكواد بالأسماء الحقيقية (سري للمشرفة فقط):")
      st.session_state.reveal_real_name_in_reports = st.toggle(
          "إظهار الاسم الحقيقي في تقارير Word الصادرة أثناء تفعيل وضع المشرفة",
          value=st.session_state.reveal_real_name_in_reports,
      )
      reg_rows = [
          {
              "كود الطالب": k,
              "الاسم الحقيقي (سري)": v["full_name"],
              "الأحرف الأولى": v["initials"],
              "العمر (شهور)": v["age_months"],
              "ولي الأمر / التواصل": v["guardian"],
              "ملاحظات": v["notes"],
          }
          for k, v in st.session_state.student_registry.items()
      ]
      st.table(pd.DataFrame(reg_rows))

      with st.expander("➕ تسجيل كود طالب جديد في السجل السري", expanded=True):
        r_c1, r_c2 = st.columns(2)
        new_code = r_c1.text_input("كود الطالب (مثال: PZ-4182):", value="PZ-4182")
        new_fullname = r_c2.text_input("الاسم الحقيقي الكامل للطالب:")
        r_c3, r_c4, r_c5 = st.columns(3)
        new_init = r_c3.text_input("الأحرف الأولى للواجهة (مثال: م. ع.):")
        new_age = r_c4.number_input("العمر بالشهور:", 1, 240, 42)
        new_guard = r_c5.text_input("ولي الأمر / رقم التواصل:")
        new_notes = st.text_input("ملاحظات إكلينيكية خاصة:")
        if st.button("◈ حفظ الطالب في السجل السري") and new_code and new_fullname:
          st.session_state.student_registry[new_code] = {
              "full_name": new_fullname,
              "initials": new_init or new_fullname[:4],
              "age_months": new_age,
              "guardian": new_guard,
              "notes": new_notes,
          }
          st.success(f"تم ربط الكود ({new_code}) بالطالب ({new_fullname}) في السجل السري بنجاح!")
          st.rerun()

    with cp_t1:
      st.subheader("تخصيص الوحدات الظاهرة في التطبيق:")
      for mod in ALL_MODULES_META:
        st.session_state.cfg_enabled_modules[mod["id"]] = st.toggle(
            f"{mod['title']} — ({mod['sub']})",
            value=st.session_state.cfg_enabled_modules.get(mod["id"], True),
            key=f"tgl_{mod['id']}",
        )

    with cp_t2:
      st.subheader("تخصيص الهوية البصرية والألوان مباشرة:")
      c_col1, c_col2 = st.columns(2)
      st.session_state.cfg_primary_color = c_col1.color_picker("اللون الأساسي (Deep Slate Indigo):", value=st.session_state.cfg_primary_color)
      st.session_state.cfg_accent_color = c_col2.color_picker("اللون المميز (Warm Coral):", value=st.session_state.cfg_accent_color)
      c_col3, c_col4 = st.columns(2)
      st.session_state.cfg_bg_color = c_col3.color_picker("لون الخلفية الدافئة (Warm Alabaster):", value=st.session_state.cfg_bg_color)
      st.session_state.cfg_hover_color = c_col4.color_picker("لون التمرير البارد للأزرار (Hover):", value=st.session_state.cfg_hover_color)
      if st.button("◈ استعادة ألوان الهوية العلمية المعتمدة"):
        st.session_state.cfg_primary_color = "#1B2A4A"
        st.session_state.cfg_accent_color = "#E87A5D"
        st.session_state.cfg_bg_color = "#F7F5F0"
        st.session_state.cfg_hover_color = "#EEF1F8"
        st.rerun()

    with cp_t3:
      st.session_state.cfg_max_programs = st.number_input("الحد الأقصى للبرامج النشطة في خطة ITP:", 1, 16, st.session_state.cfg_max_programs)
      st.session_state.cfg_mastery_pct = st.slider("معيار الإتقان المعتمد (%):", 70, 100, st.session_state.cfg_mastery_pct, 5)
      st.session_state.cfg_mastery_sessions = st.number_input("عدد استجابات Y المتتالية لإغلاق الهدف:", 1, 10, st.session_state.cfg_mastery_sessions)
      st.session_state.cfg_academic_gate = st.number_input("عتبة النقاط لفتح المجالات الأكاديمية:", 30, 150, st.session_state.cfg_academic_gate, 5)
      new_pin = st.text_input("تغيير رمز الدخول السري (PIN):", value=st.session_state.admin_pin, type="password")
      if new_pin and new_pin != st.session_state.admin_pin:
        st.session_state.admin_pin = new_pin
        st.success("تم تحديث رمز الدخول السري بنجاح.")

    with cp_t4:
      st.session_state.cfg_clinic_name = st.text_input("العنوان الرئيسي للمنظومة:", value=st.session_state.cfg_clinic_name)
      st.session_state.cfg_supervisor_badge = st.text_input("بيانات المشرف الإكلينيكي:", value=st.session_state.cfg_supervisor_badge)
      therapists_text = st.text_area("قائمة الأخصائيين المعتمدين:", value="\n".join(st.session_state.cfg_therapists), height=100)
      st.session_state.cfg_therapists = [t.strip() for t in therapists_text.split("\n") if t.strip()]
      st.divider()
      selected_dom_edit = st.selectbox("تعديل الهدف القياسي لمجال:", list(st.session_state.cfg_objectives.keys()), format_func=lambda x: DOMAIN_ARABIC_NAMES.get(x, x))
      updated_obj = st.text_area("نص الهدف:", value=st.session_state.cfg_objectives[selected_dom_edit], height=100)
      if st.button("◈ حفظ صياغة الهدف"):
        st.session_state.cfg_objectives[selected_dom_edit] = updated_obj
        st.success("تم تحديث الهدف القياسي.")

    with cp_t5:
      admin_cfg_payload = {
          "cfg_primary_color": st.session_state.cfg_primary_color,
          "cfg_accent_color": st.session_state.cfg_accent_color,
          "cfg_bg_color": st.session_state.cfg_bg_color,
          "cfg_hover_color": st.session_state.cfg_hover_color,
          "cfg_enabled_modules": st.session_state.cfg_enabled_modules,
          "cfg_max_programs": st.session_state.cfg_max_programs,
          "cfg_mastery_pct": st.session_state.cfg_mastery_pct,
          "cfg_mastery_sessions": st.session_state.cfg_mastery_sessions,
          "cfg_academic_gate": st.session_state.cfg_academic_gate,
          "cfg_clinic_name": st.session_state.cfg_clinic_name,
          "cfg_therapists": st.session_state.cfg_therapists,
          "cfg_objectives": st.session_state.cfg_objectives,
          "student_registry": st.session_state.student_registry,
      }
      st.download_button(
          "📥 تصدير إعدادات لوحة التحكم والسجل السري (JSON)",
          data=json.dumps(admin_cfg_payload, ensure_ascii=False, indent=2).encode("utf-8"),
          file_name=f"Puzzle_AdminRegistry_{today_str}.json",
          mime="application/json",
          use_container_width=True,
      )
      up_cfg = st.file_uploader("استرجاع إعدادات وسجل الأسماء (.json):", type=["json"], key="up_adm_cfg")
      if up_cfg and st.button("◈ تطبيق الإعدادات والسجل المحفوظ"):
        loaded_cfg = json.load(up_cfg)
        for k, v in loaded_cfg.items():
          if k in st.session_state:
            st.session_state[k] = v
        st.success("تم استرجاع الإعدادات وسجل الأسماء بنجاح!")
        st.rerun()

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

  plt.close("all")
  fig, ax = plt.subplots(figsize=(9, 6))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  labels = list(st.session_state.scores.keys())[::-1]
  vals = [st.session_state.scores[k] for k in labels]
  bar_colors = [a_col if v <= 3.5 else p_col for v in vals]
  ax.barh(labels, vals, color=bar_colors, height=0.62)
  ax.axvline(5, color=a_col, linestyle="--", linewidth=1.2, label="Level 1 (5)")
  ax.axvline(10, color="#5C749E", linestyle="--", linewidth=1.2, label="Level 2 (10)")
  ax.axvline(15, color="#2C6E58", linestyle="-.", linewidth=1.2, label="Level 3 (15)")
  ax.set_xlim(0, 16.5)
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.set_title(f"Puzzle Clinical Engine | Case {case_id} VB-MAPP Profile ({today_str})", color=p_col, fontweight="bold")
  ax.legend(loc="lower right")
  st.pyplot(fig)

  findings = get_clinical_findings()
  st.markdown(f"<h4 style='color:{p_col}; font-weight:800;'>الاستنتاج الإكلينيكي وتحديد الأولويات:</h4>", unsafe_allow_html=True)
  for f in findings:
    st.markdown(f"<div dir='rtl' class='clinical-card'>{f}</div>", unsafe_allow_html=True)

  doc = init_official_doc(f"منظومة بازل | التقرير السريري الشامل - ملف {case_id}")
  doc.add_paragraph(f"التاريخ: {today_str} | دورة التقييم: {st.session_state.eval_round} | تعريف الحالة: {child_code} | العمر الزمني: {chrono_age} شهراً")
  doc.add_paragraph(f"المعالم النمائية: {sum(st.session_state.scores.values())} من 170 (العمر التطوري: {dev_age} شهراً) | عوائق التعلم: {total_barriers} من 96 | الجاهزية الانتقالية: {total_transition} من 90")
  for f in findings:
    doc.add_paragraph(f, style="List Bullet")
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
      • <strong>(0–1):</strong> العائق غائب أو في حده الأدنى. | <strong>(2):</strong> متوسط التأثير يتطلب تعديل أساليب التدريس وضبط المثيرات. | <strong>(3–4):</strong> عائق حرج وشديد يتطلب خطة تدخل سلوكي مخصصة (BIP).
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
    for hb, score in high_barriers.items():
      st.warning(f"**{hb} ({score} من 4):** أولوية إكلينيكية مباشرة تتطلب خطة تدخل سلوكي مخصصة (BIP).")

# =========================================================
# 3. تقييم الجاهزية الانتقالية (18 محوراً)
# =========================================================
elif active == "3. تقييم الجاهزية الانتقالية (18)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>التعريف وآلية التطبيق:</strong> معيار إكلينيكي لتحديد التنسيب التعليمي الأنسب ونقل الطفل نحو البيئة الأقل تقييداً (LRE) عبر <strong>18 محوراً</strong> (من 1 إلى 5 نقاط = 90 نقطة):<br>
      • <strong>(18–35):</strong> تدخل فردي مكثف (1:1). | <strong>(36–60):</strong> دمج جزئي أو صفوف تمكين. | <strong>(61–90):</strong> جاهزية متقدمة للدمج الكامل.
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
  m1.metric("درجة الجاهزية الانتقالية", f"{t_total} من 90")
  m2.metric("مستوى التنسيب", "منخفض (1:1)" if t_total <= 35 else ("متوسط (دمج جزئي)" if t_total <= 60 else "مرتفع (دمج كامل)"))
  st.markdown(f"<div dir='rtl' class='clinical-card'><strong>قرار التنسيب التعليمي الموصى به:</strong><br>{placement_msg}</div>", unsafe_allow_html=True)

# =========================================================
# 4. تقييم المثيرات المفضلة كمعززات (SPA)
# =========================================================
elif active == "4. تقييم المثيرات المفضلة كمعززات (SPA)":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>دليل تقييم المثيرات المفضلة كمعززات (SPA):</strong> إجراءات ممنهجة لبناء قائمة بالمعززات المحتملة مرتبة هرمياً من الأعلى تفضيلاً <strong>(HP)</strong> إلى المتوسطة <strong>(MP)</strong> فالمنخفضة <strong>(LP)</strong>. تجنب الجمع بين الطعام والألعاب في تقييم واحد، وارتدِ القفازات عند تقييم المأكولات، واختبر أثر المعزز المحتمل تجريبياً على السلوك.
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

  with spa_t1:
    st.markdown("<div class='guide-box'><strong>التقديم المزدوج (Paired Stimulus - Forced Choice):</strong> يُعرض عنصران معاً في <strong>15 محاولة</strong>، يُسمح باختيار واحد فقط (15–30ث للعبة أو قطعة صغيرة للطعام) ويُزال الآخر. المعادلة: <code>(عدد مرات الاختيار ÷ 5 مرات عرض) × 100%</code>.</div>", unsafe_allow_html=True)
    c_i1, c_i2, c_i3 = st.columns(3)
    st.session_state.spa_items_6["A"] = c_i1.text_input("Item A", value=st.session_state.spa_items_6["A"])
    st.session_state.spa_items_6["B"] = c_i2.text_input("Item B", value=st.session_state.spa_items_6["B"])
    st.session_state.spa_items_6["C"] = c_i3.text_input("Item C", value=st.session_state.spa_items_6["C"])
    c_i4, c_i5, c_i6 = st.columns(3)
    st.session_state.spa_items_6["D"] = c_i4.text_input("Item D", value=st.session_state.spa_items_6["D"])
    st.session_state.spa_items_6["E"] = c_i5.text_input("Item E", value=st.session_state.spa_items_6["E"])
    st.session_state.spa_items_6["F"] = c_i6.text_input("Item F", value=st.session_state.spa_items_6["F"])

    cols_tr_p = st.columns(3)
    for idx, (t_num, opt1, opt2) in enumerate(PAIRED_TRIALS_TEMPLATE):
      with cols_tr_p[idx % 3]:
        choice = st.selectbox(
            f"محاولة {t_num}: {opt1} مقابل {opt2}",
            [opt1, opt2, "لم يختر"],
            index=[opt1, opt2, "لم يختر"].index(st.session_state.spa_paired_choices.get(t_num, opt1)),
            format_func=lambda x, o1=opt1, o2=opt2: (f"{o1}: {st.session_state.spa_items_6[o1]}" if x == o1 else (f"{o2}: {st.session_state.spa_items_6[o2]}" if x == o2 else "لم يختر")),
            key=f"spap_{t_num}",
        )
        st.session_state.spa_paired_choices[t_num] = choice

    counts = {k: list(st.session_state.spa_paired_choices.values()).count(k) for k in ["A", "B", "C", "D", "E", "F"]}
    ranked_paired = sorted(counts.items(), key=lambda x: x[1], reverse=True)
    res_rows = []
    for code, cnt in ranked_paired:
      pct = round((cnt / 5) * 100, 1)
      tier = "عالي التفضيل (HP)" if pct >= 60 else ("متوسط التفضيل (MP)" if pct >= 40 else "منخفض التفضيل (LP)")
      res_rows.append({"الرمز": code, "المثير": st.session_state.spa_items_6[code], "مرات الاختيار (من 5)": cnt, "النسبة المئوية": f"{pct}%", "التصنيف الهرمي": tier})
    st.table(pd.DataFrame(res_rows))
    st.session_state.spa_top_reinforcers = [st.session_state.spa_items_6[c] for c, cnt in ranked_paired[:3] if cnt > 0]

  with spa_t2:
    st.markdown("<div class='guide-box'><strong>عرض المثير بشكل مفرد (Single Stimulus):</strong> يُعرض مثير واحد على طاولة فارغة ويُمنح الطفل (3–5ث) للوصول إليه، ثم يُقاس زمن الانخراط مع تسجيل الهروب/المشكلة <code>(AR/PB)</code>.</div>", unsafe_allow_html=True)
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

  with spa_t3:
    st.markdown("<div class='guide-box'><strong>الاختيار من متعدد (MSWO بدون استبدال / MSW مع استبدال):</strong> تُعرض 5 عناصر في مصفوفة مستقيمة. في MSWO لا يُعاد العنصر المختار فتُرتب العناصر حسب مجموع رتب المحاولات (الأقل مجموعاً = الأعلى تفضيلاً HP).</div>", unsafe_allow_html=True)
    items_5 = {k: st.session_state.spa_items_6[k] for k in ["A", "B", "C", "D", "E"]}
    ms_cols = st.columns(5)
    ms_selections = {}
    for idx, t_n in enumerate(range(1, 6)):
      with ms_cols[idx]:
        ms_selections[t_n] = st.selectbox(f"محاولة {t_n}", ["A", "B", "C", "D", "E"], index=idx, format_func=lambda x: f"{x}: {items_5[x]}", key=f"mswo_{t_n}")
    ms_summary = []
    for code, name in items_5.items():
      chosen_trials = [t for t, c in ms_selections.items() if c == code]
      sum_trials = sum(chosen_trials) if chosen_trials else 6
      ms_summary.append({"الرمز": code, "المثير": name, "رتب الاختيار": str(chosen_trials) if chosen_trials else "لم يُختر", "مجموع المحاولات": sum_trials, "النسبة": f"{round((len(chosen_trials)/5)*100, 1)}%"})
    st.table(pd.DataFrame(sorted(ms_summary, key=lambda x: x["مجموع المحاولات"])))

  with spa_t4:
    st.markdown("<div class='guide-box'><strong>ملاحظة السلوك الحر (Free Operant – 15 دقيقة):</strong> لا يُزال أي عنصر بعد الاختيار (مناسب عند وجود سلوك صعب عند سحب الألعاب، ولا يُطبق مع الطعام).</div>", unsafe_allow_html=True)
    fo_c1, fo_c2, fo_c3 = st.columns(3)
    fo_item = fo_c1.text_input("النشاط المختار بحرية:", value="المكعبات المغناطيسية")
    fo_min = fo_c2.number_input("مدة التفاعل (دقائق من 15):", 0.0, 15.0, 6.5, 0.5)
    fo_freq = fo_c3.number_input("عدد مرات التفاعل:", 0, 50, 4)
    st.metric("نسبة الانخراط الحر", f"{round((fo_min / 15) * 100, 1)}%")

# =========================================================
# 5. خطة البرامج التدريبية (ITP)
# =========================================================
elif active == "5. خطة البرامج التدريبية (ITP)":
  max_p = st.session_state.cfg_max_programs
  st.markdown(f"<div class='guide-box'><strong>القاعدة الإكلينيكية:</strong> تدريب الطالب على <strong>ما لا يزيد عن {max_p} برامج نشطة</strong> في المرة الواحدة، مع البناء على المهارات المعروفة وتوظيف المعززات العليا: <strong>({', '.join(st.session_state.spa_top_reinforcers)})</strong>.</div>", unsafe_allow_html=True)
  foundational_keys = ["Mand", "Listener", "Imitation", "Echoic", "Play", "Social", "Tact", "VP-MTS", "Vocal"]
  intermediate_keys = ["LRFFC", "Intraverbal", "Group", "Linguistic"]
  academic_keys = ["Reading", "Writing", "Math"]

  candidates = [(k, st.session_state.scores[k]) for k in foundational_keys if st.session_state.scores[k] < 10.0]
  if len(candidates) < max_p:
    candidates += [(k, st.session_state.scores[k]) for k in intermediate_keys if st.session_state.scores[k] < 8.0]
  if total_milestones >= st.session_state.cfg_academic_gate and len(candidates) < max_p:
    candidates += [(k, st.session_state.scores[k]) for k in academic_keys]

  priority_domains = sorted(candidates, key=lambda x: x[1])[:max_p]
  itp_rows = []
  criterion_suffix = f" بمعيار إتقان {st.session_state.cfg_mastery_pct}% عبر {st.session_state.cfg_mastery_sessions} جلسات متتالية والتعميم."
  for idx, (dom, sc) in enumerate(priority_domains, 1):
    base_obj = st.session_state.cfg_objectives.get(dom, "")
    itp_rows.append({"البرنامج": f"برنامج {idx}: {DOMAIN_ARABIC_NAMES[dom]}", "الرصيد": sc, "الهدف السلوكي (SMART)": base_obj + criterion_suffix})
  st.table(pd.DataFrame(itp_rows))

# =========================================================
# 6. التدريب المتسلسل والتزامني (DTT / DTI) وتصحيح الأخطاء
# =========================================================
elif active == "6. التدريب (DTT / DTI) وتصحيح الأخطاء":
  st.markdown(
      """
      <div class='guide-box'>
      <strong>التعريف الإكلينيكي:</strong><br>
      • <strong>DTT (Discrete Trial Teaching):</strong> التعليم بالمحاولات المنفصلة التتابعية، كل محاولة لها بداية ونهاية وقابلة للعد <code>(A: S^D → Prompt → B: Response → C: Consequence → ITI)</code> وتُعرف بالتدريب المكثف <strong>(IT / EIBI)</strong>.<br>
      • <strong>DTI (Discrete Trial Instruction):</strong> التعليم التزامني المتنوع السريع (خلط المجالات بطلاقة عالية)؛ يرفع الانتباه والمرونة ويمنع التحزير العشوائي ويُسرّع التعميم.
      </div>
      """,
      unsafe_allow_html=True,
  )

  dtt_t1, dtt_t2, dtt_t3, dtt_t4 = st.tabs([
      "1. ورقة تسجيل DTT (10 محاولات)",
      "2. أنواع المساعدات والاقتران",
      "3. مراحل DTT و DTI (1–5)",
      "4. تصحيح الأخطاء (4-Steps)",
  ])

  with dtt_t1:
    st.markdown("<div class='guide-box'><strong>نموذج تسجيل بيانات DTT (10 محاولات):</strong> سجلي استجابة كل محاولة: <strong>(C)</strong> صحيح مستقل، <strong>(I)</strong> خطأ، <strong>(P)</strong> بمساعدة، <strong>(NR)</strong> لا استجابة.</div>", unsafe_allow_html=True)

    h1, h2, h3 = st.columns(3)
    dtt_domain = h1.selectbox("المجال:", list(DOMAIN_ARABIC_NAMES.values()), key="dtt_dom")
    dtt_trainer = h2.selectbox("المدرب (Trainer):", st.session_state.cfg_therapists, key="dtt_trn")
    dtt_phase = h3.selectbox(
        "المرحلة (Phase):",
        ["Probe", "MT1: T only", "MT2: T+1D", "MT3: T+2D", "EXP: T+SDs", "RR: T1+T2+...", "Fluency", "Mixing (DTI)"],
        key="dtt_phs",
    )

    h4, h5 = st.columns(2)
    dtt_reinforcers = h4.text_input("المعززات المستعملة:", value=", ".join(st.session_state.spa_top_reinforcers))
    dtt_target_op = h5.text_input("الهدف الإجرائي (SD):", value="أين التفاحة؟ (بدون زيادة أو وصف غير مطلوب)")

    prompt_codes = ["-", "FP (جسدي كامل)", "PP (جسدي جزئي)", "M (نمذجة)", "G (إيمائي)", "V (لفظي)", "O (مثير: لون/حجم/مكان)"]

    for idx in range(10):
      c_t, c_r, c_p, c_n = st.columns([0.7, 1.3, 1.6, 1.8])
      c_t.markdown(f"<div style='padding-top:28px; font-weight:800;'>محاولة {idx + 1}</div>", unsafe_allow_html=True)
      st.session_state.dtt_block_trials[idx]["الاستجابة"] = c_r.selectbox(
          "الاستجابة",
          ["C", "I", "P", "NR"],
          index=["C", "I", "P", "NR"].index(st.session_state.dtt_block_trials[idx]["الاستجابة"]),
          key=f"dtt_r_{idx}",
          label_visibility="collapsed" if idx > 0 else "visible",
      )
      st.session_state.dtt_block_trials[idx]["نوع المساعدة"] = c_p.selectbox(
          "نوع المساعدة",
          prompt_codes,
          index=prompt_codes.index(st.session_state.dtt_block_trials[idx]["نوع المساعدة"]),
          key=f"dtt_p_{idx}",
          label_visibility="collapsed" if idx > 0 else "visible",
      )
      st.session_state.dtt_block_trials[idx]["ملاحظات"] = c_n.text_input(
          "ملاحظة المحاولة",
          value=st.session_state.dtt_block_trials[idx]["ملاحظات"],
          key=f"dtt_n_{idx}",
          label_visibility="collapsed" if idx > 0 else "visible",
      )

    c_count = sum(1 for r in st.session_state.dtt_block_trials if r["الاستجابة"] == "C")
    pct_correct = round((c_count / 10) * 100, 1)

    m_d1, m_d2, m_d3 = st.columns(3)
    m_d1.metric("% Correct (الاستقلالية)", f"{pct_correct}%")
    m_d2.metric("المحاولات الصحيحة", f"{c_count} من 10")
    st.session_state.dtt_dc_status = m_d3.checkbox("D/C (إيقاف الهدف Discontinue)", value=st.session_state.dtt_dc_status)

    n_col1, n_col2 = st.columns(2)
    st.session_state.dtt_next_step = n_col1.text_input("ملاحظة لزميلي / الخطوة التالية (Next):", value=st.session_state.dtt_next_step)
    st.session_state.dtt_session_notes = n_col2.text_input("ملاحظات الجلسة العامة (Session Notes):", value=st.session_state.dtt_session_notes)

    doc_dtt = Document()
    h_dtt = doc_dtt.add_heading(f"ورقة تسجيل بيانات التدريب (DTT / DTI) - ملف {case_id}", 1)
    h_dtt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc_dtt.add_paragraph(f"تعريف الحالة: {child_code} | التاريخ: {today_str} | المجال: {dtt_domain} | المدرب: {dtt_trainer}")
    doc_dtt.add_paragraph(f"المرحلة (Phase): {dtt_phase} | الهدف الإجرائي: {dtt_target_op} | المعززات المستعملة: {dtt_reinforcers}")
    doc_dtt.add_paragraph(f"النتيجة: {pct_correct}% ({c_count} من 10) | الخطوة التالية (Next): {st.session_state.dtt_next_step} | حالة الإيقاف (D/C): {'نعم' if st.session_state.dtt_dc_status else 'لا'}")
    for r in st.session_state.dtt_block_trials:
      doc_dtt.add_paragraph(f"Trial {r['المحاولة']}: [{r['الاستجابة']}] | Prompt: {r['نوع المساعدة']} | Notes: {r['ملاحظات']}")
    if st.session_state.dtt_session_notes:
      doc_dtt.add_paragraph(f"ملاحظات الجلسة (Session Notes): {st.session_state.dtt_session_notes}")

    buf_dtt = io.BytesIO()
    doc_dtt.save(buf_dtt)
    st.download_button("📥 تحميل ورقة تسجيل بيانات DTT (Word - بدون علامة مائية)", data=buf_dtt.getvalue(), file_name=f"DTT_DataSheet_{case_id}_{today_str}.docx", use_container_width=True)

  with dtt_t2:
    st.markdown(
        """
        <div class='clinical-card'>
        <strong>أولاً: تصنيف المساعدات (Prompts) وقوتها:</strong><br>
        1. <strong>مساعدات الاستجابة (Response Prompts):</strong> الجسدية الكاملة <code>(FP)</code>، الجسدية الجزئية <code>(PP)</code>، النمذجة <code>(M)</code>، الإيمائية <code>(G)</code>، اللفظية <code>(V)</code>، الصور، والتنعيم (يُعد مساعدة).<br>
        2. <strong>مساعدات المثير (Stimulus Prompts - O):</strong> تعديل اللون، الحجم، العدد، المكان، أو الأبعاد كتلميح بصري.<br>
        3. <strong>التصنيف الزمني (Time Delay):</strong> المتزامن (0ث)، التأجيل المتتابع (Progressive: 1ث ← 2ث ← 3ث)، والتأجيل الثابت (Constant: 3–4ث).<br>
        4. <strong>استراتيجيات الخطأ:</strong> بدون خطأ (Errorless) وزن (5-4-3-2-1)، أو مع السماح بالخطأ (No-No-Prompt): لا تساعد، لا تساعد، ثم ساعد.
        </div>
        <div class='clinical-card'>
        <strong>ثانياً: إدارة الجلسة والاقتران (Pairing & Instructional Control):</strong><br>
        • <strong>ضبط المثير (Instructional Control):</strong> إعطاء التعليمة <strong>مرة واحدة فقط</strong> دون تكرار النداء حتى يتعلم الاستجابة من أول مرة.<br>
        • <strong>مراحل بناء العلاقة العلاجية (6 خطوات):</strong> (1) Giver not taker، (2) Give & take back، (3) Give & take، (4) Interruption (3ث ← 7ث لـ 3 مرات)، (5) Follow demand (1–4 مهام متقنة)، (6) Construct.
        </div>
        """,
        unsafe_allow_html=True,
    )

  with dtt_t3:
    st.markdown(
        """
        <div class='clinical-card'>
        <strong>التسلسل المنهجي لمراحل التدريب (DTT → DTI):</strong><br>
        • <strong>الفحص القبلي (Probe):</strong> عرض الهدف مع مشتتين غير معروفين (5 محاولات) بدون تعزيز أو فيدباك (4–5/5 = معروف للتعميم، أقل = للتدريب).<br>
        • <strong>المرحلة 1 (Mass Trial):</strong> MT1 هدف منفرد، MT2 مع مشتت غير معروف، MT3 مع مشتتين غير معروفين (الرجوع عند 5 أخطاء).<br>
        • <strong>المرحلة 2 (Expanded Trial):</strong> مشتتات متقنة من مجالات مختلفة بنسب <code>1:1</code> حتى <code>5:1</code> (أو Collapsing 3×3)، وإجراء <strong>7 Steps</strong> عند غياب المشتت المتقن.<br>
        • <strong>المرحلة 3 (Random Rotation):</strong> مشتتات متقنة من نفس المجال عشوائياً + التعميم بعد 24 ساعة عبر الأشخاص والبيئات والمثيرات بدون تعزيز.<br>
        • <strong>المرحلة 4 و 5 (Fluency & Mixing DTI):</strong> بناء الطلاقة بالسرعة ثم خلط كافة المجالات بطلاقة عالية شهرياً.
        </div>
        """,
        unsafe_allow_html=True,
    )

  with dtt_t4:
    st.markdown("<div class='guide-box'><strong>إجراء تصحيح الخطأ رباعي الخطوات (4-Step Error Correction):</strong> 1. Prompt (المساعدة) ← 2. Fading (الإخفاء) ← 3. Distract (التشتيت) ← 4. Check (الفحص).</div>", unsafe_allow_html=True)
    err_stage = st.selectbox(
        "أين حدث الخطأ أثناء تنفيذ التصحيح؟",
        [
            "1. الخطأ في خطوة المساعدة (Prompt)",
            "2. الخطأ في خطوة الإخفاء (Fading)",
            "3. الخطأ في المشتت (Distract)",
            "4. الخطأ في خطوة الفحص النهائي (Check)",
        ],
    )
    if "المساعدة" in err_stage:
      st.warning("**الإجراء الإكلينيكي:** تدريب المهارات المسبقة كالتواصل البصري، تحليل المهارة وتسهيلها، رفع مستوى المساعدة، أو تعليم الطفل الاستجابة للمساعدة نفسها.")
    elif "الإخفاء" in err_stage:
      st.warning("**الإجراء الإكلينيكي:** سحب المحاولة تدريجياً بالعمل على **مساعدة + مشتت (P & D)** لـ 5 إلى 10 مرات متتالية ثم الفحص (Check).")
    elif "المشتت" in err_stage:
      st.warning("**الإجراء الإكلينيكي:** تطبيق **4-Steps** على المشتت لـ 4 دورات، وإذا استمر الخطأ نُعيد المشتت إلى مرحلة التدريب.")
    else:
      st.warning("**الإجراء الإكلينيكي:** تطبيق تسلسل **P - F - D** (مساعدة ← إخفاء ← مشتت) ثم إعادة الفحص (Check).")

# =========================================================
# 7. ملحقات التدريب والنماذج (1 - 5)
# =========================================================
elif active == "7. ملحقات التدريب والنماذج (1-5)":
  st.markdown("<div class='guide-box'><strong>آلية العمل اليومية بالملحقات (1–5):</strong> الفحص اليومي في أول 10–15 دقيقة عبر <strong>ملحق (4) (Probe Sheet)</strong>؛ وعند تحقيق 3 استجابات (Y) متتالية عبر 3 أيام يُسجل تاريخ الإتقان في <strong>ملحق (2)</strong> ويُرحّل الهدف تلقائياً إلى <strong>ملحق (5) العناصر المتقنة</strong> و<strong>ملحق (3) الرسم التراكمي</strong>.</div>", unsafe_allow_html=True)

  app_t1, app_t2, app_t3, app_t4, app_t5 = st.tabs([
      "ملحق (1): نموذج التقييم",
      "ملحق (2): تتبع المهارات",
      "ملحق (3): الرسم التراكمي",
      "ملحق (4): الفحص (Y/N)",
      "ملحق (5): المتقن (1-100)",
  ])

  with app_t1:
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

  with app_t2:
    with st.expander("➕ إضافة هدف جديد إلى ورقة تتبع المهارات", expanded=False):
      new_dom = st.selectbox("البرنامج / المجال:", list(DOMAIN_ARABIC_NAMES.values()), key="trk_dom")
      new_sd = st.text_input("الهدف التدريبي / المثير التمييزي (SD):", placeholder="مثال: ما هذا؟ (قطة)")
      new_intro = st.text_input("تاريخ التقديم:", value=today_str)
      new_gen = st.text_input("ملاحظات التعميم (3 أخصائيين / بيئات):", value="قيد التدريب")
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

  with app_t3:
    with st.expander("➕ تسجيل نقطة في الرسم التراكمي", expanded=False):
      wk_lbl = st.text_input("الأسبوع / الفترة:", value=f"أسبوع {len(st.session_state.cumulative_history) + 1}")
      case_type = st.selectbox(
          "حالة الأسبوع:",
          [
              "اعتيادي (إضافة مهارات متقنة)",
              "ثبات (Plateau - لم يتقن جديد)",
              "حضور جزئي (Partial Attendance)",
              "غياب أسبوع كامل (Data Path Break)",
              "انقطاع طويل > شهر (Phase Change Line)",
          ],
      )
      last_valid = next((r["المهارات المتقنة التراكمية"] for r in reversed(st.session_state.cumulative_history) if r["المهارات المتقنة التراكمية"] is not None), 0)
      cum_val = st.number_input("إجمالي المهارات المتقنة التراكمية:", 0, 500, int(last_valid))
      wk_note = st.text_input("هامش / ملاحظة توضيحية:", value="حضر كافة الجلسات")
      if st.button("◈ إضافة النقطة للرسم التراكمي"):
        final_y = None if "غياب أسبوع كامل" in case_type else cum_val
        st.session_state.cumulative_history.append({
            "الأسبوع": wk_lbl,
            "التاريخ": today_str,
            "المهارات المتقنة التراكمية": final_y,
            "الحالة": case_type,
            "ملاحظة": wk_note,
        })
        st.rerun()

    plt.close("all")
    fig_cum, ax_cum = plt.subplots(figsize=(8.8, 4.6))
    fig_cum.patch.set_facecolor("#FFFFFF")
    ax_cum.set_facecolor(bg_col)

    x_indices = np.arange(len(st.session_state.cumulative_history))
    x_labels = [f"{r['الأسبوع']}\n({r['التاريخ']})" for r in st.session_state.cumulative_history]
    y_vals = [r["المهارات المتقنة التراكمية"] if r["المهارات المتقنة التراكمية"] is not None else np.nan for r in st.session_state.cumulative_history]

    ax_cum.plot(x_indices, y_vals, marker="o", color=p_col, linewidth=2.5, markersize=8)

    for i, r in enumerate(st.session_state.cumulative_history):
      val = r["المهارات المتقنة التراكمية"]
      if val is not None:
        ax_cum.annotate(f"{int(val)}", (x_indices[i], val), textcoords="offset points", xytext=(0, 8), ha="center", fontweight="bold", color=a_col)
      if "Phase Change" in r["الحالة"]:
        ax_cum.axvline(x_indices[i] - 0.5, color=a_col, linestyle="--", linewidth=1.8, label="Phase Change (انقطاع)")

    valid_y = [v for v in y_vals if not np.isnan(v)]
    ax_cum.set_xticks(x_indices)
    ax_cum.set_xticklabels(x_labels, fontsize=8.5)
    ax_cum.set_ylim(0, max(valid_y + [15]) + 6)
    ax_cum.set_ylabel("Cumulative # of Skills Acquired")
    ax_cum.set_title(f"Cumulative Acquisition Record | Case {case_id}", color=p_col, fontweight="bold")
    ax_cum.grid(True, linestyle=":", alpha=0.6)
    st.pyplot(fig_cum)
    st.table(pd.DataFrame(st.session_state.cumulative_history))

  with app_t4:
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
    new_m_item = st.text_input("إضافة عنصر متقن يدوياً:", placeholder="اكتبي المهارة أو البطاقة المتقنة...")
    if st.button("◈ إضافة إلى ملخص العناصر المتقنة") and new_m_item:
      st.session_state.mastered_items.append(new_m_item)
      st.rerun()
    df_m5 = pd.DataFrame([{"الرقم (1-100)": i + 1, "العنصر المتقن (Index Card)": m} for i, m in enumerate(st.session_state.mastered_items)])
    st.table(df_m5)

# =========================================================
# 8. المقارنة القبلية والبعدية
# =========================================================
elif active == "8. المقارنة القبلية والبعدية":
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
  ax_cmp.set_facecolor(bg_col)
  domains_list = list(st.session_state.scores.keys())[::-1]
  y_pos = np.arange(len(domains_list))
  ax_cmp.barh(y_pos - 0.18, [st.session_state.pre_scores[k] for k in domains_list], height=0.36, color="#94A3B8", label="القبلي (Pre)")
  ax_cmp.barh(y_pos + 0.18, [st.session_state.scores[k] for k in domains_list], height=0.36, color=p_col, label="البعدي (Post)")
  ax_cmp.set_yticks(y_pos)
  ax_cmp.set_yticklabels(domains_list)
  ax_cmp.set_xlim(0, 16)
  ax_cmp.spines["top"].set_visible(False)
  ax_cmp.spines["right"].set_visible(False)
  ax_cmp.legend(loc="lower right")
  st.pyplot(fig_cmp)

# =========================================================
# 9. تقرير الأسرة وأرشفة الملف
# =========================================================
elif active == "9. تقرير الأسرة وأرشفة الملف":
  strongest = sorted(st.session_state.scores.items(), key=lambda x: x[1], reverse=True)[:3]
  weakest = sorted([(k, v) for k, v in st.session_state.scores.items() if k in ["Mand", "Listener", "Social", "Play", "Tact", "Imitation"]], key=lambda x: x[1])[:3]
  report_text = f"""
عزيزي ولي أمر الحالة ({child_code})، تحية طيبة وبعد،

بناءً على التقييم السلوكي الشامل الذي أُجري عبر منظومة (بازل) بتاريخ {today_str} ({st.session_state.eval_round})، نشارككم ملخص النتائج وأولويات المرحلة القادمة:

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
  st.text_area("نص تقرير الأسرة الجاهز:", value=report_text.strip(), height=260)

  st.divider()
  case_payload = {
      "system": "Puzzle-Clinical-System",
      "date_saved": today_str,
      "eval_round": st.session_state.eval_round,
      "case_id": case_id,
      "chrono_age": chrono_age,
      "child_code": st.session_state.child_code,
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
        st.session_state.case_id = loaded_data.get("case_id", "PZ-4180")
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

# عرض شريط التنقل وزر الرجوع في أسفل كل صفحة فرعية
if active != "القائمة الرئيسية":
  st.divider()
  render_nav_bar("bottom")

# =========================================================
# تذييل الصفحة + بوابة الإدارة الإشرافية الخاصة
# =========================================================
st.divider()
f_col1, f_col2 = st.columns([4, 1])
with f_col1:
  st.markdown("<div style='font-size:12px; color:#64748B; padding-top:8px;'>منظومة بازل الإكلينيكية • جميع الحقوق محفوظة لإشراف أ. غادة فيصل</div>", unsafe_allow_html=True)
with f_col2:
  if st.button("⚙", help="لوحة التحكم الخاصة"):
    st.session_state.selected_tool = "لوحة التحكم الإشرافية الخاصة"
    st.rerun()
