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
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

# 1. إعداد الصفحة باسم المشروع (بازل | Puzzle)
st.set_page_config(
    page_title="بازل | Puzzle Clinical Behavioral System",
    page_icon="◈",
    layout="centered",
    initial_sidebar_state="collapsed",
)

REGISTRY_FILE = "puzzle_registry.json"


def load_persistent_registry():
  default_reg = {
      "PZ-4180": {
          "full_name": "أحمد محمد / Ahmad Mohammad",
          "initials": "أ. م. / A.M.",
          "age_months": 48,
          "guardian": "والد الطالب / Guardian",
          "notes": "ملف قيد المتابعة الإكلينيكية",
      },
      "PZ-4181": {
          "full_name": "سارة خالد / Sara Khaled",
          "initials": "س. خ. / S.K.",
          "age_months": 36,
          "guardian": "والدة الطالبة / Guardian",
          "notes": "بداية التقييم الأولي",
      },
  }
  if os.path.exists(REGISTRY_FILE):
    try:
      with open(REGISTRY_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
        if isinstance(data, dict) and data:
          return data
    except Exception:
      pass
  return default_reg


def save_persistent_registry(reg_dict):
  try:
    with open(REGISTRY_FILE, "w", encoding="utf-8") as f:
      json.dump(reg_dict, f, ensure_ascii=False, indent=2)
  except Exception:
    pass


def generate_next_case_code(reg_dict):
  max_num = 4180
  for code in reg_dict.keys():
    parts = str(code).split("-")
    if len(parts) == 2 and parts[1].isdigit():
      max_num = max(max_num, int(parts[1]))
  return f"PZ-{max_num + 1}"


def extract_initials(full_name):
  words = [w.strip() for w in full_name.split() if w.strip()]
  if not words:
    return "ط. ج."
  if len(words) == 1:
    return f"{words[0][0]}."
  return f"{words[0][0]}. {words[1][0]}."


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

DOMAIN_NAMES = {
    "Mand": {"ar": "الطلب (Mand)", "en": "Mand (Requesting)", "max": 15},
    "Tact": {"ar": "التسمية (Tact)", "en": "Tact (Labeling)", "max": 15},
    "Listener": {"ar": "المستمع (Listener)", "en": "Listener Responding", "max": 15},
    "VP-MTS": {
        "ar": "الإدراك البصري والمطابقة (VP-MTS)",
        "en": "Visual Perceptual & Matching-to-Sample (VP-MTS)",
        "max": 15,
    },
    "Play": {"ar": "اللعب (Play)", "en": "Independent Play", "max": 15},
    "Social": {
        "ar": "الاجتماعي (Social)",
        "en": "Social Behavior & Social Play",
        "max": 15,
    },
    "Imitation": {"ar": "التقليد الحركي (Imitation)", "en": "Motor Imitation", "max": 10},
    "Echoic": {"ar": "التقليد الصوتي (Echoic)", "en": "Echoic (Vocal Imitation)", "max": 10},
    "Vocal": {
        "ar": "السلوك الصوتي التلقائي (Vocal)",
        "en": "Spontaneous Vocal Behavior",
        "max": 5,
    },
    "LRFFC": {
        "ar": "استجابة المستمع حسب الفئة والسمة والوظيفة (LRFFC)",
        "en": "Listener Responding by Function, Feature, and Class (LRFFC)",
        "max": 10,
    },
    "Intraverbal": {"ar": "الحوار (Intraverbal)", "en": "Intraverbal", "max": 10},
    "Group": {
        "ar": "المجموعة والروتين الصفي (Group)",
        "en": "Classroom Routines & Group Skills",
        "max": 10,
    },
    "Linguistic": {"ar": "البنية اللغوية (Linguistic)", "en": "Linguistic Structure", "max": 10},
    "Reading": {"ar": "القراءة (Reading)", "en": "Reading", "max": 5},
    "Writing": {"ar": "الكتابة (Writing)", "en": "Writing", "max": 5},
    "Math": {"ar": "الرياضيات (Math)", "en": "Mathematics", "max": 5},
}

ALL_MODULES_META = [
    {
        "id": "mod_milestones",
        "stage": "eval",
        "bi": "bi-bar-chart-steps",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "تقييم المعالم النمائية (170 معلماً)",
        "title_en": "Milestones Assessment (170)",
        "sub_ar": "المستويات الثلاثة والشبكة التفصيلية + تقرير بالرسم البياني",
        "sub_en": "3 Developmental Levels, Grid & Visual Report",
    },
    {
        "id": "mod_barriers",
        "stage": "eval",
        "bi": "bi-shield-exclamation",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "تقييم عوائق التعلم (24 عائقاً)",
        "title_en": "Barriers Assessment (24)",
        "sub_ar": "تحديد أولويات التدخل السلوكي (BIP) + تقرير بالرسم البياني",
        "sub_en": "Behavioral Intervention Plan (BIP) & Visual Report",
    },
    {
        "id": "mod_transition",
        "stage": "eval",
        "bi": "bi-signpost-split",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "تقييم الجاهزية الانتقالية (18 محوراً)",
        "title_en": "Transition Assessment (18)",
        "sub_ar": "تحديد التنسيب التعليمي (LRE) + تقرير بالرسم البياني",
        "sub_en": "LRE Placement & Visual Report",
    },
    {
        "id": "mod_spa",
        "stage": "eval",
        "bi": "bi-sliders2",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "تقييم المعززات (SPA) + الرسم البياني",
        "title_en": "Stimulus Preference Assessment (SPA)",
        "sub_ar": "المفرد، المزدوج، المتعدد، السلوك الحر + تقرير مصوّر",
        "sub_en": "Paired, Single, MSWO/MSW, Free Operant & Visual Report",
    },
    {
        "id": "mod_itp",
        "stage": "train",
        "bi": "bi-journal-check",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "خطة البرامج التدريبية (ITP)",
        "title_en": "Individualized Treatment Plan (ITP)",
        "sub_ar": "ترتيب الأولويات وبناء البرامج + وثيقة الخطة",
        "sub_en": "Clinical Prioritization & ITP Document",
    },
    {
        "id": "mod_dtt",
        "stage": "train",
        "bi": "bi-ui-checks-grid",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "التدريب (DTT / DTI) وتصحيح الأخطاء",
        "title_en": "DTT / DTI & Error Correction",
        "sub_ar": "المساعدات، الاقتران، المراحل + ورقة 10 محاولات",
        "sub_en": "Prompts, Pairing, Phases & 10-Trial Sheet",
    },
    {
        "id": "mod_appendages",
        "stage": "train",
        "bi": "bi-graph-up-arrow",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "ملحقات التدريب الرسمية",
        "title_en": "Official Training Appendages",
        "sub_ar": "التتبع، الرسم التراكمي، الفحص Y/N، المتقن + التقرير",
        "sub_en": "Tracking, Cumulative Graph, Probe & Report",
    },
    {
        "id": "mod_prepost",
        "stage": "train",
        "bi": "bi-bar-chart-line",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "المقارنة القبلية والبعدية",
        "title_en": "Pre / Post Assessment Comparison",
        "sub_ar": "قياس الأثر النمائي + تقرير المقارنة المصوّر",
        "sub_en": "Baseline vs. Current Outcome & Visual Report",
    },
    {
        "id": "mod_family_archive",
        "stage": "train",
        "bi": "bi-folder2-open",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "تقرير الأسرة، التقرير الشامل والأرشيف",
        "title_en": "Family Report, Master Report & Archive",
        "sub_ar": "التقرير النهائي المجمّع بالرسوم، الأرشيف، وملف Excel",
        "sub_en": "Master Visual Report, Reports Log & .xlsx Archive",
    },
]

TRANSITION_AXES = [
    ("1. الدرجة الكلية للمعالم النمائية", "1. Overall VB-MAPP Milestones Score"),
    ("2. الدرجة الكلية لعوائق التعلم", "2. Overall VB-MAPP Barriers Score"),
    ("3. السلوكيات التنافسية وغير الملائمة", "3. Negative / Competing Behaviors"),
    ("4. مهارات الصف والتعلم الجماعي", "4. Classroom Routines & Group Skills"),
    ("5. المهارات الاجتماعية والتفاعل مع الأقران", "5. Social Behavior & Peer Play"),
    ("6. العمل المستقل وإكمال المهام", "6. Independent Work on Academic Tasks"),
    ("7. التعميم عبر المثيرات والبيئات والأشخاص", "7. Generalization Across Stimuli & People"),
    ("8. مدى تنوع وقوة المعززات", "8. Range of Reinforcers"),
    ("9. سرعة اكتساب المهارات الجديدة", "9. Skill Acquisition Rate"),
    ("10. الاحتفاظ بالمهارات المكتسبة واستدامتها", "10. Retention of New Skills"),
    ("11. التعلم في بيئة طبيعية ومفتوحة", "11. Learning in Natural Environment (NET)"),
    ("12. الاستجابة لتغيير الروتين والمشتتات", "12. Response to Change & Distractors"),
    ("13. الاستجابة دون الاعتماد على التلقين", "13. Spontaneous Behaviors / Prompt Fading"),
    ("14. اللعب التخيلي والرمزي المستقل", "14. Play and Leisure Skills"),
    ("15. مهارات العناية بالذات والاستقلالية", "15. Self-Care & Daily Living Skills"),
    ("16. مهارات الأمان والسلامة", "16. Safety Skills"),
    ("17. التنقل والحركة داخل المبنى التعليمي", "17. Transitions Between Locations"),
    ("18. استخدام أدوات التقييم الذاتي وضبط النفس", "18. Self-Management"),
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
    "السلوكيات التنافسية غير الملائمة / Competing Behaviors": 3,
    "التحكم التعليمي والهروب / Instructional Control & Escape": 4,
    "ضعف عمليات الدافعية / Weak Motivating Operations (MOs)": 3,
    "الاعتماد على المساعدة والتلقين / Prompt Dependency": 3,
    "المصاداة غير الوظيفية / Non-functional Echolalia": 2,
    "ضعف ضبط المثير / Defective Stimulus Control": 2,
    "النشاط الحركي الزائد / Hyperactivity": 2,
    "ضعف الطلب الوظيفي / Weak Mand Repertoire": 4,
    "ضعف التسمية / Weak Tact Repertoire": 2,
    "ضعف التقليد الحركي / Weak Motor Imitation": 2,
    "ضعف التقليد الصوتي / Weak Echoic": 2,
    "ضعف المطابقة البصرية / Weak VP-MTS": 1,
    "ضعف مهارات المستمع / Weak Listener Skills": 3,
    "ضعف المداخلات الحوارية / Weak Intraverbal": 3,
    "ضعف المهارات الاجتماعية / Weak Social Skills": 3,
    "التمرير العشوائي / Scrolling": 2,
    "ضعف المسح البصري / Impaired Scanning": 1,
    "عدم ثبات التمييز الشرطي / Conditional Discrimination": 2,
    "الفشل في التعميم / Failure to Generalize": 3,
    "تطلب التعزيز الفوري / Immediate Reinforcement Needed": 3,
    "الاعتماد على المعززات المادية / Tangible Reinforcer Dependency": 3,
    "الانتقائية الحسية / Sensory Defensiveness": 2,
    "سلوكيات التحفيز الذاتي / Self-Stimulation": 2,
    "السلوك القهري والروتين / Obsessive-Compulsive Behavior": 2,
}

INITIAL_OBJECTIVES = {
    "Mand": {
        "ar": "أن يبادر الطفل بطلب 10 معززات أو أنشطة مختلفة تلقائياً وبشكل وظيفي عند توفر الدافعية (MO) وبدون تلقين لفظي.",
        "en": "The learner will spontaneously emit 10 distinct functional mands under appropriate motivating operations (MOs) without vocal prompts.",
    },
    "Listener": {
        "ar": "أن يستجيب الطفل كمستمع لتنفيذ 15 تعليمة حركية وتمييز 25 مثيراً بصرياً من بين مصفوفة مشتتات.",
        "en": "The learner will follow 15 motor instructions and discriminate 25 visual stimuli in a messy array as a listener.",
    },
    "Tact": {
        "ar": "أن يسمّي الطفل 25 عنصراً وفعلاً مألوفاً في البيئة الطبيعية عند رؤيتها دون تلقين صوتي.",
        "en": "The learner will tact 25 familiar items and actions in the natural environment without echoic prompts.",
    },
    "Social": {
        "ar": "أن يبادر الطفل بالتفاعل الاجتماعي مع الأقران (المشاركة، تبادل الأدوار، أو متابعة اهتمام القرين) لـ 5 مرات في الجلسة.",
        "en": "The learner will initiate peer social interactions (sharing, turn-taking, or joint attention) 5 times per session.",
    },
    "Play": {
        "ar": "أن ينخرط الطفل في لعب وظيفي وبنائي مستقل ومتنوع لمدة 10 دقائق متواصلة دون سلوكيات نمطية.",
        "en": "The learner will engage in independent functional and constructive play for 10 consecutive minutes without stereotypy.",
    },
    "Imitation": {
        "ar": "أن يقلد الطفل 15 حركة كبرى ودقيقة مع أشياء وبدونها فور عرض النموذج (S^D).",
        "en": "The learner will imitate 15 gross and fine motor actions with and without objects immediately following the S^D.",
    },
    "Echoic": {
        "ar": "أن يكرر الطفل 20 مقطعاً صوتياً وكلمة ثنائية المقطع بوضوح وتطابق صوتي فور سماعها.",
        "en": "The learner will vocally imitate 20 phonemes and two-syllable words with point-to-point correspondence.",
    },
    "VP-MTS": {
        "ar": "أن يطابق الطفل 25 صورة ومجسماً غير متطابق تماماً (Non-identical) ويصنف حسب الفئة.",
        "en": "The learner will match 25 non-identical pictures/objects and sort items by category.",
    },
    "Vocal": {
        "ar": "أن يصدر الطفل 15 تنويعاً صوتياً وكلمة تلقائية وظيفية أثناء اللعب الحر خلال 30 دقيقة.",
        "en": "The learner will emit 15 varied spontaneous vocalizations and functional words during a 30-minute free-play period.",
    },
    "LRFFC": {
        "ar": "أن يختار الطفل العنصر الصحيح من مصفوفة بناءً على وظيفته أو صفته أو فئته لـ 15 مثيراً.",
        "en": "The learner will select the correct item from an array when given its function, feature, or class across 15 stimuli.",
    },
    "Intraverbal": {
        "ar": "أن يجيب الطفل على 15 سؤالاً حوارياً بسيطاً (ماذا، أين، من) ويكمل العبارات المألوفة دون مثير بصري.",
        "en": "The learner will answer 15 simple WH-questions (what, where, who) and complete fill-in phrases without visual cues.",
    },
    "Group": {
        "ar": "أن يتبع الطفل التعليمات الجماعية والروتين الصفي ضمن مجموعة من 3 أطفال لمدة 15 دقيقة دون هروب.",
        "en": "The learner will follow group instructions and classroom routines within a 3-peer group for 15 minutes without escape.",
    },
    "Linguistic": {
        "ar": "أن يستخدم الطفل جملاً مكونة من 3 كلمات تتضمن الصفات والضمائر وحروف الجر بشكل صحيح.",
        "en": "The learner will emit 3-word phrases incorporating adjectives, pronouns, and prepositions accurately.",
    },
    "Reading": {
        "ar": "أن يطابق الطفل 15 كلمة مكتوبة مع صورها ويميز أصوات الحروف الأساسية.",
        "en": "The learner will match 15 written words to their corresponding pictures and identify basic letter sounds.",
    },
    "Writing": {
        "ar": "أن ينسخ الطفل اسمه و10 حروف وأشكال هندسية بدقة حركية ضمن السطر.",
        "en": "The learner will copy their own name and 10 letters/shapes legibly within lines.",
    },
    "Math": {
        "ar": "أن يطابق الطفل الأرقام (1-10) بالكميات المقابلة ويعدّ الأشياء وظيفياً.",
        "en": "The learner will match numerals (1–10) to corresponding quantities and count objects functionally.",
    },
}

if "lang" not in st.session_state:
  st.session_state.lang = "ar"
if "selected_track" not in st.session_state:
  st.session_state.selected_track = "eval"
if "selected_tool" not in st.session_state:
  st.session_state.selected_tool = "home"
if "menu_drawer_open" not in st.session_state:
  st.session_state.menu_drawer_open = False
if "case_id" not in st.session_state:
  st.session_state.case_id = "PZ-4180"
if "chrono_age" not in st.session_state:
  st.session_state.chrono_age = 48
if "child_code" not in st.session_state:
  st.session_state.child_code = "أ. م."
if "eval_round_idx" not in st.session_state:
  st.session_state.eval_round_idx = 0
if "scores" not in st.session_state:
  st.session_state.scores = DEFAULT_SCORES.copy()
if "pre_scores" not in st.session_state:
  st.session_state.pre_scores = DEFAULT_PRE_SCORES.copy()
if "barriers" not in st.session_state:
  st.session_state.barriers = DEFAULT_BARRIERS.copy()
if "transition_scores" not in st.session_state:
  st.session_state.transition_scores = {ax[0]: 2 for ax in TRANSITION_AXES}
if "grid_cells" not in st.session_state:
  st.session_state.grid_cells = {}

# مسودات وأقفال الحفظ والتعديل لتجنب التغيير العرضي أثناء التصفح على الموبايل
if "scores_draft" not in st.session_state:
  st.session_state.scores_draft = st.session_state.scores.copy()
if "scores_locked" not in st.session_state:
  st.session_state.scores_locked = False

if "barriers_draft" not in st.session_state:
  st.session_state.barriers_draft = st.session_state.barriers.copy()
if "barriers_locked" not in st.session_state:
  st.session_state.barriers_locked = False

if "transition_draft" not in st.session_state:
  st.session_state.transition_draft = st.session_state.transition_scores.copy()
if "transition_locked" not in st.session_state:
  st.session_state.transition_locked = False

# تسمية مرحلة التدخل مرنة وتهيئة بيانات أولية بتواريخ فعلية
if "behavior_phase_label" not in st.session_state:
  st.session_state.behavior_phase_label = "Intervention"
if "behavior_phase_data" not in st.session_state:
  base_dates = [
      (datetime.date.today() - datetime.timedelta(days=8 - i)).strftime("%Y-%m-%d")
      for i in range(9)
  ]
  sample_freqs = [15, 19, 13, 17, 10, 14, 6, 11, 4]
  st.session_state.behavior_phase_data = [
      {
          "date": base_dates[i],
          "label": "خط الأساس" if i < 3 else "التدخل",
          "phase": "Baseline" if i < 3 else "Intervention",
          "freq": sample_freqs[i],
      }
      for i in range(9)
  ]

if "completed_stages" not in st.session_state:
  st.session_state.completed_stages = set()
if "reports_archive" not in st.session_state:
  st.session_state.reports_archive = []

if "student_registry" not in st.session_state:
  st.session_state.student_registry = load_persistent_registry()
if "reveal_real_name_in_reports" not in st.session_state:
  st.session_state.reveal_real_name_in_reports = False

if "admin_unlocked" not in st.session_state:
  st.session_state.admin_unlocked = False
if "admin_pin" not in st.session_state:
  st.session_state.admin_pin = "14574"

if st.query_params.get("go_home") == "1":
  st.session_state.selected_tool = "home"
  st.session_state.menu_drawer_open = False
  st.query_params.clear()
  st.rerun()

query_admin = st.query_params.get("admin", "")
if query_admin == st.session_state.admin_pin:
  st.session_state.admin_unlocked = True
  st.session_state.selected_tool = "admin"

if "cfg_primary_color" not in st.session_state:
  st.session_state.cfg_primary_color = "#0F1E36"
if "cfg_accent_color" not in st.session_state:
  st.session_state.cfg_accent_color = "#D97757"
if "cfg_bg_color" not in st.session_state:
  st.session_state.cfg_bg_color = "#FAF8F5"
if "cfg_hover_color" not in st.session_state:
  st.session_state.cfg_hover_color = "#F1F5FB"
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
if "cfg_clinic_name_ar" not in st.session_state:
  st.session_state.cfg_clinic_name_ar = "بازل | منظومة الاستدلال السلوكي والتدخل الإكلينيكي"
if "cfg_clinic_name_en" not in st.session_state:
  st.session_state.cfg_clinic_name_en = "Puzzle | Clinical Behavioral Reasoning System"
if "cfg_hero_desc_ar" not in st.session_state:
  st.session_state.cfg_hero_desc_ar = (
      "منصة سريرية متكاملة مقسمة إلى مسارين مستقلين: مسار التقييمات الإكلينيكية"
      " (المعالم، العوائق، الانتقالية، المعززات) ومسار برامج التدريب والمتابعة"
      " (ITP, DTT/DTI, الملحقات، والأرشيف)، مع تقارير مرحلية ونهائية مصوّرة."
  )
if "cfg_hero_desc_en" not in st.session_state:
  st.session_state.cfg_hero_desc_en = (
      "An integrated clinical platform organized into two clear tracks: Clinical"
      " Assessments (Milestones, Barriers, Transition, SPA) and Training &"
      " Follow-up (ITP, DTT/DTI, Appendages, Archive), with visual reports."
  )
if "cfg_therapists" not in st.session_state:
  st.session_state.cfg_therapists = [
      "غادة فيصل / Ghada Faisal (IBA / QASP-S)",
      "أخصائي تحليل سلوك 1 / Behavior Therapist 1",
      "أخصائي تحليل سلوك 2 / Behavior Therapist 2",
  ]
if "cfg_objectives" not in st.session_state:
  st.session_state.cfg_objectives = INITIAL_OBJECTIVES.copy()

if "dtt_block_trials" not in st.session_state:
  st.session_state.dtt_block_trials = [
      {"المحاولة": i, "الاستجابة": "C", "نوع المساعدة": "-", "ملاحظات": ""}
      for i in range(1, 11)
  ]
if "dtt_session_notes" not in st.session_state:
  st.session_state.dtt_session_notes = ""
if "dtt_next_step" not in st.session_state:
  st.session_state.dtt_next_step = "الانتقال إلى MT2 / Move to MT2"
if "dtt_dc_status" not in st.session_state:
  st.session_state.dtt_dc_status = False

if "spa_items_6" not in st.session_state:
  st.session_state.spa_items_6 = {
      "A": "فقاعات الصابون / Bubbles",
      "B": "سيارة ضوئية / Light-up Car",
      "C": "مكعبات تركيب / Blocks",
      "D": "كرة مطاطية / Bouncy Ball",
      "E": "كتاب صوتي / Sound Book",
      "F": "صلصال / Play-Doh",
  }
if "spa_paired_choices" not in st.session_state:
  st.session_state.spa_paired_choices = {i: "A" for i in range(1, 16)}
if "spa_top_reinforcers" not in st.session_state:
  st.session_state.spa_top_reinforcers = ["فقاعات الصابون / Bubbles", "سيارة ضوئية / Light-up Car"]

if "tracking_items" not in st.session_state:
  st.session_state.tracking_items = [
      {
          "المجال": "الطلب / Mand",
          "الهدف / المثير (SD)": "طلب ماء أو عصير تلقائياً / Request water or juice",
          "تاريخ التقديم": "التقييم / Assessment",
          "نتائج الفحص الأسبوعي": ["Y", "Y"],
          "تاريخ الإتقان": "قيد التدريب / In Training",
          "ملاحظات التعميم": "مع الأخصائي والأم / Therapist & Mother",
      },
      {
          "المجال": "التسمية / Tact",
          "الهدف / المثير (SD)": "ما هذا؟ (تفاحة، سيارة، كرة) / What is it?",
          "تاريخ التقديم": "2026-12-01",
          "نتائج الفحص الأسبوعي": ["Y", "Y", "Y"],
          "تاريخ الإتقان": "2026-12-10",
          "ملاحظات التعميم": "معمم عبر 3 بيئات / 3 Settings",
      },
  ]
if "mastered_items" not in st.session_state:
  st.session_state.mastered_items = [
      "مطابقة الألوان الأساسية / Matching Primary Colors",
      "تقليد التصفيق ورفع اليدين / Imitating Clapping & Raising Hands",
      "تسمية: تفاحة، سيارة، كرة / Tact: Apple, Car, Ball",
  ]
if "cumulative_history" not in st.session_state:
  st.session_state.cumulative_history = [
      {"الأسبوع": "W1", "التاريخ": "2026-11-01", "المهارات المتقنة التراكمية": 2, "الحالة": "اعتيادي / Regular", "ملاحظة": "إتقان هدفين / 2 Mastered"},
      {"الأسبوع": "W2", "التاريخ": "2026-11-08", "المهارات المتقنة التراكمية": 5, "الحالة": "اعتيادي / Regular", "ملاحظة": "إتقان 3 أهداف / 3 Mastered"},
      {"الأسبوع": "W3", "التاريخ": "2026-11-15", "المهارات المتقنة التراكمية": None, "الحالة": "غياب أسبوع كامل / Data Path Break", "ملاحظة": "غياب الطالب / Absent"},
      {"الأسبوع": "W4", "التاريخ": "2026-11-22", "المهارات المتقنة التراكمية": 9, "الحالة": "اعتيادي / Regular", "ملاحظة": "العودة وإتقان 4 أهداف"},
      {"الأسبوع": "W5", "التاريخ": "2026-11-29", "المهارات المتقنة التراكمية": 9, "الحالة": "حضور جزئي / Plateau", "ملاحظة": "جلسة واحدة / 1 Session"},
  ]

is_ar = st.session_state.lang == "ar"
dir_css = "RTL" if is_ar else "LTR"
align_css = "right" if is_ar else "left"
border_side = "border-right" if is_ar else "border-left"


def tr(ar_text, en_text):
  return ar_text if is_ar else en_text


def fmt_num(val):
  return f"{int(val)}" if float(val).is_integer() else f"{val:.1f}"


def archive_report(report_title, report_type, file_name, file_bytes, mime_type, stage_id=None):
  if stage_id:
    st.session_state.completed_stages.add(stage_id)
  exists = any(r["file_name"] == file_name for r in st.session_state.reports_archive)
  if not exists:
    st.session_state.reports_archive.insert(0, {
        "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "case_id": st.session_state.case_id,
        "child_code": st.session_state.child_code,
        "title": report_title,
        "type": report_type,
        "file_name": file_name,
        "bytes": file_bytes,
        "mime": mime_type,
    })


p_col = st.session_state.cfg_primary_color
a_col = st.session_state.cfg_accent_color
bg_col = st.session_state.cfg_bg_color
hov_col = st.session_state.cfg_hover_color

# منع الترجمة التلقائية للمتصفح لتجنب تشويه المصطلحات وأخطاء React removeChild
st.markdown(
    '<meta name="google" content="notranslate"><link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css">',
    unsafe_allow_html=True,
)
st.markdown(
    "<script>try{document.documentElement.setAttribute('translate','no');document.documentElement.classList.add('notranslate');}catch(e){}</script>",
    unsafe_allow_html=True,
)

action_arrow_code = "\\F12E" if is_ar else "\\F138"

raw_css = f"""
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&family=Plus+Jakarta+Sans:wght@500;600;700;800&display=swap');
@keyframes smoothSlideIn {{ from {{ opacity: 0; transform: translateY(6px); }} to {{ opacity: 1; transform: translateY(0); }} }}
@keyframes shimmerSweep {{ 0% {{ background-position: -200% center; }} 100% {{ background-position: 200% center; }} }}
html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{ direction: LTR !important; font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; background: linear-gradient(180deg, #F8FAFC 0%, #FFFFFF 35%, #FAF8F5 100%) !important; color: {p_col} !important; max-width: 100vw !important; overflow-x: hidden !important; }}
section[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"], #MainMenu, footer, header {{ display: none !important; position: fixed !important; left: -9999px !important; width: 0px !important; height: 0px !important; opacity: 0 !important; pointer-events: none !important; }}
.block-container {{ direction: {dir_css} !important; text-align: {align_css} !important; padding-left: 0.9rem !important; padding-right: 0.9rem !important; padding-top: 0.85rem !important; max-width: 780px !important; box-sizing: border-box !important; }}
label, p, h1, h2, h3, h4, h5, h6, .stMarkdown, [data-testid="stWidgetLabel"] {{ direction: {dir_css} !important; text-align: {align_css} !important; font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; color: {p_col} !important; word-wrap: break-word !important; }}
.bi {{ vertical-align: -0.12em; display: inline-block; }}
[data-baseweb="select"], [data-baseweb="select"] > div, [data-baseweb="popover"], ul[role="listbox"], li[role="option"], [data-testid="stSelectbox"] div {{ direction: {dir_css} !important; text-align: {align_css} !important; font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; font-size: 12px !important; }}
[data-baseweb="select"] > div {{ background-color: #FFFFFF !important; border-radius: 10px !important; border: 1px solid #E2E8F0 !important; }}
[data-testid="stHorizontalBlock"] {{ direction: {dir_css} !important; width: 100% !important; max-width: 100% !important; box-sizing: border-box !important; gap: 8px !important; align-items: stretch !important; }}
[data-testid="stColumn"], [data-testid="column"] {{ min-width: 0 !important; box-sizing: border-box !important; }}
[data-testid="stHorizontalBlock"]:has(.st-key-toggle_main_drawer) {{ background: linear-gradient(135deg, #FFFFFF 0%, {bg_col} 100%) !important; border: 1px solid #DFD8CE !important; border-top: 3px solid {a_col} !important; border-radius: 15px !important; padding: 6px 12px !important; margin-bottom: 10px !important; box-shadow: 0 6px 18px rgba(15, 30, 54, 0.05) !important; align-items: center !important; }}
@media (max-width: 640px) {{
[data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) {{ display: flex !important; flex-direction: row !important; flex-wrap: nowrap !important; width: 100% !important; gap: 6px !important; align-items: center !important; }}
[data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) > [data-testid="stColumn"], [data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) > [data-testid="column"] {{ flex: 1 1 0px !important; width: 0px !important; min-width: 0px !important; max-width: 100% !important; }}
[data-testid="stHorizontalBlock"]:has(input), [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) {{ flex-direction: column !important; }}
[data-testid="stHorizontalBlock"]:has(input) > [data-testid="stColumn"], [data-testid="stHorizontalBlock"]:has(input) > [data-testid="column"], [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) > [data-testid="stColumn"], [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) > [data-testid="column"] {{ width: 100% !important; min-width: 100% !important; flex: 1 1 100% !important; }}
}}
.top-logo-link {{ display: flex; align-items: center; justify-content: center; width: 58px; height: 50px; background: transparent !important; border: none !important; box-shadow: none !important; padding: 0; margin-right: auto; margin-left: 0; cursor: pointer; text-decoration: none !important; transition: transform 0.25s cubic-bezier(0.34, 1.56, 0.64, 1); overflow: visible; }}
.top-logo-link:hover {{ transform: scale(1.08); }}
.top-logo-link img {{ width: 100%; height: 100%; object-fit: contain; mix-blend-mode: multiply !important; filter: contrast(1.06); }}
.luxury-brand-hero {{ direction: {dir_css} !important; background: linear-gradient(135deg, #FFFFFF 0%, {bg_col} 100%); border: 1px solid #E5DFD6; border-top: 3px solid {a_col}; border-radius: 16px; padding: 14px 16px; margin-top: 4px; margin-bottom: 12px; box-shadow: 0 8px 22px rgba(15, 30, 54, 0.04); animation: smoothSlideIn 0.45s ease-out; text-align: center !important; width: 100%; box-sizing: border-box; transition: box-shadow 0.3s ease, transform 0.3s ease; }}
.luxury-brand-hero:hover {{ box-shadow: 0 12px 28px rgba(15, 30, 54, 0.08); }}
.luxury-badge-pill {{ display: inline-block; background: linear-gradient(90deg, {p_col}, #25477A, {p_col}); background-size: 200% auto; animation: shimmerSweep 6s linear infinite; color: #FFFFFF !important; padding: 3px 12px; border-radius: 50px; font-size: 10px; font-weight: 700; margin-bottom: 6px; }}
.luxury-platform-name {{ font-size: clamp(14.5px, 3.6vw, 17.5px) !important; font-weight: 800 !important; color: {p_col} !important; line-height: 1.45 !important; margin: 2px 0 8px 0 !important; text-align: center !important; }}
.luxury-hero-desc {{ font-size: 11.5px !important; color: #475569 !important; line-height: 1.65 !important; border-top: 1px dashed #E2DDD5; padding-top: 8px; margin: 0; text-align: center !important; font-weight: 500; }}
.breadcrumb-bar {{ direction: {dir_css} !important; font-size: 11px; color: #64748B; padding: 5px 4px; margin-bottom: 10px; border-bottom: 1px solid #EEF2F6; }}
.breadcrumb-bar span {{ color: {p_col}; font-weight: 800; }}
.footer-executive-panel {{ direction: {dir_css} !important; background: linear-gradient(145deg, {p_col} 0%, #16294A 100%); color: #FFFFFF !important; border-radius: 18px; padding: 18px 16px; margin-top: 20px; box-shadow: 0 12px 28px rgba(15, 30, 54, 0.16); border-top: 3px solid {a_col}; animation: smoothSlideIn 0.5s ease-out; }}
.footer-executive-panel div, .footer-executive-panel span, .footer-executive-panel p {{ color: #FFFFFF !important; }}
.footer-section-title {{ font-size: 12.5px; font-weight: 800; text-align: center !important; margin-bottom: 4px; }}
.footer-accent-bar {{ width: 36px; height: 2.5px; background-color: {a_col}; border-radius: 4px; margin: 0 auto 10px auto; }}
.contact-grid {{ display: flex; flex-direction: column; gap: 6px; max-width: 330px; margin: 0 auto 12px auto; }}
.contact-item-row {{ display: flex; align-items: center; gap: 8px; background: rgba(255, 255, 255, 0.05); border: 1px solid rgba(255, 255, 255, 0.12); border-radius: 10px; padding: 6px 10px; font-size: 11px; font-weight: 600; text-decoration: none !important; color: #F8FAFC !important; transition: all 0.25s ease; }}
.contact-item-row:hover {{ background: rgba(217, 119, 87, 0.16); border-color: rgba(217, 119, 87, 0.45); transform: translateX(-3px); }}
.contact-icon-box {{ width: 24px; height: 24px; border-radius: 7px; background: rgba(217, 119, 87, 0.16); display: flex; align-items: center; justify-content: center; font-size: 12px; color: #F5B7A6 !important; flex-shrink: 0; }}
.accreditations-row {{ display: flex; justify-content: center; align-items: center; gap: 9px; flex-wrap: wrap; margin: 8px 0 12px 0; }}
.acc-circle-badge {{ width: 78px; height: 78px; border-radius: 50%; background: rgba(255, 255, 255, 0.04); border: 1.5px solid rgba(217, 119, 87, 0.38); display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center !important; padding: 4px; transition: transform 0.25s cubic-bezier(0.34, 1.56, 0.64, 1), border-color 0.25s ease, background 0.25s ease; }}
.acc-circle-badge:hover {{ transform: translateY(-3px) scale(1.05); border-color: {a_col}; background: rgba(217, 119, 87, 0.12); }}
.acc-stars {{ font-size: 7.5px; letter-spacing: 1.5px; margin-bottom: 1px; color: #F5B7A6 !important; }}
.acc-code {{ font-size: 11px; font-weight: 800; color: #FFFFFF !important; }}
.acc-desc {{ font-size: 8px; color: #CBD5E1 !important; line-height: 1.2; }}
.drawer-panel {{ direction: {dir_css} !important; background-color: #FFFFFF; border: 1px solid #E2DDD5; border-top: 3px solid {a_col}; border-radius: 14px; padding: 12px; margin-top: 6px; margin-bottom: 12px; box-shadow: 0 12px 26px rgba(15, 30, 54, 0.08); animation: smoothSlideIn 0.25s ease-out; }}
.drawer-panel div.stButton > button:hover {{ background: linear-gradient(90deg, {bg_col} 0%, #FFFFFF 100%) !important; border-color: {a_col} !important; {border_side}: 4px solid {a_col} !important; transform: translateX({'-4px' if is_ar else '4px'}) !important; box-shadow: 0 6px 16px rgba(217, 119, 87, 0.14) !important; }}
.guide-box {{ direction: {dir_css} !important; background-color: {bg_col}; border: 1px solid #E6E2DA; {border_side}: 3.5px solid {a_col}; padding: 10px 13px; border-radius: 11px; margin-bottom: 12px; font-size: 11.5px; line-height: 1.65; color: {p_col}; animation: smoothSlideIn 0.35s ease-out; }}
.section-header-pill {{ direction: {dir_css} !important; background: linear-gradient(90deg, #F1F5FB 0%, #FFFFFF 100%); color: {p_col}; {border_side}: 3.5px solid {a_col}; padding: 7px 13px; border-radius: 10px; font-size: 12px; font-weight: 800; margin: 12px 0 8px 0; border-top: 1px solid #E8EEF6; border-bottom: 1px solid #E8EEF6; }}
.track-badge-strip {{ direction: {dir_css} !important; display: flex; align-items: center; gap: 8px; font-size: 12.5px; font-weight: 800; color: {p_col}; margin-bottom: 8px; padding: 6px 10px; background-color: {bg_col}; border: 1px solid #E5DFD6; border-radius: 10px; }}
.track-badge-strip i {{ color: {a_col}; font-size: 15px; }}
.track-card-box {{ direction: {dir_css} !important; height: 92px; display: flex; flex-direction: column; align-items: center; justify-content: center; background: #FFFFFF; border: 1px solid #DCE3F0; border-top: 3px solid transparent; border-bottom: none; border-radius: 14px 14px 0 0; padding: 10px 8px; text-align: center !important; box-sizing: border-box; transition: all 0.22s ease; }}
.track-card-box.active {{ border-color: {a_col}; border-top: 3px solid {a_col}; background: linear-gradient(180deg, {bg_col} 0%, #FFFFFF 100%); }}
.track-card-box i {{ font-size: 21px; color: {a_col}; display: block; margin-bottom: 6px; }}
.track-card-box-title {{ font-size: 11.5px; font-weight: 800; color: {p_col}; line-height: 1.3; }}
.st-key-pick_track_eval div.stButton > button, .st-key-pick_track_train div.stButton > button {{ border-radius: 0 0 14px 14px !important; margin-top: -12px !important; background: linear-gradient(180deg, #FFFFFF 0%, {bg_col} 100%) !important; font-size: 11px !important; height: 36px !important; min-height: 36px !important; padding: 4px 6px !important; white-space: nowrap !important; }}
.st-key-pick_track_eval div.stButton > button p, .st-key-pick_track_train div.stButton > button p {{ white-space: nowrap !important; font-size: 11px !important; }}
.st-key-pick_track_eval div.stButton > button p::after, .st-key-pick_track_train div.stButton > button p::after {{ content: "{action_arrow_code}"; font-family: "bootstrap-icons"; color: {a_col}; margin-right: 5px; margin-left: 5px; vertical-align: -0.15em; font-size: 12px; }}
.st-key-switch_lang_btn div.stButton > button p::before {{ content: "\\F3EE"; font-family: "bootstrap-icons"; color: {a_col}; margin-right: 5px; margin-left: 5px; vertical-align: -0.14em; font-size: 12px; }}
[data-baseweb="input"], [data-baseweb="base-input"] {{ background-color: #FFFFFF !important; border-radius: 10px !important; border: 1px solid #E2E8F0 !important; direction: LTR !important; }}
[data-baseweb="input"] input {{ text-align: {align_css} !important; font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; font-weight: 700 !important; font-size: 12px !important; color: {p_col} !important; }}
div.stButton > button {{ direction: {dir_css} !important; width: 100% !important; max-width: 100% !important; border-radius: 11px !important; border: 1px solid #DCE3F0 !important; background-color: #FFFFFF !important; color: {p_col} !important; padding: 8px 10px !important; font-size: 11.5px !important; font-weight: 700 !important; transition: all 0.22s cubic-bezier(0.16, 1, 0.3, 1) !important; box-shadow: 0 2px 6px rgba(15, 30, 54, 0.03) !important; min-height: 38px !important; height: auto !important; white-space: normal !important; word-wrap: break-word !important; line-height: 1.35 !important; }}
div.stButton > button:hover {{ border-color: {a_col} !important; background-color: {hov_col} !important; color: {p_col} !important; transform: translateY(-2px); box-shadow: 0 6px 14px rgba(15, 30, 54, 0.08) !important; }}
div.stButton > button:active, div.stButton > button:focus, div.stButton > button:focus:not(:active) {{ border-color: {a_col} !important; background-color: #E6ECF8 !important; color: {p_col} !important; outline: none !important; }}
div.stButton > button p, div.stButton > button span, div.stButton > button div {{ color: {p_col} !important; white-space: normal !important; }}
div.stDownloadButton > button {{ direction: {dir_css} !important; background: linear-gradient(135deg, {a_col} 0%, #C86242 100%) !important; color: #FFFFFF !important; border: none !important; border-radius: 11px !important; font-weight: 700 !important; font-size: 12px !important; padding: 10px 15px !important; white-space: normal !important; height: auto !important; box-shadow: 0 4px 12px rgba(217, 119, 87, 0.24) !important; transition: all 0.22s ease !important; }}
div.stDownloadButton > button:hover {{ transform: translateY(-2px); box-shadow: 0 8px 18px rgba(217, 119, 87, 0.34) !important; }}
div.stDownloadButton > button p, div.stDownloadButton > button span {{ color: #FFFFFF !important; }}
[data-testid="stMetric"] {{ direction: {dir_css} !important; background: linear-gradient(180deg, #FFFFFF 0%, {bg_col} 100%) !important; border: 1px solid #E5DFD6 !important; border-top: 2.5px solid {a_col} !important; padding: 8px 8px !important; border-radius: 11px !important; box-shadow: 0 2px 8px rgba(15, 30, 54, 0.03) !important; transition: transform 0.2s ease !important; }}
[data-testid="stMetric"]:hover {{ transform: translateY(-1px); }}
[data-testid="stMetricLabel"] p {{ font-size: 10px !important; font-weight: 700 !important; }}
[data-testid="stMetricValue"] {{ color: {p_col} !important; font-weight: 800 !important; font-size: 14.5px !important; }}
.clinical-card {{ direction: {dir_css} !important; background: #FFFFFF; border: 1px solid #E2E8F0; {border_side}: 3.5px solid {a_col}; padding: 10px 12px; border-radius: 11px; margin-bottom: 8px; color: {p_col}; font-size: 11.5px; line-height: 1.6; box-shadow: 0 2px 6px rgba(15, 30, 54, 0.02); animation: smoothSlideIn 0.35s ease-out; }}
.lvl-header-1 {{ background-color: #FCECE8; color: #8A3A24; border: 1px solid #F5C6B8; padding: 6px; border-radius: 8px; font-weight: 800; font-size: 11.5px; text-align: center; margin: 6px 0; }}
.lvl-header-2 {{ background-color: #EEF1F8; color: #0F1E36; border: 1px solid #CFD8EB; padding: 6px; border-radius: 8px; font-weight: 800; font-size: 11.5px; text-align: center; margin: 6px 0; }}
.lvl-header-3 {{ background-color: #E6F0EC; color: #1D4A3A; border: 1px solid #C2DDD3; padding: 6px; border-radius: 8px; font-weight: 800; font-size: 11.5px; text-align: center; margin: 6px 0; }}
[data-baseweb="tab-list"] {{ direction: {dir_css} !important; gap: 5px; border-bottom: 1px solid #E2E8F0 !important; flex-wrap: wrap !important; }}
button[data-baseweb="tab"] {{ font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; font-weight: 700 !important; font-size: 11px !important; color: #64748B !important; }}
button[data-baseweb="tab"][aria-selected="true"] {{ color: {p_col} !important; }}
[data-baseweb="tab-highlight"] {{ background-color: {a_col} !important; height: 2.5px !important; }}
[data-testid="stTable"] {{ direction: {dir_css} !important; background-color: #FFFFFF !important; border-radius: 11px; border: 1px solid #E2E8F0 !important; overflow-x: auto !important; }}
th, td {{ text-align: {align_css} !important; font-family: 'Cairo', 'Plus Jakarta Sans', sans-serif !important; font-size: 11.5px !important; }}
"""
clean_css = "".join(line.strip() for line in raw_css.splitlines() if line.strip())
st.markdown(f"<style>{clean_css}</style>", unsafe_allow_html=True)


def render_lock_controls(prefix, locked_key, draft_key, target_key):
  is_locked = st.session_state[locked_key]

  if is_locked:
    status_html = (
        f"<div style='display:flex; align-items:center; gap:8px; "
        f"background:#ECFDF5; border:1px solid #A7F3D0; {border_side}:3.5px solid #059669; "
        f"border-radius:11px; padding:8px 12px; margin-bottom:8px; font-size:11.5px; "
        f"font-weight:700; color:#065F46;'>"
        f"<i class='bi bi-shield-check' style='font-size:15px; color:#059669;'></i>"
        f"<span>{tr('القيم محفوظة ومقفلة (لن تتغير أثناء التصفح)', 'Values saved & locked against scroll edits')}</span>"
        f"</div>"
    )
  else:
    status_html = (
        f"<div style='display:flex; align-items:center; gap:8px; "
        f"background:{bg_col}; border:1px solid #E5DFD6; {border_side}:3.5px solid {a_col}; "
        f"border-radius:11px; padding:8px 12px; margin-bottom:8px; font-size:11.5px; "
        f"font-weight:700; color:{p_col};'>"
        f"<i class='bi bi-pencil-square' style='font-size:15px; color:{a_col};'></i>"
        f"<span>{tr('وضع التعديل: اضغط «حفظ القيم» لاعتمادها', 'Edit mode: click Save Values to apply')}</span>"
        f"</div>"
    )

  st.markdown(status_html, unsafe_allow_html=True)

  if is_locked:
    if st.button(tr("تعديل القيم", "Edit Values"), key=f"btn_edit_{prefix}", use_container_width=True):
      st.session_state[draft_key] = st.session_state[target_key].copy()
      st.session_state[locked_key] = False
      st.rerun()
  else:
    act_col1, act_col2 = st.columns(2)
    with act_col1:
      if st.button(tr("إلغاء التعديلات", "Discard"), key=f"btn_cancel_{prefix}", use_container_width=True):
        st.session_state[draft_key] = st.session_state[target_key].copy()
        st.session_state[locked_key] = True
        st.rerun()
    with act_col2:
      if st.button(tr("حفظ القيم", "Save Values"), key=f"btn_save_{prefix}", use_container_width=True):
        st.session_state[target_key] = st.session_state[draft_key].copy()
        st.session_state[locked_key] = True
        st.rerun()


def calc_dev_age(total_pts):
  if total_pts <= 25:
    return round((total_pts / 25) * 12)
  elif total_pts <= 75:
    return round(12 + ((total_pts - 25) / 50) * 18)
  else:
    return round(30 + ((total_pts - 75) / 95) * 18)


case_id = st.session_state.case_id
chrono_age = st.session_state.chrono_age
total_milestones = sum(st.session_state.scores.values())
pre_total_milestones = sum(st.session_state.pre_scores.values())
dev_age = calc_dev_age(total_milestones)
pre_dev_age = calc_dev_age(pre_total_milestones)
clinical_gap = max(0, chrono_age - dev_age)
total_barriers = sum(st.session_state.barriers.values())
total_transition = sum(st.session_state.transition_scores.values())
today_str = datetime.date.today().strftime("%Y-%m-%d")

rounds_options = [
    ("التقييم الأول (الخط القاعدي)", "Initial Assessment (Baseline)"),
    ("التقييم الثاني", "2nd Assessment"),
    ("التقييم الثالث", "3rd Assessment"),
    ("التقييم الرابع", "4th Assessment"),
]
eval_round_label = tr(
    rounds_options[st.session_state.eval_round_idx][0],
    rounds_options[st.session_state.eval_round_idx][1],
)


def get_placement_recommendation(t_score):
  if t_score <= 35:
    return tr(
        "التنسيب المنخفض (18 – 35 نقطة): يتطلب تدخلاً سلوكياً مكثفاً فردياً (1:1) في بيئة عالية الضبط والهيكلة للتركيز على المعالم التأسيسية وخفض عوائق التعلم.",
        "Low Transition Score (18–35): Requires intensive 1:1 behavioral intervention in a highly structured setting focusing on foundational milestones and barrier reduction.",
    )
  elif t_score <= 60:
    return tr(
        "التنسيب المتوسط (36 – 60 نقطة): يؤهل الطفل للدمج الجزئي أو الالتحاق بصفوف التمكين والتربية الخاصة الصغيرة، مع مساندة فردية للأنشطة الأكاديمية والاجتماعية المعقدة.",
        "Moderate Transition Score (36–60): Candidate for partial inclusion or small specialized classrooms with targeted 1:1 support for complex academic/social tasks.",
    )
  else:
    return tr(
        "التنسيب المرتفع (61 – 90 نقطة): جاهزية متقدمة للانتقال نحو الدمج الكامل في الصفوف الاعتيادية (LRE)، مع إمكانية توفير دعم ميسر (Shadow Teacher) أو استشارات دورية فقط.",
        "High Transition Score (61–90): Strong readiness for full inclusion in a Least Restrictive Environment (LRE) with minimal shadow support or periodic consultation.",
    )


def get_clinical_findings():
  findings = []
  if clinical_gap >= 18:
    f_ar = f"فجوة نمائية مرتفعة ({clinical_gap} شهراً): الفرق بين العمر الزمني ({chrono_age} شهراً) والعمر التطوري ({dev_age} شهراً) يستوجب برنامج تدخل سلوكي مكثف (25–30 ساعة أسبوعياً)."
    f_en = f"High Developmental Gap ({clinical_gap} mos): Difference between chronological age ({chrono_age} mos) and developmental age ({dev_age} mos) indicates intensive ABA intervention (25–30 hrs/week)."
    findings.append(tr(f_ar, f_en))
  elif clinical_gap > 0:
    f_ar = f"فجوة نمائية متوسطة ({clinical_gap} شهراً): يُوصى بتكثيف التدريب على المهارات المحورية لسد الفجوة النمائية."
    f_en = f"Moderate Developmental Gap ({clinical_gap} mos): Focused training on pivotal verbal operants is recommended to close the developmental gap."
    findings.append(tr(f_ar, f_en))
  else:
    findings.append(tr("توافق نمائي جيد: مستوى الأداء الوظيفي متقارب مع العمر الزمني.", "Age-Appropriate Alignment: Functional repertoire aligns closely with chronological age."))

  vp_sc = st.session_state.scores["VP-MTS"]
  mand_sc = st.session_state.scores["Mand"]
  if (vp_sc - mand_sc) >= 5.0:
    s_ar = f"تباين إجرائي ومهارات معزولة (Splinter Skills): تفوق ملحوظ في الإدراك البصري والمطابقة ({fmt_num(vp_sc)}/15) مقابل ضعف حاد في الطلب الوظيفي ({fmt_num(mand_sc)}/15)؛ يجب استثمار القوة البصرية كمدخل لتأسيس الطلب."
    s_en = f"Operant Discrepancy (Splinter Skills): Strong VP-MTS ({fmt_num(vp_sc)}/15) versus weak Mand repertoire ({fmt_num(mand_sc)}/15); leverage visual strengths to establish functional manding."
    findings.append(tr(s_ar, s_en))

  critical_b = [k for k, v in st.session_state.barriers.items() if v >= 3]
  if critical_b:
    b_ar = f"عوائق حرجة (درجة 3–4) في {len(critical_b)} محاور: تتطلب خطة تدخل سلوكي مخصصة (BIP) قبل أو بالتوازي مع تدريس المعالم النمائية."
    b_en = f"Critical Barriers (Score 3–4) across {len(critical_b)} items: Requires an individualized Behavior Intervention Plan (BIP) prior to or alongside milestone instruction."
    findings.append(tr(b_ar, b_en))

  findings.append(get_placement_recommendation(total_transition))
  return findings


def make_milestones_chart_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(8.5, 5.5))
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
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_barriers_chart_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(8.8, 6.8))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  b_labels = [k.split(" / ")[1] if " / " in k else k for k in st.session_state.barriers.keys()][::-1]
  b_vals = list(st.session_state.barriers.values())[::-1]
  b_colors = [a_col if v >= 3 else (p_col if v == 2 else "#94A3B8") for v in b_vals]
  ax.barh(b_labels, b_vals, color=b_colors, height=0.6)
  ax.axvline(3, color=a_col, linestyle="--", linewidth=1.2, label="Critical BIP Threshold (3)")
  ax.set_xlim(0, 4.5)
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.set_title(f"Learning Barriers Profile (24 Items) | Case {case_id}", color=p_col, fontweight="bold")
  ax.legend(loc="lower right")
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_transition_chart_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(8.8, 6.0))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  t_labels = [ax_en for _, ax_en in TRANSITION_AXES][::-1]
  t_vals = [st.session_state.transition_scores[ax_ar] for ax_ar, _ in TRANSITION_AXES][::-1]
  t_colors = [a_col if v <= 2 else p_col for v in t_vals]
  ax.barh(t_labels, t_vals, color=t_colors, height=0.6)
  ax.set_xlim(0, 5.5)
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.set_title(f"Transition & LRE Readiness Profile (18 Axes) | Case {case_id}", color=p_col, fontweight="bold")
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_spa_chart_buf():
  plt.close("all")
  counts = {k: list(st.session_state.spa_paired_choices.values()).count(k) for k in ["A", "B", "C", "D", "E", "F"]}
  ranked = sorted(counts.items(), key=lambda x: x[1], reverse=True)
  c_labels = [f"Item {c}" for c, _ in ranked]
  c_pcts = [round((cnt / 5) * 100, 1) for _, cnt in ranked]
  c_cols = [a_col if p >= 60 else (p_col if p >= 40 else "#94A3B8") for p in c_pcts]
  fig, ax = plt.subplots(figsize=(8.2, 4.0))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  bars = ax.bar(c_labels, c_pcts, color=c_cols, width=0.5)
  ax.axhline(60, color=a_col, linestyle="--", linewidth=1.2, label="HP Threshold (60%)")
  ax.set_ylim(0, 115)
  ax.set_ylabel("Selection Percentage (%)")
  ax.set_title(f"SPA Reinforcer Hierarchy | Case {case_id}", color=p_col, fontweight="bold")
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  for b, pv in zip(bars, c_pcts):
    ax.text(b.get_x() + b.get_width() / 2, pv + 3, f"{fmt_num(pv)}%", ha="center", fontweight="bold", color=p_col)
  ax.legend(loc="upper right")
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_cumulative_chart_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(8.5, 4.3))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  x_idx = np.arange(len(st.session_state.cumulative_history))
  x_lbls = [f"{r['الأسبوع']}\n({r['التاريخ']})" for r in st.session_state.cumulative_history]
  y_v = [r["المهارات المتقنة التراكمية"] if r["المهارات المتقنة التراكمية"] is not None else np.nan for r in st.session_state.cumulative_history]
  ax.plot(x_idx, y_v, marker="o", color=p_col, linewidth=2.5, markersize=8)
  for i, r in enumerate(st.session_state.cumulative_history):
    val = r["المهارات المتقنة التراكمية"]
    if val is not None:
      ax.annotate(f"{int(val)}", (x_idx[i], val), textcoords="offset points", xytext=(0, 8), ha="center", fontweight="bold", color=a_col)
    if "Phase Change" in r["الحالة"]:
      ax.axvline(x_idx[i] - 0.5, color=a_col, linestyle="--", linewidth=1.8)
  valid_y = [v for v in y_v if not np.isnan(v)]
  ax.set_xticks(x_idx)
  ax.set_xticklabels(x_lbls, fontsize=8.5)
  ax.set_ylim(0, max(valid_y + [15]) + 6)
  ax.set_ylabel("Cumulative Skills Acquired")
  ax.set_title(f"Cumulative Acquisition Record | Case {case_id}", color=p_col, fontweight="bold")
  ax.grid(True, linestyle=":", alpha=0.6)
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_prepost_chart_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(8.5, 6.2))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)
  d_list = list(st.session_state.scores.keys())[::-1]
  y_p = np.arange(len(d_list))
  pre_vals = [st.session_state.pre_scores[k] for k in d_list]
  post_vals = [st.session_state.scores[k] for k in d_list]

  for y_i, pre_v, post_v in zip(y_p, pre_vals, post_vals):
    line_col = a_col if post_v >= pre_v else "#CBD5E1"
    ax.plot([pre_v, post_v], [y_i, y_i], color=line_col, linewidth=2.2, alpha=0.9, zorder=2)

  ax.scatter(pre_vals, y_p, color="#94A3B8", s=60, label="Pre (Baseline)", zorder=3)
  ax.scatter(post_vals, y_p, color=p_col, s=72, label="Post (Current)", zorder=4)

  ax.set_yticks(y_p)
  ax.set_yticklabels(d_list)
  ax.set_xlim(0, 16.2)
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.set_xlabel("Score")
  ax.set_title(f"Pre vs. Post Connected Profile | Case {case_id}", color=p_col, fontweight="bold")
  ax.grid(axis="x", linestyle=":", alpha=0.55)
  ax.legend(loc="lower right")
  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def _format_phase_tick_label(raw_label: str) -> str:
  lbl = str(raw_label).strip()
  for sep in ("-", "/"):
    if sep in lbl:
      parts = lbl.split(sep)
      if len(parts) == 3 and all(p.isdigit() for p in parts):
        if len(parts[0]) == 4:
          return f"{parts[1]}/{parts[2]}"
        return f"{parts[0]}/{parts[1]}"
  return lbl[:10]


def make_behavior_phase_chart_buf():
  plt.close("all")
  data = st.session_state.behavior_phase_data
  base_pts = [(i, r) for i, r in enumerate(data) if r["phase"] == "Baseline"]
  int_pts = [(i, r) for i, r in enumerate(data) if r["phase"] != "Baseline"]

  n_pts = max(len(data), 1)
  fig_w = max(8.8, min(14.0, 0.72 * n_pts + 3.2))
  fig, ax = plt.subplots(figsize=(fig_w, 4.9))
  fig.patch.set_facecolor("#FFFFFF")
  ax.set_facecolor(bg_col)

  if base_pts:
    bx = [i for i, _ in base_pts]
    by = [r["freq"] for _, r in base_pts]
    ax.plot(bx, by, marker="o", color=p_col, linewidth=2.4, markersize=7, label="Baseline", zorder=3)
    for x_i, y_i in zip(bx, by):
      ax.annotate(f"{int(y_i)}", (x_i, y_i), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold", color=p_col)

  phase_lbl = st.session_state.behavior_phase_label or "Intervention"
  if int_pts:
    ix = [i for i, _ in int_pts]
    iy = [r["freq"] for _, r in int_pts]
    ax.plot(ix, iy, marker="o", color=a_col, linewidth=2.4, markersize=7, label=phase_lbl, zorder=3)
    for x_i, y_i in zip(ix, iy):
      ax.annotate(f"{int(y_i)}", (x_i, y_i), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold", color=a_col)

  if base_pts and int_pts:
    phase_x = int_pts[0][0] - 0.5
    ax.axvline(phase_x, color="#2563EB", linestyle="--", linewidth=1.8, label="Phase-Change Line")
    top_y = max([r["freq"] for r in data] + [10]) * 1.18
    ax.text(base_pts[-1][0] / 2, top_y * 0.94, "Baseline", ha="center", fontsize=9.5, fontweight="bold", color=p_col)
    ax.text((int_pts[0][0] + int_pts[-1][0]) / 2, top_y * 0.94, phase_lbl, ha="center", fontsize=9.5, fontweight="bold", color=a_col)
    ax.set_ylim(0, top_y)
  else:
    top_y = max([r["freq"] for r in data] + [10]) * 1.22
    ax.set_ylim(0, top_y)

  tick_labels = [_format_phase_tick_label(r.get("date", r.get("label", f"P{i+1}"))) for i, r in enumerate(data)]
  step = 1 if n_pts <= 10 else (2 if n_pts <= 20 else 3)
  tick_positions = list(range(0, n_pts, step))
  ax.set_xticks(tick_positions)
  ax.set_xticklabels(
      [tick_labels[i] for i in tick_positions],
      fontsize=8.2 if n_pts <= 14 else 7.5,
      rotation=35,
      ha="right",
  )
  ax.set_ylabel("Frequency / Count")
  ax.set_xlabel("Date (MM/DD)")
  ax.set_title(f"Behavioral Phase-Change Graph | Case {case_id}", color=p_col, fontweight="bold")
  ax.spines["top"].set_visible(False)
  ax.spines["right"].set_visible(False)
  ax.grid(axis="y", linestyle=":", alpha=0.55)
  ax.legend(loc="upper right", fontsize=8)

  img_buf = io.BytesIO()
  fig.savefig(img_buf, format="png", dpi=200, bbox_inches="tight")
  plt.close(fig)
  img_buf.seek(0)
  return img_buf


def make_watermark_image_buf():
  plt.close("all")
  fig, ax = plt.subplots(figsize=(7.5, 5.5))
  fig.patch.set_alpha(0.0)
  ax.set_facecolor("none")
  ax.axis("off")
  ax.text(
      0.5,
      0.58,
      "PUZZLE CLINICAL SYSTEM",
      fontsize=26,
      fontweight="bold",
      color="#94A3B8",
      alpha=0.22,
      ha="center",
      va="center",
      rotation=30,
  )
  ax.text(
      0.5,
      0.42,
      "Supervised by Ghada Faisal | IBA #108739169",
      fontsize=14,
      fontweight="bold",
      color="#D97757",
      alpha=0.22,
      ha="center",
      va="center",
      rotation=30,
  )
  wm_buf = io.BytesIO()
  fig.savefig(wm_buf, format="png", dpi=150, transparent=True, bbox_inches="tight")
  plt.close(fig)
  wm_buf.seek(0)
  return wm_buf


def set_paragraph_rtl(paragraph, rtl=True):
  pPr = paragraph._p.get_or_add_pPr()
  bidi = OxmlElement("w:bidi")
  bidi.set(qn("w:val"), "1" if rtl else "0")
  pPr.append(bidi)
  paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT
  for run in paragraph.runs:
    rPr = run._r.get_or_add_rPr()
    rtl_el = OxmlElement("w:rtl")
    rtl_el.set(qn("w:val"), "1" if rtl else "0")
    rPr.append(rtl_el)


def add_word_watermark(doc):
  wm_buf = make_watermark_image_buf()
  for section in doc.sections:
    header = section.header
    p_wm = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p_wm.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_wm = p_wm.add_run()
    run_wm.add_picture(wm_buf, width=Inches(5.6))
    drawing_el = run_wm._r.find(qn("w:drawing"))
    inline_el = drawing_el.find(qn("wp:inline")) if drawing_el is not None else None
    if inline_el is not None:
      extent = inline_el.find(qn("wp:extent"))
      cx = extent.get("cx") if extent is not None else "5120640"
      cy = extent.get("cy") if extent is not None else "3755136"
      docPr = inline_el.find(qn("wp:docPr"))
      pic_id = docPr.get("id") if docPr is not None else "99"
      graphic = inline_el.find(qn("a:graphic"))
      anchor_xml = (
          '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
          ' distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0"'
          ' behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
          '<wp:simplePos x="0" y="0"/>'
          '<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>'
          '<wp:positionV relativeFrom="page"><wp:align>center</wp:align></wp:positionV>'
          f'<wp:extent cx="{cx}" cy="{cy}"/>'
          '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
          '<wp:wrapNone/>'
          f'<wp:docPr id="{pic_id}" name="PuzzleWatermark"/>'
          '<wp:cNvGraphicFramePr/>'
          '</wp:anchor>'
      )
      anchor_el = parse_xml(anchor_xml)
      anchor_el.append(graphic)
      drawing_el.remove(inline_el)
      drawing_el.append(anchor_el)
    wm_buf.seek(0)


def init_official_doc(title_text):
  doc = Document()
  for sec in doc.sections:
    sectPr = sec._sectPr
    bidi_sec = OxmlElement("w:bidi")
    bidi_sec.set(qn("w:val"), "1" if is_ar else "0")
    sectPr.append(bidi_sec)

  add_word_watermark(doc)

  hdr_tbl = doc.add_table(rows=1, cols=2)
  hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
  if is_ar:
    tblPr = hdr_tbl._tbl.tblPr
    bidi_tbl = OxmlElement("w:bidiVisual")
    tblPr.append(bidi_tbl)

  cell_info = hdr_tbl.cell(0, 0)
  p_info = cell_info.paragraphs[0]
  r_brand = p_info.add_run(tr("منظومة بازل للاستدلال السلوكي والتدخل الإكلينيكي\n", "Puzzle Behavioral Reasoning & Clinical System\n"))
  r_brand.bold = True
  r_brand.font.size = Pt(12)
  r_brand.font.color.rgb = RGBColor(15, 30, 54)
  r_sub = p_info.add_run(
      tr(
          f"إشراف: غادة فيصل (IBA #108739169 | QASP-S #14574)\nرقم الملف: {case_id} | التاريخ: {today_str}",
          f"Supervisor: Ghada Faisal (IBA #108739169 | QASP-S #14574)\nCase ID: {case_id} | Date: {today_str}",
      )
  )
  r_sub.font.size = Pt(9.5)
  r_sub.font.color.rgb = RGBColor(100, 116, 139)
  set_paragraph_rtl(p_info, is_ar)

  cell_logo = hdr_tbl.cell(0, 1)
  p_lg = cell_logo.paragraphs[0]
  p_lg.alignment = WD_ALIGN_PARAGRAPH.LEFT if is_ar else WD_ALIGN_PARAGRAPH.RIGHT
  if logo_filename and os.path.exists(logo_filename):
    p_lg.add_run().add_picture(logo_filename, width=Inches(1.1))

  h = doc.add_heading(title_text, 1)
  set_paragraph_rtl(h, is_ar)
  return doc


def add_doc_p(doc, text, bullet=False):
  prefix = "• " if bullet else ""
  p = doc.add_paragraph(f"{prefix}{text}")
  set_paragraph_rtl(p, is_ar)
  return p


def add_doc_h2(doc, text):
  h = doc.add_heading(text, 2)
  set_paragraph_rtl(h, is_ar)
  return h


def add_doc_chart(doc, img_buf, width_in=5.8):
  p_img = doc.add_paragraph()
  p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p_img.add_run().add_picture(img_buf, width=Inches(width_in))


def add_phase_log_to_doc(doc):
  if st.session_state.behavior_phase_data:
    add_doc_h2(doc, tr("سجل القراءات التفصيلي (التواريخ والمراحل):", "Detailed Phase Reading Log:"))
    for r in st.session_state.behavior_phase_data:
      dt_str = r.get("date", r.get("label", ""))
      lbl_str = r.get("label", "")
      add_doc_p(doc, f"{dt_str} | {r['phase']} | {lbl_str} | {r['freq']}", bullet=True)


def build_assessments_summary_report(c_identity):
  title = tr(
      f"تقرير التقييمات الإكلينيكية الشامل - ملف {case_id}",
      f"Comprehensive Assessments Report - Case {case_id}",
  )
  doc = init_official_doc(title)
  add_doc_p(doc, tr(f"دورة التقييم: {eval_round_label} | الحالة: {c_identity} | العمر: {chrono_age} شهراً", f"Round: {eval_round_label} | Case: {c_identity} | Age: {chrono_age} mos"))
  add_doc_h2(doc, tr("1. المعالم النمائية (170 معلماً):", "1. Milestones Assessment (170):"))
  add_doc_p(doc, tr(f"الدرجة الكلية: {fmt_num(total_milestones)} من 170 | العمر التطوري: {dev_age} شهراً | الفجوة: {clinical_gap} شهراً", f"Score: {fmt_num(total_milestones)}/170 | Dev Age: {dev_age} mos | Gap: {clinical_gap} mos"))
  for f in get_clinical_findings():
    add_doc_p(doc, f, bullet=True)
  add_doc_chart(doc, make_milestones_chart_buf())

  add_doc_h2(doc, tr("2. عوائق التعلم (24 عائقاً):", "2. Barriers Assessment (24):"))
  add_doc_p(doc, tr(f"إجمالي عبء العوائق: {total_barriers} من 96", f"Total Barriers: {total_barriers}/96"))
  add_doc_chart(doc, make_barriers_chart_buf())
  add_doc_h2(doc, tr(f"الرسم السلوكي المرحلي ({st.session_state.behavior_phase_label}):", f"Behavioral Phase-Change Graph ({st.session_state.behavior_phase_label}):"))
  add_doc_chart(doc, make_behavior_phase_chart_buf())
  add_phase_log_to_doc(doc)

  add_doc_h2(doc, tr("3. الجاهزية الانتقالية (18 محوراً):", "3. Transition Assessment (18):"))
  add_doc_p(doc, tr(f"الدرجة الكلية: {total_transition} من 90 | {get_placement_recommendation(total_transition)}", f"Score: {total_transition}/90 | {get_placement_recommendation(total_transition)}"))

  add_doc_h2(doc, tr("4. المعززات العليا المعتمدة (SPA):", "4. Top Reinforcers (SPA):"))
  add_doc_p(doc, tr(f"المعززات العليا: {', '.join(st.session_state.spa_top_reinforcers)}", f"HP Reinforcers: {', '.join(st.session_state.spa_top_reinforcers)}"))
  add_doc_chart(doc, make_spa_chart_buf())

  a_buf = io.BytesIO()
  doc.save(a_buf)
  return title, a_buf.getvalue()


def build_master_comprehensive_report(c_identity):
  title = tr(
      f"التقرير الإكلينيكي النهائي الشامل لكافة المراحل - ملف {case_id}",
      f"Master Comprehensive Final Report - Case {case_id}",
  )
  doc = init_official_doc(title)
  add_doc_p(
      doc,
      tr(
          f"دورة التقييم: {eval_round_label} | تعريف الحالة: {c_identity} | العمر الزمني: {chrono_age} شهراً",
          f"Assessment Round: {eval_round_label} | Case: {c_identity} | Chronological Age: {chrono_age} mos",
      ),
  )

  add_doc_h2(doc, tr("أولاً: نتائج تقييم المعالم النمائية (170 معلماً)", "1. Milestones Assessment Results (170)"))
  add_doc_p(doc, tr(f"المجموع الكلي: {fmt_num(total_milestones)} من 170 | العمر التطوري: {dev_age} شهراً | الفجوة النمائية: {clinical_gap} شهراً", f"Total Score: {fmt_num(total_milestones)} / 170 | Estimated Developmental Age: {dev_age} mos | Developmental Gap: {clinical_gap} mos"))
  for f in get_clinical_findings():
    add_doc_p(doc, f, bullet=True)
  for k, v in st.session_state.scores.items():
    add_doc_p(doc, f"{DOMAIN_NAMES[k]['ar' if is_ar else 'en']}: {fmt_num(v)} / {DOMAIN_NAMES[k]['max']}", bullet=True)
  add_doc_chart(doc, make_milestones_chart_buf())

  add_doc_h2(doc, tr(f"ثانياً: تحليل عوائق التعلم (24 عائقاً) والرسم السلوكي المرحلي ({st.session_state.behavior_phase_label})", f"2. Learning Barriers Assessment (24) & Phase-Change Graph ({st.session_state.behavior_phase_label})"))
  add_doc_p(doc, tr(f"إجمالي عبء العوائق: {total_barriers} من 96", f"Total Barriers Burden: {total_barriers} / 96"))
  for b_k, b_v in st.session_state.barriers.items():
    b_clean = b_k.split(" / ")[0] if is_ar else (b_k.split(" / ")[1] if " / " in b_k else b_k)
    if b_v >= 2:
      add_doc_p(doc, f"{b_clean}: {b_v} / 4", bullet=True)
  add_doc_chart(doc, make_barriers_chart_buf())
  add_doc_chart(doc, make_behavior_phase_chart_buf())
  add_phase_log_to_doc(doc)

  add_doc_h2(doc, tr("ثالثاً: تقييم الجاهزية الانتقالية (18 محوراً) والتنسيب التعليمي", "3. Transition Assessment (18 Axes) & LRE Placement"))
  add_doc_p(doc, tr(f"درجة الجاهزية الانتقالية: {total_transition} من 90", f"Transition Total Score: {total_transition} / 90"))
  add_doc_p(doc, get_placement_recommendation(total_transition))
  add_doc_chart(doc, make_transition_chart_buf())

  add_doc_h2(doc, tr("رابعاً: المعززات المفضلة المعتمدة (SPA Hierarchy)", "4. Identified High-Preference Reinforcers (SPA)"))
  add_doc_p(doc, tr(f"المعززات العليا: {', '.join(st.session_state.spa_top_reinforcers)}", f"Top HP Reinforcers: {', '.join(st.session_state.spa_top_reinforcers)}"))
  add_doc_chart(doc, make_spa_chart_buf())

  add_doc_h2(doc, tr("خامساً: خطة البرامج التدريبية الفردية (ITP)", "5. Individualized Treatment Plan (ITP)"))
  max_p = st.session_state.cfg_max_programs
  foundational_keys = ["Mand", "Listener", "Imitation", "Echoic", "Play", "Social", "Tact", "VP-MTS", "Vocal"]
  candidates = [(k, st.session_state.scores[k]) for k in foundational_keys if st.session_state.scores[k] < 10.0]
  priority_domains = sorted(candidates, key=lambda x: x[1])[:max_p]
  for idx, (dom, sc) in enumerate(priority_domains, 1):
    obj_txt = st.session_state.cfg_objectives.get(dom, INITIAL_OBJECTIVES[dom])["ar" if is_ar else "en"]
    add_doc_p(doc, f"#{idx} {DOMAIN_NAMES[dom]['ar' if is_ar else 'en']} ({fmt_num(sc)}/{DOMAIN_NAMES[dom]['max']}): {obj_txt}", bullet=True)

  add_doc_h2(doc, tr("سادساً: المقارنة القبلية والبعدية (Pre vs. Post)", "6. Pre vs. Post Outcome Comparison"))
  delta_pts = round(total_milestones - pre_total_milestones, 1)
  add_doc_p(doc, tr(f"القبلي: {fmt_num(pre_total_milestones)}/170 -> البعدي: {fmt_num(total_milestones)}/170 | صافي النمو: {delta_pts:+.1f} نقطة", f"Baseline (Pre): {fmt_num(pre_total_milestones)}/170 -> Current (Post): {fmt_num(total_milestones)}/170 | Net Gain: {delta_pts:+.1f} pts"))
  add_doc_chart(doc, make_prepost_chart_buf())

  add_doc_h2(doc, tr("سابعاً: ملخص العناصر والمهارات المتقنة (Mastered Items)", "7. Summary of Mastered Items"))
  for idx, m_item in enumerate(st.session_state.mastered_items, 1):
    add_doc_p(doc, f"{idx}. {m_item}")

  add_doc_p(
      doc,
      tr(
          "صادر عن منظومة بازل الإكلينيكية • إشراف: غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574) © 2025",
          "Issued by Puzzle Clinical System • Supervised by Ghada Faisal – Certified Behavior Analyst (IBA #108739169 | QASP-S #14574) © 2025",
      ),
  )
  m_buf = io.BytesIO()
  doc.save(m_buf)
  return title, m_buf.getvalue()


# 3. الشريط العلوي الموحد (الناف بار)
logo_img_tag = f'<img src="data:image/png;base64,{logo_b64}" alt="Puzzle Logo">' if logo_b64 else '<i class="bi bi-puzzle" style="font-size:22px; color:#0F1E36;"></i>'
cat_text = tr("تحليل السلوك التطبيقي • التقييم والتدخل الإكلينيكي", "Applied Behavior Analysis • Clinical Assessment & Intervention")
clinic_title = tr(st.session_state.cfg_clinic_name_ar, st.session_state.cfg_clinic_name_en)
hero_desc_txt = tr(st.session_state.cfg_hero_desc_ar, st.session_state.cfg_hero_desc_en)

bar_c1, bar_c2, bar_c3 = st.columns([1.3, 1.1, 0.8])
with bar_c1:
  menu_label = tr("✕ إغلاق", "✕ Close") if st.session_state.menu_drawer_open else tr("☰ القائمة", "☰ Menu")
  if st.button(menu_label, key="toggle_main_drawer", use_container_width=True):
    st.session_state.menu_drawer_open = not st.session_state.menu_drawer_open
    st.rerun()
with bar_c2:
  lang_btn_lbl = "English" if is_ar else "العربية"
  if st.button(lang_btn_lbl, key="switch_lang_btn", use_container_width=True):
    st.session_state.lang = "en" if is_ar else "ar"
    st.rerun()
with bar_c3:
  st.markdown(
      f"<a class='top-logo-link' href='?go_home=1' target='_self' title='{tr('العودة للرئيسية', 'Back to Home')}'>{logo_img_tag}</a>",
      unsafe_allow_html=True,
  )

if st.session_state.menu_drawer_open:
  st.markdown("<div class='drawer-panel'>", unsafe_allow_html=True)
  if st.button(tr("الصفحة الرئيسية واختيار المسار", "Home & Track Selection"), key="drw_home"):
    st.session_state.selected_tool = "home"
    st.session_state.menu_drawer_open = False
    st.rerun()
  st.markdown(
      f"<div class='track-badge-strip'><i class='bi bi-clipboard2-pulse'></i><span>{tr('مسار التقييمات الإكلينيكية:', 'Clinical Assessments Track:')}</span></div>",
      unsafe_allow_html=True,
  )
  for m in [mod for mod in ALL_MODULES_META if mod["stage"] == "eval" and st.session_state.cfg_enabled_modules.get(mod["id"], True)]:
    m_title = m["title_ar"] if is_ar else m["title_en"]
    if st.button(m_title, key=f"drw_{m['id']}"):
      st.session_state.selected_track = "eval"
      st.session_state.selected_tool = m["id"]
      st.session_state.menu_drawer_open = False
      st.rerun()
  st.markdown(
      f"<div class='track-badge-strip' style='margin-top:10px;'><i class='bi bi-bullseye'></i><span>{tr('مسار التدريب والمتابعة:', 'Training & Follow-up Track:')}</span></div>",
      unsafe_allow_html=True,
  )
  for m in [mod for mod in ALL_MODULES_META if mod["stage"] == "train" and st.session_state.cfg_enabled_modules.get(mod["id"], True)]:
    m_title = m["title_ar"] if is_ar else m["title_en"]
    if st.button(m_title, key=f"drw_{m['id']}"):
      st.session_state.selected_track = "train"
      st.session_state.selected_tool = m["id"]
      st.session_state.menu_drawer_open = False
      st.rerun()
  st.markdown("</div>", unsafe_allow_html=True)

active = st.session_state.selected_tool

if active == "home":
  st.markdown(
      f"<div class='luxury-brand-hero'><div><span class='luxury-badge-pill'>{cat_text}</span></div><h1 class='luxury-platform-name'>{clinic_title}</h1><p class='luxury-hero-desc'>{hero_desc_txt}</p></div>",
      unsafe_allow_html=True,
  )

curr_stage_name = tr("اختيار المسار", "Track Selection")
curr_page_title = tr("القائمة الرئيسية", "Home")
for m in ALL_MODULES_META:
  if m["id"] == active:
    curr_stage_name = m["stage_ar"] if is_ar else m["stage_en"]
    curr_page_title = m["title_ar"] if is_ar else m["title_en"]
if active == "admin":
  curr_stage_name = tr("الإدارة الإشرافية الخاصة", "Supervisor Private Control")
  curr_page_title = tr("لوحة التحكم وسجل الأسماء السري", "Control Panel & Confidential Registry")

home_word = tr("الرئيسية", "Home")
st.markdown(
    f"<div class='breadcrumb-bar'><i class='bi bi-house-door'></i> {home_word} &nbsp;›&nbsp; {curr_stage_name} &nbsp;›&nbsp; <span>{curr_page_title}</span></div>",
    unsafe_allow_html=True,
)

# 4. شريط تعريف الحالة
registered_codes = list(st.session_state.student_registry.keys())
col_sel, col_id = st.columns(2)
with col_sel:
  chosen_reg = st.selectbox(tr("ملف مسجّل", "Registered Case"), [tr("ملف جديد / حر", "New / Custom Case")] + registered_codes, key="reg_selector")
  if chosen_reg in registered_codes and chosen_reg != st.session_state.case_id:
    st.session_state.case_id = chosen_reg
    st.session_state.child_code = st.session_state.student_registry[chosen_reg]["initials"]
    st.session_state.chrono_age = st.session_state.student_registry[chosen_reg]["age_months"]
    st.rerun()
with col_id:
  st.session_state.case_id = st.text_input(tr("كود الطالب المشفّر", "Encrypted Case ID"), value=st.session_state.case_id)

col_age, col_rnd = st.columns(2)
with col_age:
  st.session_state.chrono_age = st.number_input(tr("العمر بالشهور", "Age (Months)"), 1, 240, st.session_state.chrono_age)
with col_rnd:
  round_labels = [tr(ar_lbl, en_lbl) for ar_lbl, en_lbl in rounds_options]
  chosen_round = st.selectbox(tr("دورة التقييم", "Assessment Round"), round_labels, index=st.session_state.eval_round_idx)
  st.session_state.eval_round_idx = round_labels.index(chosen_round)

reg_info = st.session_state.student_registry.get(case_id)
if reg_info:
  st.session_state.child_code = reg_info["initials"]
  if st.session_state.admin_unlocked:
    display_identity = f"{reg_info['full_name']} ({case_id})"
    privacy_status = tr("وضع المشرفة نشط", "Supervisor Mode")
  else:
    display_identity = f"[{case_id}] • {reg_info['initials']}"
    privacy_status = tr("خصوصية محمية", "Shield Active")
else:
  display_identity = f"[{case_id}] • {st.session_state.child_code}"
  privacy_status = tr("خصوصية محمية", "Shield Active")

child_code = display_identity if (reg_info and st.session_state.admin_unlocked and st.session_state.reveal_real_name_in_reports) else f"{st.session_state.child_code} ({case_id})"

active_case_lbl = tr("الملف النشط:", "Active Case:")
st.markdown(
    f"<div style='background:#F1F5FB; border:1px solid #DCE5F2; border-radius:10px; padding:7px 12px; font-size:11.5px; margin-bottom:12px; display:flex; flex-wrap:wrap; gap:6px; justify-content:space-between;'><span><i class='bi bi-person-badge' style='color:{a_col};'></i> <strong>{active_case_lbl}</strong> {display_identity}</span><span><i class='bi bi-shield-lock' style='color:{p_col};'></i> {privacy_status} • {today_str}</span></div>",
    unsafe_allow_html=True,
)

EVAL_SEQUENCE = ["home"] + [
    m["id"]
    for m in ALL_MODULES_META
    if m["stage"] == "eval" and st.session_state.cfg_enabled_modules.get(m["id"], True)
]
TRAIN_SEQUENCE = ["home"] + [
    m["id"]
    for m in ALL_MODULES_META
    if m["stage"] == "train" and st.session_state.cfg_enabled_modules.get(m["id"], True)
]


def render_nav_bar(key_suffix="top"):
  seq = EVAL_SEQUENCE if active in EVAL_SEQUENCE else TRAIN_SEQUENCE
  if active in seq and active != "home":
    curr_idx = seq.index(active)
    total_pages = len(seq) - 1
    n1, n2, n3, n4 = st.columns([1.3, 1.0, 1.2, 1.0])
    with n1:
      if st.button(tr("→ الرئيسية", "← Home"), key=f"home_{key_suffix}"):
        st.session_state.selected_tool = "home"
        st.rerun()
    with n2:
      if curr_idx > 1:
        if st.button(tr("▶ السابق", "‹ Prev"), key=f"prev_{key_suffix}"):
          st.session_state.selected_tool = seq[curr_idx - 1]
          st.rerun()
    with n3:
      page_text = tr(f"{curr_idx} / {total_pages}", f"{curr_idx} of {total_pages}")
      st.markdown(
          f"<div style='background:#F1F5FB; border:1px solid #DCE5F2; border-radius:10px; padding:9px 4px; text-align:center; font-size:11.5px; font-weight:800;'>{page_text}</div>",
          unsafe_allow_html=True,
      )
    with n4:
      if curr_idx < total_pages:
        if st.button(tr("التالي ◀", "Next ›"), key=f"next_{key_suffix}"):
          st.session_state.selected_tool = seq[curr_idx + 1]
          st.rerun()
  elif active == "admin":
    if st.button(tr("→ الخروج من وضع المشرفة للواجهة الرئيسية", "← Exit Admin to User View"), key=f"home_adm_{key_suffix}"):
      st.session_state.admin_unlocked = False
      st.session_state.selected_tool = "home"
      st.query_params.clear()
      st.rerun()


# الصفحة الرئيسية
if active == "home":
  m_top1, m_top2 = st.columns(2)
  m_top1.metric(tr("المعالم النمائية", "Milestones"), f"{fmt_num(total_milestones)} / 170")
  m_top2.metric(tr("عوائق التعلم", "Barriers"), f"{total_barriers} / 96")

  m_top3, m_top4 = st.columns(2)
  m_top3.metric(tr("الجاهزية الانتقالية", "Transition"), f"{total_transition} / 90")
  m_top4.metric(tr("المراحل المنجزة", "Completed Stages"), f"{len(st.session_state.completed_stages)} / 9")

  st.markdown(
      f"<div class='section-header-pill'><i class='bi bi-diagram-3' style='color:{a_col};'></i> {tr('اختر المسار الإكلينيكي للبدء:', 'Select Clinical Track to Proceed:')}</div>",
      unsafe_allow_html=True,
  )

  eval_active_cls = "active" if st.session_state.selected_track == "eval" else ""
  train_active_cls = "active" if st.session_state.selected_track == "train" else ""

  tr_c1, tr_c2 = st.columns(2)
  with tr_c1:
    st.markdown(
        f"<div class='track-card-box {eval_active_cls}'><i class='bi bi-clipboard2-pulse'></i><div class='track-card-box-title'>{tr('مسار التقييمات الإكلينيكية', 'Clinical Assessments')}</div></div>",
        unsafe_allow_html=True,
    )
    if st.button(tr("عرض التقييمات", "View Assessments"), key="pick_track_eval"):
      st.session_state.selected_track = "eval"
      st.rerun()
  with tr_c2:
    st.markdown(
        f"<div class='track-card-box {train_active_cls}'><i class='bi bi-bullseye'></i><div class='track-card-box-title'>{tr('مسار التدريب والمتابعة', 'Training & Follow-up')}</div></div>",
        unsafe_allow_html=True,
    )
    if st.button(tr("عرض التدريب", "View Training"), key="pick_track_train"):
      st.session_state.selected_track = "train"
      st.rerun()

  st.divider()

  if st.session_state.selected_track == "eval":
    eval_mods = [m for m in ALL_MODULES_META if m["stage"] == "eval" and st.session_state.cfg_enabled_modules.get(m["id"], True)]
    st.markdown(
        f"<div class='track-badge-strip'><i class='bi bi-clipboard2-pulse'></i><span>{tr('خيارات مسار التقييمات الإكلينيكية:', 'Clinical Assessments Options:')}</span></div>",
        unsafe_allow_html=True,
    )
    for mod in eval_mods:
      t_lbl = mod["title_ar"] if is_ar else mod["title_en"]
      s_lbl = mod["sub_ar"] if is_ar else mod["sub_en"]
      badge = " ✓" if mod["id"] in st.session_state.completed_stages else ""
      if st.button(f"{t_lbl}{badge} — {s_lbl}", key=f"btn_{mod['id']}"):
        st.session_state.selected_tool = mod["id"]
        st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)
    as_title, as_bytes = build_assessments_summary_report(child_code)
    as_fname = f"Puzzle_Assessments_Summary_{case_id}_{today_str}.docx"
    if st.download_button(
        label=tr("↓ سحب تقرير التقييمات الإكلينيكية الشامل بالرسوم البيانية (Word)", "↓ Export Comprehensive Assessments Visual Report (Word)"),
        data=as_bytes,
        file_name=as_fname,
        use_container_width=True,
    ):
      archive_report(as_title, "Assessments Summary (.docx)", as_fname, as_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")

  else:
    train_mods = [m for m in ALL_MODULES_META if m["stage"] == "train" and st.session_state.cfg_enabled_modules.get(m["id"], True)]
    st.markdown(
        f"<div class='track-badge-strip'><i class='bi bi-bullseye'></i><span>{tr('خيارات مسار التدريب والمتابعة والأرشيف:', 'Training, Follow-up & Archive Options:')}</span></div>",
        unsafe_allow_html=True,
    )
    for mod in train_mods:
      t_lbl = mod["title_ar"] if is_ar else mod["title_en"]
      s_lbl = mod["sub_ar"] if is_ar else mod["sub_en"]
      badge = " ✓" if mod["id"] in st.session_state.completed_stages else ""
      if st.button(f"{t_lbl}{badge} — {s_lbl}", key=f"btn_{mod['id']}"):
        st.session_state.selected_tool = mod["id"]
        st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)
    m_title, m_bytes = build_master_comprehensive_report(child_code)
    m_fname = f"Puzzle_Master_FinalReport_{case_id}_{today_str}.docx"
    if st.download_button(
        label=tr("↓ استخراج التقرير الإكلينيكي النهائي الشامل بالرسوم البيانية (Word)", "↓ Download Master Comprehensive Visual Report - All Stages (Word)"),
        data=m_bytes,
        file_name=m_fname,
        use_container_width=True,
    ):
      archive_report(m_title, "Master Final Report (.docx)", m_fname, m_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")

else:
  render_nav_bar("top")
  active_bi = next((m["bi"] for m in ALL_MODULES_META if m["id"] == active), "bi-sliders")
  st.markdown(
      f"<div class='track-badge-strip' style='margin-top:8px;'><i class='bi {active_bi}'></i><span>{curr_page_title}</span></div>",
      unsafe_allow_html=True,
  )

# لوحة التحكم الإشرافية الخاصة
if active == "admin" and st.session_state.admin_unlocked:
  c_top1, c_top2 = st.columns([3, 1])
  c_top1.success(tr("وضع الإشراف الخاص نشط (أهلاً أ. غادة فيصل)", "Supervisor Private Mode Active (Welcome Ghada Faisal)"))
  if c_top2.button(tr("✕ خروج وقفل", "✕ Exit & Lock")):
    st.session_state.admin_unlocked = False
    st.session_state.selected_tool = "home"
    st.query_params.clear()
    st.rerun()

  cp_t0, cp_t1, cp_t2, cp_t3, cp_t4, cp_t5 = st.tabs([
      tr("سجل الأسماء السري", "Student Registry"),
      tr("الوحدات الحية", "Live Modules"),
      tr("الألوان والمظهر", "Theme & Colors"),
      tr("المعايير السريرية", "Clinical Rules"),
      tr("المؤسسة والأهداف", "Clinic & Objectives"),
      tr("سجل الأسماء (Excel)", "Registry Backup"),
  ])

  with cp_t0:
    st.subheader(tr("سجل مطابقة الأكواد بالأسماء الحقيقية (سري لكِ فقط):", "Confidential Case ID to Student Name Registry:"))
    st.session_state.reveal_real_name_in_reports = st.toggle(
        tr("إظهار الاسم الحقيقي في تقارير Word الصادرة أثناء تفعيل وضع المشرفة", "Include real student name in exported Word reports while unlocked"),
        value=st.session_state.reveal_real_name_in_reports,
    )
    reg_rows = [
        {
            tr("كود الطالب", "Case ID"): k,
            tr("الاسم الحقيقي", "Full Name"): v["full_name"],
            tr("الأحرف الأولى", "Initials"): v["initials"],
            tr("العمر (شهور)", "Age (mos)"): v["age_months"],
            tr("ولي الأمر", "Guardian"): v["guardian"],
            tr("ملاحظات", "Notes"): v["notes"],
        }
        for k, v in st.session_state.student_registry.items()
    ]
    st.table(pd.DataFrame(reg_rows))

    st.markdown(
        f"<div class='section-header-pill'><i class='bi bi-person-plus' style='color:{a_col};'></i> {tr('إضافة طالب جديد وتوليد الكود المشفّر تلقائياً:', 'Register New Student & Auto-Generate Encrypted Code:')}</div>",
        unsafe_allow_html=True,
    )
    suggested_code = generate_next_case_code(st.session_state.student_registry)
    r_c1, r_c2 = st.columns(2)
    new_fullname = r_c1.text_input(tr("الاسم الحقيقي الكامل للطالب:", "Full Student Name:"), key="reg_new_name")
    new_code = r_c2.text_input(tr("الكود المشفّر (يولّد تلقائياً):", "Encrypted Case ID (Auto):"), value=suggested_code, key="reg_new_code")
    r_c3, r_c4, r_c5 = st.columns(3)
    auto_init_val = extract_initials(new_fullname) if new_fullname.strip() else ""
    new_init = r_c3.text_input(tr("الأحرف الأولى (تلقائي):", "Initials (Auto):"), value=auto_init_val, key="reg_new_init")
    new_age = r_c4.number_input(tr("العمر بالشهور:", "Age (Months):"), 1, 240, 42, key="reg_new_age")
    new_guard = r_c5.text_input(tr("ولي الأمر / التواصل:", "Guardian / Contact:"), key="reg_new_guard")
    new_notes = st.text_input(tr("ملاحظات إكلينيكية:", "Clinical Notes:"), key="reg_new_notes")

    if st.button(tr("حفظ الطالب وتوليد الكود المشفّر", "Save Student & Assign Encrypted Code"), key="btn_save_student_reg"):
      clean_name = new_fullname.strip()
      clean_code = new_code.strip() or generate_next_case_code(st.session_state.student_registry)
      if not clean_name:
        st.error(tr("يرجى إدخال اسم الطالب الحقيقي أولاً.", "Please enter the student's full name first."))
      else:
        final_initials = new_init.strip() or extract_initials(clean_name)
        st.session_state.student_registry[clean_code] = {
            "full_name": clean_name,
            "initials": final_initials,
            "age_months": int(new_age),
            "guardian": new_guard.strip() or tr("ولي الأمر", "Guardian"),
            "notes": new_notes.strip() or tr("ملف مسجل", "Registered Case"),
        }
        save_persistent_registry(st.session_state.student_registry)
        st.session_state.case_id = clean_code
        st.session_state.child_code = final_initials
        st.session_state.chrono_age = int(new_age)
        st.success(
            tr(
                f"تم حفظ الطالب ({clean_name}) ومنحه الكود المشفّر ({clean_code}) وتفعيله كملف نشط!",
                f"Saved ({clean_name}) with encrypted code ({clean_code}) and set as active case!",
            )
        )
        st.rerun()

  with cp_t1:
    for mod in ALL_MODULES_META:
      lbl = f"{mod['title_ar']} — ({mod['sub_ar']})" if is_ar else f"{mod['title_en']} — ({mod['sub_en']})"
      st.session_state.cfg_enabled_modules[mod["id"]] = st.toggle(lbl, value=st.session_state.cfg_enabled_modules.get(mod["id"], True), key=f"tgl_{mod['id']}")

  with cp_t2:
    c_col1, c_col2 = st.columns(2)
    st.session_state.cfg_primary_color = c_col1.color_picker(tr("اللون الأساسي:", "Primary Color:"), value=st.session_state.cfg_primary_color)
    st.session_state.cfg_accent_color = c_col2.color_picker(tr("اللون المميز:", "Accent Color:"), value=st.session_state.cfg_accent_color)
    c_col3, c_col4 = st.columns(2)
    st.session_state.cfg_bg_color = c_col3.color_picker(tr("لون الخلفية:", "Surface Color:"), value=st.session_state.cfg_bg_color)
    st.session_state.cfg_hover_color = c_col4.color_picker(tr("لون التمرير البارد:", "Cool Hover Color:"), value=st.session_state.cfg_hover_color)

  with cp_t3:
    st.session_state.cfg_max_programs = st.number_input(tr("الحد الأقصى للبرامج النشطة (ITP):", "Max Active ITP Programs:"), 1, 16, st.session_state.cfg_max_programs)
    st.session_state.cfg_mastery_pct = st.slider(tr("معيار الإتقان (%):", "Mastery Criterion (%):"), 70, 100, st.session_state.cfg_mastery_pct, 5)
    st.session_state.cfg_mastery_sessions = st.number_input(tr("عدد استجابات Y المتتالية:", "Consecutive Y Probes:"), 1, 10, st.session_state.cfg_mastery_sessions)
    st.session_state.cfg_academic_gate = st.number_input(tr("عتبة النقاط الأكاديمية:", "Academic Gate Score:"), 30, 150, st.session_state.cfg_academic_gate, 5)
    new_pin = st.text_input(tr("تغيير رمز الدخول السري (PIN):", "Change Admin PIN:"), value=st.session_state.admin_pin, type="password")
    if new_pin and new_pin != st.session_state.admin_pin:
      st.session_state.admin_pin = new_pin
      st.success(tr("تم التحديث.", "PIN updated."))

  with cp_t4:
    st.session_state.cfg_clinic_name_ar = st.text_input("العنوان العربي للمنظومة:", value=st.session_state.cfg_clinic_name_ar)
    st.session_state.cfg_clinic_name_en = st.text_input("English System Title:", value=st.session_state.cfg_clinic_name_en)
    st.session_state.cfg_hero_desc_ar = st.text_area("الوصف التعريفي للمستخدم (عربي):", value=st.session_state.cfg_hero_desc_ar, height=80)
    st.session_state.cfg_hero_desc_en = st.text_area("User Hero Description (English):", value=st.session_state.cfg_hero_desc_en, height=80)
    therapists_text = st.text_area(tr("قائمة الأخصائيين المعتمدين:", "Authorized Therapists List:"), value="\n".join(st.session_state.cfg_therapists), height=90)
    st.session_state.cfg_therapists = [t.strip() for t in therapists_text.split("\n") if t.strip()]
    selected_dom_edit = st.selectbox(tr("تعديل الهدف القياسي لمجال:", "Edit Default Objective for Domain:"), list(st.session_state.cfg_objectives.keys()), format_func=lambda x: DOMAIN_NAMES[x]["ar" if is_ar else "en"])
    updated_ar = st.text_area("صياغة الهدف بالعربية:", value=st.session_state.cfg_objectives[selected_dom_edit]["ar"], height=70)
    updated_en = st.text_area("English Objective Statement:", value=st.session_state.cfg_objectives[selected_dom_edit]["en"], height=70)
    if st.button(tr("حفظ صياغة الهدف", "Save Objective")):
      st.session_state.cfg_objectives[selected_dom_edit] = {"ar": updated_ar, "en": updated_en}
      st.success(tr("تم الحفظ.", "Saved."))

  with cp_t5:
    reg_buf = io.BytesIO()
    df_reg_export = pd.DataFrame([
        {"Case_ID": k, "Full_Name": v["full_name"], "Initials": v["initials"], "Age_Months": v["age_months"], "Guardian": v["guardian"], "Notes": v["notes"]}
        for k, v in st.session_state.student_registry.items()
    ])
    with pd.ExcelWriter(reg_buf, engine="openpyxl") as writer:
      df_reg_export.to_excel(writer, index=False, sheet_name="Confidential_Registry")
    st.download_button(
        tr("↓ تصدير سجل الأسماء السري (Excel .xlsx)", "↓ Export Confidential Registry (Excel .xlsx)"),
        data=reg_buf.getvalue(),
        file_name=f"Puzzle_Confidential_Registry_{today_str}.xlsx",
        use_container_width=True,
    )
    up_reg_xlsx = st.file_uploader(tr("استرجاع سجل الأسماء السري (.xlsx):", "Restore Confidential Registry (.xlsx):"), type=["xlsx"], key="up_reg_xlsx")
    if up_reg_xlsx and st.button(tr("استيراد سجل الأسماء من Excel", "Import Registry from Excel")):
      df_imp = pd.read_excel(up_reg_xlsx, sheet_name="Confidential_Registry")
      for _, row in df_imp.iterrows():
        st.session_state.student_registry[str(row["Case_ID"])] = {
            "full_name": str(row["Full_Name"]),
            "initials": str(row["Initials"]),
            "age_months": int(row["Age_Months"]),
            "guardian": str(row["Guardian"]),
            "notes": str(row["Notes"]),
        }
      save_persistent_registry(st.session_state.student_registry)
      st.success(tr("تم استيراد سجل الأسماء السري بنجاح!", "Confidential Registry imported!"))
      st.rerun()

# التقييمات 1: المعالم النمائية (مع حفظ وقفل)
elif active == "mod_milestones":
  guide_m = tr(
      "<strong>التعريف وآلية التطبيق:</strong> يقيس هذا الركن المهارات اللفظية والتعلمية والاجتماعية عبر <strong>170 معلماً</strong> موزعة على 3 مستويات نمائية (من 0 إلى 48 شهراً). تُمنح <strong>(1)</strong> نقطة للإتقان التام، <strong>(0.5)</strong> للإتقان الجزئي، و<strong>(0)</strong> عند الغياب.",
      "<strong>Overview & Scoring:</strong> Evaluates verbal, learning, and social skills across <strong>170 milestones</strong> spanning 3 developmental levels (0–48 months). Score <strong>(1)</strong> for full mastery, <strong>(0.5)</strong> for partial mastery, and <strong>(0)</strong> if absent.",
  )
  st.markdown(f"<div class='guide-box'>{guide_m}</div>", unsafe_allow_html=True)

  render_lock_controls("scores", "scores_locked", "scores_draft", "scores")

  tab1, tab2, tab3, tab_grid = st.tabs([
      tr("المجالات الأساسية (1-6)", "Core Domains (1-6)"),
      tr("الاجتماعية والصوتية (7-11)", "Social & Vocal (7-11)"),
      tr("الأكاديمية المتقدمة (12-16)", "Academic & Group (12-16)"),
      tr("شبكة تسجيل المعالم (1-15)", "Master Scoring Grid (1-15)"),
  ])

  def render_score_inputs(keys_list):
    for i in range(0, len(keys_list), 2):
      cols = st.columns(2)
      for j in range(2):
        if i + j < len(keys_list):
          k = keys_list[i + j]
          max_v = float(DOMAIN_NAMES[k]["max"])
          lbl = f"{DOMAIN_NAMES[k]['ar' if is_ar else 'en']} (/{int(max_v)})"
          with cols[j]:
            if st.session_state.scores_locked:
              st.markdown(
                  f"<div class='clinical-card'><strong>{lbl}:</strong> {fmt_num(st.session_state.scores[k])}</div>",
                  unsafe_allow_html=True,
              )
            else:
              st.session_state.scores_draft[k] = st.number_input(
                  lbl, 0.0, max_v, float(st.session_state.scores_draft.get(k, st.session_state.scores[k])), 0.5, key=f"sc_d_{k}"
              )

  with tab1:
    render_score_inputs(["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social"])
  with tab2:
    render_score_inputs(["Imitation", "Echoic", "Vocal", "LRFFC", "Intraverbal"])
  with tab3:
    render_score_inputs(["Group", "Linguistic", "Reading", "Writing", "Math"])

  with tab_grid:
    grid_domain = st.selectbox(tr("اختاري المجال لتسجيل معالمه تفصيلياً:", "Select Domain for Milestone Grid:"), list(DOMAIN_NAMES.keys()), format_func=lambda x: DOMAIN_NAMES[x]["ar" if is_ar else "en"])
    level_1_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "Imitation", "Echoic", "Vocal"]
    level_2_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "Imitation", "Echoic", "LRFFC", "Intraverbal", "Group", "Linguistic"]
    level_3_domains = ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social", "LRFFC", "Intraverbal", "Group", "Linguistic", "Reading", "Writing", "Math"]

    if grid_domain not in st.session_state.grid_cells:
      st.session_state.grid_cells[grid_domain] = {i: 0.0 for i in range(1, 16)}

    if grid_domain in level_1_domains:
      st.markdown(f"<div class='lvl-header-1'>{tr('المستوى الأول (0–18 شهراً | معالم 1 – 5)', 'Level 1 (0–18 mos | Milestones 1–5)')}</div>", unsafe_allow_html=True)
      cols_l1 = st.columns(5)
      for idx, m_num in enumerate(range(1, 6)):
        with cols_l1[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"M{m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    if grid_domain in level_2_domains:
      st.markdown(f"<div class='lvl-header-2'>{tr('المستوى الثاني (18–30 شهراً | معالم 6 – 10)', 'Level 2 (18–30 mos | Milestones 6–10)')}</div>", unsafe_allow_html=True)
      cols_l2 = st.columns(5)
      for idx, m_num in enumerate(range(6, 11)):
        with cols_l2[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"M{m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    if grid_domain in level_3_domains:
      st.markdown(f"<div class='lvl-header-3'>{tr('المستوى الثالث (30–48 شهراً | معالم 11 – 15)', 'Level 3 (30–48 mos | Milestones 11–15)')}</div>", unsafe_allow_html=True)
      cols_l3 = st.columns(5)
      for idx, m_num in enumerate(range(11, 16)):
        with cols_l3[idx]:
          st.session_state.grid_cells[grid_domain][m_num] = st.selectbox(f"M{m_num}", [0.0, 0.5, 1.0], index=[0.0, 0.5, 1.0].index(st.session_state.grid_cells[grid_domain].get(m_num, 0.0)), key=f"g_{grid_domain}_{m_num}")

    grid_sum = sum(st.session_state.grid_cells[grid_domain].values())
    if st.button(tr(f"اعتماد مجموع الشبكة ({fmt_num(grid_sum)} نقطة)", f"Apply Grid Total ({fmt_num(grid_sum)} pts)")):
      st.session_state.scores[grid_domain] = grid_sum
      st.session_state.scores_draft[grid_domain] = grid_sum
      st.success(tr("تم التحديث بنجاح!", "Score updated!"))
      st.rerun()

  m1, m2 = st.columns(2)
  m1.metric(tr("رصيد المعالم النمائية", "Total Milestones"), f"{fmt_num(sum(st.session_state.scores.values()))} / 170")
  m2.metric(tr("العمر التطوري التقديري", "Est. Developmental Age"), f"{dev_age} {tr('شهراً', 'mos')} ({tr('فجوة', 'Gap')} {clinical_gap})")

  ms_chart_buf = make_milestones_chart_buf()
  st.image(ms_chart_buf, use_container_width=True)

  findings = get_clinical_findings()
  st.markdown(f"<div style='font-size:13px; color:{p_col}; font-weight:800; margin:8px 0;'>{tr('الاستنتاج الإكلينيكي وتحديد الأولويات:', 'Clinical Reasoning & Priorities:')}</div>", unsafe_allow_html=True)
  for f in findings:
    st.markdown(f"<div class='clinical-card'>{f}</div>", unsafe_allow_html=True)

  doc_title = tr(f"تقرير التقييم: المعالم النمائية (170) - ملف {case_id}", f"Assessment Report: Milestones (170) - Case {case_id}")
  doc = init_official_doc(doc_title)
  add_doc_p(doc, tr(f"دورة التقييم: {eval_round_label} | الحالة: {child_code} | العمر الزمني: {chrono_age} شهراً", f"Round: {eval_round_label} | Case: {child_code} | Chronological Age: {chrono_age} mos"))
  add_doc_p(doc, tr(f"المعالم النمائية: {fmt_num(sum(st.session_state.scores.values()))} من 170 (العمر التطوري: {dev_age} شهراً) | الفجوة: {clinical_gap} شهراً", f"Milestones: {fmt_num(sum(st.session_state.scores.values()))}/170 (Dev Age: {dev_age} mos) | Gap: {clinical_gap} mos"))
  for f in findings:
    add_doc_p(doc, f, bullet=True)
  for k, v in st.session_state.scores.items():
    add_doc_p(doc, f"{DOMAIN_NAMES[k]['ar' if is_ar else 'en']}: {fmt_num(v)} / {DOMAIN_NAMES[k]['max']}", bullet=True)
  add_doc_chart(doc, make_milestones_chart_buf())
  buf = io.BytesIO()
  doc.save(buf)
  rep_bytes = buf.getvalue()
  rep_fname = f"Puzzle_Assess_Milestones_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير تقييم المعالم بالرسم البياني (Word)", "↓ Export Milestones Visual Report (Word)"), data=rep_bytes, file_name=rep_fname, use_container_width=True):
    archive_report(doc_title, "Assessment (.docx)", rep_fname, rep_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_milestones")

# التقييمات 2: عوائق التعلم (مع حفظ وقفل) + الرسم البياني السلوكي المرحلي
elif active == "mod_barriers":
  guide_b = tr(
      "<strong>التعريف وآلية التطبيق:</strong> يفحص هذا القسم <strong>24 عائقاً</strong> سلوكياً ونمائياً على مقياس من (0 إلى 4)، ويتضمن مخططاً سلوكياً مرحلياً (<code>Baseline</code> vs. <code>Phase-Change</code>) لتوثيق أثر خطة التدخل السلوكي (BIP).",
      "<strong>Overview & Scoring:</strong> Assesses <strong>24 behavioral & learning barriers</strong> (0–4 scale) and includes a Phase-Change line graph (<code>Baseline</code> vs. intervention) to track BIP outcomes.",
  )
  st.markdown(f"<div class='guide-box'>{guide_b}</div>", unsafe_allow_html=True)

  render_lock_controls("barriers", "barriers_locked", "barriers_draft", "barriers")

  bar_items = list(st.session_state.barriers.items())
  with st.form("barriers_form", clear_on_submit=False):
    for i in range(0, len(bar_items), 2):
      cols = st.columns(2)
      for j in range(2):
        if i + j < len(bar_items):
          b_name, _ = bar_items[i + j]
          curr_draft = st.session_state.barriers_draft.get(b_name, st.session_state.barriers[b_name])
          with cols[j]:
            if st.session_state.barriers_locked:
              st.markdown(
                  f"<div class='clinical-card'><strong>{b_name}</strong>: {st.session_state.barriers[b_name]} / 4</div>",
                  unsafe_allow_html=True,
              )
            else:
              st.session_state.barriers_draft[b_name] = st.slider(
                  b_name, 0, 4, int(curr_draft), key=f"b_draft_{i+j}"
              )
    submitted = st.form_submit_button(
        tr("حفظ واعتماد القيم", "Save & Apply Values"),
        disabled=st.session_state.barriers_locked,
        use_container_width=True,
    )
    if submitted and not st.session_state.barriers_locked:
      st.session_state.barriers = st.session_state.barriers_draft.copy()
      st.session_state.barriers_locked = True
      st.rerun()

  high_barriers = {k: v for k, v in st.session_state.barriers.items() if v >= 3}
  m1, m2 = st.columns(2)
  m1.metric(tr("إجمالي عبء العوائق", "Total Barriers Score"), f"{sum(st.session_state.barriers.values())} / 96")
  m2.metric(tr("العوائق الحرجة (3–4)", "Critical Barriers (3–4)"), f"{len(high_barriers)}")

  st.image(make_barriers_chart_buf(), use_container_width=True)

  st.markdown(
      f"<div class='section-header-pill'><i class='bi bi-activity' style='color:{a_col};'></i> {tr('الرسم البياني السلوكي المرحلي (تتبع التكرار عبر المراحل):', 'Behavioral Phase-Change Line Graph:')}</div>",
      unsafe_allow_html=True,
  )
  preset_protocols = [tr("مخصص", "Custom"), "DRA & FCT", "FCT", "DRA", "NCR", "EXT", "DRO"]
  p_sel, p_txt = st.columns([1.2, 2.0])
  chosen_preset = p_sel.selectbox(tr("بروتوكول التدخل:", "Protocol:"), preset_protocols, key="phase_protocol_preset")
  default_custom = st.session_state.behavior_phase_label if chosen_preset == preset_protocols[0] else chosen_preset
  custom_lbl = p_txt.text_input(tr("تسمية مرحلة التدخل:", "Intervention Phase Label:"), value=default_custom, key="phase_protocol_input")
  st.session_state.behavior_phase_label = custom_lbl.strip() or tr("التدخل", "Intervention")

  with st.expander(tr("+ إضافة قراءة بتاريخ فعلي للمرحلة", "+ Add Dated Session Point"), expanded=False):
    b_c1, b_c2, b_c3, b_c4 = st.columns([1.4, 1.2, 1.4, 1.0])
    b_date = b_c1.date_input(tr("التاريخ:", "Date:"), value=datetime.date.today(), key="phase_date_input")
    b_phs = b_c2.selectbox(tr("المرحلة:", "Phase:"), ["Baseline", "Intervention"], key="phase_stage_input")
    b_note = b_c3.text_input(tr("تسمية / ملاحظة (اختياري):", "Label / Note (optional):"), placeholder=tr("مثال: تغيير الجدول", "e.g., Schedule shift"), key="phase_note_input")
    b_frq = b_c4.number_input(tr("التكرار:", "Count:"), 0, 100, 5, key="phase_freq_input")

    col_add, col_undo = st.columns([2, 1])
    if col_add.button(tr("إضافة القراءة", "Add Data Point"), key="btn_add_phase_pt"):
      st.session_state.behavior_phase_data.append({
          "date": b_date.strftime("%Y-%m-%d"),
          "label": b_note.strip() or (tr("خط الأساس", "Baseline") if b_phs == "Baseline" else st.session_state.behavior_phase_label),
          "phase": b_phs,
          "freq": int(b_frq),
      })
      st.rerun()
    if col_undo.button(tr("تراجع عن آخر قراءة", "Undo Last"), key="btn_undo_phase_pt") and st.session_state.behavior_phase_data:
      st.session_state.behavior_phase_data.pop()
      st.rerun()

  st.image(make_behavior_phase_chart_buf(), use_container_width=True)

  if st.session_state.behavior_phase_data:
    log_rows = [
        {
            tr("التاريخ الكامل", "Full Date"): r.get("date", r.get("label", "")),
            tr("المرحلة", "Phase"): r["phase"],
            tr("التسمية / الملاحظة", "Label / Note"): r.get("label", ""),
            tr("التكرار / العدد", "Frequency"): r["freq"],
        }
        for r in st.session_state.behavior_phase_data
    ]
    st.caption(tr("سجل القراءات التفصيلي (التواريخ الكاملة والمرحلة والملاحظات):", "Detailed reading log (full dates, phase, notes, and counts):"))
    st.table(pd.DataFrame(log_rows))

  if high_barriers:
    for hb, score in high_barriers.items():
      st.warning(f"**{hb} ({score}/4):** {tr('يتطلب خطة تدخل سلوكي مخصصة (BIP).', 'Requires targeted BIP intervention.')}")

  doc_b_title = tr(f"تقرير التقييم: تحليل عوائق التعلم الـ 24 - ملف {case_id}", f"Assessment Report: Learning Barriers (24) - Case {case_id}")
  doc_b = init_official_doc(doc_b_title)
  add_doc_p(doc_b, tr(f"تعريف الحالة: {child_code} | إجمالي عبء العوائق: {sum(st.session_state.barriers.values())} من 96", f"Case: {child_code} | Total Barriers Burden: {sum(st.session_state.barriers.values())} / 96"))
  for b_k, b_v in st.session_state.barriers.items():
    b_clean = b_k.split(" / ")[0] if is_ar else (b_k.split(" / ")[1] if " / " in b_k else b_k)
    add_doc_p(doc_b, f"{b_clean}: {b_v} / 4", bullet=True)
  add_doc_chart(doc_b, make_barriers_chart_buf())
  add_doc_chart(doc_b, make_behavior_phase_chart_buf())
  add_phase_log_to_doc(doc_b)
  buf_b = io.BytesIO()
  doc_b.save(buf_b)
  b_bytes = buf_b.getvalue()
  b_fname = f"Puzzle_Assess_Barriers_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير عوائق التعلم بالرسم البياني (Word)", "↓ Export Barriers Visual Report (Word)"), data=b_bytes, file_name=b_fname, use_container_width=True):
    archive_report(doc_b_title, "Assessment (.docx)", b_fname, b_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_barriers")

# التقييمات 3: الجاهزية الانتقالية (مع حفظ وقفل)
elif active == "mod_transition":
  guide_t = tr(
      "<strong>التعريف وآلية التطبيق:</strong> معيار إكلينيكي لتحديد التنسيب التعليمي الأنسب ونقل الطفل نحو البيئة الأقل تقييداً (LRE) عبر <strong>18 محوراً</strong> (من 1 إلى 5 نقاط = 90 نقطة).",
      "<strong>Overview & LRE Placement:</strong> Clinical benchmark across <strong>18 axes</strong> (1–5 scale, max 90) to guide placement toward the Least Restrictive Environment (LRE).",
  )
  st.markdown(f"<div class='guide-box'>{guide_t}</div>", unsafe_allow_html=True)

  render_lock_controls("transition", "transition_locked", "transition_draft", "transition_scores")

  with st.form("transition_form", clear_on_submit=False):
    for i in range(0, len(TRANSITION_AXES), 2):
      cols_tr = st.columns(2)
      for j in range(2):
        if i + j < len(TRANSITION_AXES):
          ax_ar, ax_en = TRANSITION_AXES[i + j]
          lbl = ax_ar if is_ar else ax_en
          curr_draft = st.session_state.transition_draft.get(ax_ar, st.session_state.transition_scores[ax_ar])
          with cols_tr[j]:
            if st.session_state.transition_locked:
              st.markdown(
                  f"<div class='clinical-card'><strong>{lbl}</strong>: {st.session_state.transition_scores[ax_ar]} / 5</div>",
                  unsafe_allow_html=True,
              )
            else:
              st.session_state.transition_draft[ax_ar] = st.slider(lbl, 1, 5, int(curr_draft), key=f"tr_draft_{i+j}")
    submitted_tr = st.form_submit_button(
        tr("حفظ واعتماد القيم", "Save & Apply Values"),
        disabled=st.session_state.transition_locked,
        use_container_width=True,
    )
    if submitted_tr and not st.session_state.transition_locked:
      st.session_state.transition_scores = st.session_state.transition_draft.copy()
      st.session_state.transition_locked = True
      st.rerun()

  t_total = sum(st.session_state.transition_scores.values())
  placement_msg = get_placement_recommendation(t_total)
  m1, m2 = st.columns(2)
  m1.metric(tr("درجة الجاهزية الانتقالية", "Transition Score"), f"{t_total} / 90")
  m2.metric(tr("مستوى التنسيب", "Placement Tier"), tr("منخفض (1:1)", "Low (1:1)") if t_total <= 35 else (tr("متوسط (دمج جزئي)", "Moderate (Partial)") if t_total <= 60 else tr("مرتفع (دمج كامل)", "High (Full LRE)")))

  st.image(make_transition_chart_buf(), use_container_width=True)
  st.markdown(f"<div class='clinical-card'>{placement_msg}</div>", unsafe_allow_html=True)

  doc_t_title = tr(f"تقرير التقييم: الجاهزية الانتقالية والتنسيب (LRE) - ملف {case_id}", f"Assessment Report: Transition & LRE Placement - Case {case_id}")
  doc_t = init_official_doc(doc_t_title)
  add_doc_p(doc_t, tr(f"تعريف الحالة: {child_code} | درجة الجاهزية الانتقالية: {t_total} من 90", f"Case: {child_code} | Transition Score: {t_total} / 90"))
  add_doc_p(doc_t, placement_msg)
  for ax_ar, ax_en in TRANSITION_AXES:
    ax_lbl = ax_ar if is_ar else ax_en
    add_doc_p(doc_t, f"{ax_lbl}: {st.session_state.transition_scores[ax_ar]} / 5", bullet=True)
  add_doc_chart(doc_t, make_transition_chart_buf())
  buf_t = io.BytesIO()
  doc_t.save(buf_t)
  t_bytes = buf_t.getvalue()
  t_fname = f"Puzzle_Assess_Transition_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير الجاهزية الانتقالية بالرسم البياني (Word)", "↓ Export Transition Visual Report (Word)"), data=t_bytes, file_name=t_fname, use_container_width=True):
    archive_report(doc_t_title, "Assessment (.docx)", t_fname, t_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_transition")

# التقييمات 4
elif active == "mod_spa":
  guide_s = tr(
      "<strong>دليل تقييم المثيرات المفضلة كمعززات (SPA):</strong> بناء قائمة هرمية للمعززات المحتملة من الأعلى تفضيلاً (HP) إلى المتوسطة (MP) فالمنخفضة (LP) مع التمثيل البياني بالأعمدة.",
      "<strong>Stimulus Preference Assessment (SPA):</strong> Systematic procedures to establish a hierarchy of potential reinforcers (HP, MP, LP) with bar chart visualization.",
  )
  st.markdown(f"<div class='guide-box'>{guide_s}</div>", unsafe_allow_html=True)

  spa_t1, spa_t2, spa_t3, spa_t4 = st.tabs([
      tr("1. العرض المزدوج (6 عناصر)", "1. Paired Stimulus (6 items)"),
      tr("2. المثير المفرد (حتى 10)", "2. Single Stimulus"),
      tr("3. الاختيار من متعدد (MSWO/MSW)", "3. Multiple Stimulus (MSWO/MSW)"),
      tr("4. السلوك الحر (15 دقيقة)", "4. Free Operant (15 min)"),
  ])

  with spa_t1:
    c_i1, c_i2, c_i3 = st.columns(3)
    st.session_state.spa_items_6["A"] = c_i1.text_input("Item A", value=st.session_state.spa_items_6["A"])
    st.session_state.spa_items_6["B"] = c_i2.text_input("Item B", value=st.session_state.spa_items_6["B"])
    st.session_state.spa_items_6["C"] = c_i3.text_input("Item C", value=st.session_state.spa_items_6["C"])
    c_i4, c_i5, c_i6 = st.columns(3)
    st.session_state.spa_items_6["D"] = c_i4.text_input("Item D", value=st.session_state.spa_items_6["D"])
    st.session_state.spa_items_6["E"] = c_i5.text_input("Item E", value=st.session_state.spa_items_6["E"])
    st.session_state.spa_items_6["F"] = c_i6.text_input("Item F", value=st.session_state.spa_items_6["F"])

    for i in range(0, len(PAIRED_TRIALS_TEMPLATE), 3):
      cols_tr_p = st.columns(3)
      for j in range(3):
        if i + j < len(PAIRED_TRIALS_TEMPLATE):
          t_num, opt1, opt2 = PAIRED_TRIALS_TEMPLATE[i + j]
          with cols_tr_p[j]:
            curr_val = st.session_state.spa_paired_choices.get(t_num, opt1)
            if curr_val not in [opt1, opt2, "None"]:
              curr_val = opt1
            choice = st.selectbox(
                f"T{t_num}: {opt1} vs {opt2}",
                [opt1, opt2, "None"],
                index=[opt1, opt2, "None"].index(curr_val),
                format_func=lambda x, o1=opt1, o2=opt2: (f"{o1}: {st.session_state.spa_items_6[o1]}" if x == o1 else (f"{o2}: {st.session_state.spa_items_6[o2]}" if x == o2 else tr("لم يختر", "No Selection"))),
                key=f"spap_{t_num}",
            )
            st.session_state.spa_paired_choices[t_num] = choice

    counts = {k: list(st.session_state.spa_paired_choices.values()).count(k) for k in ["A", "B", "C", "D", "E", "F"]}
    ranked_paired = sorted(counts.items(), key=lambda x: x[1], reverse=True)
    res_rows = []
    for code, cnt in ranked_paired:
      pct = round((cnt / 5) * 100, 1)
      tier = tr("عالي التفضيل (HP)", "High Preferred (HP)") if pct >= 60 else (tr("متوسط التفضيل (MP)", "Moderately Preferred (MP)") if pct >= 40 else tr("منخفض التفضيل (LP)", "Low Preferred (LP)"))
      res_rows.append({tr("الرمز", "Code"): code, tr("المثير", "Stimulus"): st.session_state.spa_items_6[code], tr("مرات الاختيار (/5)", "Selected (/5)"): cnt, tr("النسبة", "Percentage"): f"{fmt_num(pct)}%", tr("التصنيف", "Tier"): tier})

    st.table(pd.DataFrame(res_rows))
    st.session_state.spa_top_reinforcers = [st.session_state.spa_items_6[c] for c, cnt in ranked_paired[:3] if cnt > 0]
    st.image(make_spa_chart_buf(), use_container_width=True)

  with spa_t2:
    ss_rows = []
    ss_labels = []
    ss_durations = []
    for i in range(1, 7):
      c1, c2, c3, c4 = st.columns([2, 1.5, 1.2, 1.3])
      item_name = c1.text_input(f"Item {i}", value=st.session_state.spa_items_6.get(chr(64 + i), f"Item {i}"), key=f"ss_n_{i}")
      resp_type = c2.selectbox(tr("الاستجابة", "Response"), ["Approach & Engaged", "Did Not Approach", "AR/PB (Avoidant/Problem)"], key=f"ss_r_{i}")
      dur_sec = c3.number_input(tr("المدة (ث)", "Duration (s)"), 0, 300, 15 if resp_type == "Approach & Engaged" else 0, key=f"ss_d_{i}")
      tier_ss = "LP" if resp_type != "Approach & Engaged" else ("HP" if dur_sec >= 20 else "MP")
      c4.markdown(f"<div style='padding-top:28px; font-weight:700;'>{tier_ss}</div>", unsafe_allow_html=True)
      ss_rows.append({"Item": item_name, "Response": resp_type, "Duration (s)": dur_sec, "Tier": tier_ss})
      ss_labels.append(f"Item {chr(64 + i)}")
      ss_durations.append(dur_sec)
    st.table(pd.DataFrame(ss_rows))

    plt.close("all")
    fig_ss, ax_ss = plt.subplots(figsize=(8.5, 3.8))
    fig_ss.patch.set_facecolor("#FFFFFF")
    ax_ss.set_facecolor(bg_col)
    ss_colors = [a_col if d >= 20 else (p_col if d > 0 else "#94A3B8") for d in ss_durations]
    ax_ss.bar(ss_labels, ss_durations, color=ss_colors, width=0.5)
    ax_ss.set_ylabel("Engagement Duration (sec)")
    ax_ss.set_title("Single Stimulus Engagement Duration (sec)", color=p_col, fontweight="bold")
    ax_ss.spines["top"].set_visible(False)
    ax_ss.spines["right"].set_visible(False)
    st.pyplot(fig_ss)

  with spa_t3:
    items_5 = {k: st.session_state.spa_items_6[k] for k in ["A", "B", "C", "D", "E"]}
    ms_cols = st.columns(5)
    ms_selections = {}
    for idx, t_n in enumerate(range(1, 6)):
      with ms_cols[idx]:
        ms_selections[t_n] = st.selectbox(f"T{t_n}", ["A", "B", "C", "D", "E"], index=idx, format_func=lambda x: f"{x}: {items_5[x]}", key=f"mswo_{t_n}")
    ms_summary = []
    ms_labels = []
    ms_pcts = []
    for code, name in items_5.items():
      chosen_trials = [t for t, c in ms_selections.items() if c == code]
      sum_trials = sum(chosen_trials) if chosen_trials else 6
      pct_v = round((len(chosen_trials) / 5) * 100, 1)
      ms_summary.append({"Code": code, "Stimulus": name, "Trials": str(chosen_trials), "Sum of Trials": sum_trials, "%": f"{fmt_num(pct_v)}%"})
      ms_labels.append(f"Item {code}")
      ms_pcts.append(pct_v)
    st.table(pd.DataFrame(sorted(ms_summary, key=lambda x: x["Sum of Trials"])))

    plt.close("all")
    fig_ms, ax_ms = plt.subplots(figsize=(8.5, 3.8))
    fig_ms.patch.set_facecolor("#FFFFFF")
    ax_ms.set_facecolor(bg_col)
    ax_ms.bar(ms_labels, ms_pcts, color=p_col, width=0.5)
    ax_ms.set_ylim(0, 110)
    ax_ms.set_ylabel("Selection %")
    ax_ms.set_title("Multiple Stimulus Selection (%)", color=p_col, fontweight="bold")
    ax_ms.spines["top"].set_visible(False)
    ax_ms.spines["right"].set_visible(False)
    st.pyplot(fig_ms)

  with spa_t4:
    fo_c1, fo_c2, fo_c3 = st.columns(3)
    fo_item = fo_c1.text_input(tr("النشاط المختار بحرية:", "Freely Selected Activity:"), value="المكعبات / Blocks")
    fo_min = fo_c2.number_input(tr("مدة التفاعل (دقائق من 15):", "Engagement (mins / 15):"), 0.0, 15.0, 6.5, 0.5)
    fo_freq = fo_c3.number_input(tr("عدد مرات التفاعل:", "Frequency:"), 0, 50, 4)
    st.metric(tr("نسبة الانخراط الحر", "Free Operant Engagement %"), f"{fmt_num(round((fo_min / 15) * 100, 1))}%")

  doc_s_title = tr(f"تقرير التقييم: تقييم المعززات (SPA) - ملف {case_id}", f"Assessment Report: Stimulus Preference (SPA) - Case {case_id}")
  doc_s = init_official_doc(doc_s_title)
  add_doc_p(doc_s, tr(f"تعريف الحالة: {child_code}", f"Case: {child_code}"))
  for r in res_rows:
    add_doc_p(doc_s, f"Item {r[tr('الرمز', 'Code')]} ({r[tr('المثير', 'Stimulus')]}): {r[tr('النسبة', 'Percentage')]} - {r[tr('التصنيف', 'Tier')]}", bullet=True)
  add_doc_chart(doc_s, make_spa_chart_buf())
  buf_s = io.BytesIO()
  doc_s.save(buf_s)
  s_bytes = buf_s.getvalue()
  s_fname = f"Puzzle_Assess_SPA_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير تقييم المعززات بالرسم البياني (Word)", "↓ Export SPA Visual Report (Word)"), data=s_bytes, file_name=s_fname, use_container_width=True):
    archive_report(doc_s_title, "Assessment (.docx)", s_fname, s_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_spa")

# التدريب 1
elif active == "mod_itp":
  max_p = st.session_state.cfg_max_programs
  top_reinf_str = ", ".join(st.session_state.spa_top_reinforcers)
  itp_guide_ar = f"<strong>القاعدة الإكلينيكية:</strong> تدريب الطالب على ما لا يزيد عن <strong>{max_p} برامج نشطة</strong> في المرة الواحدة، مع توظيف المعززات العليا: ({top_reinf_str}). يوضح عمود <em>«الدرجة الحالية (Baseline)»</em> رصيد الطفل المسجل في التقييم لتبرير ترتيب الأولوية."
  itp_guide_en = f"<strong>Clinical Rule:</strong> Target a maximum of <strong>{max_p} active programs</strong> concurrently, utilizing top HP reinforcers: ({top_reinf_str}). The <em>Baseline Score</em> column indicates the learner's current score from the assessment."
  st.markdown(f"<div class='guide-box'>{tr(itp_guide_ar, itp_guide_en)}</div>", unsafe_allow_html=True)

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
  m_pct = st.session_state.cfg_mastery_pct
  m_sess = st.session_state.cfg_mastery_sessions
  criterion_suffix = tr(
      f" بمعيار إتقان {m_pct}% عبر {m_sess} جلسات متتالية والتعميم.",
      f" with {m_pct}% mastery criterion across {m_sess} consecutive sessions and generalization.",
  )
  for idx, (dom, sc) in enumerate(priority_domains, 1):
    base_obj = st.session_state.cfg_objectives.get(dom, INITIAL_OBJECTIVES[dom])["ar" if is_ar else "en"]
    max_sc = DOMAIN_NAMES[dom]["max"]
    itp_rows.append({
        tr("البرنامج", "Program"): f"#{idx} {DOMAIN_NAMES[dom]['ar' if is_ar else 'en']}",
        tr("الدرجة الحالية (Baseline)", "Baseline Score"): f"{fmt_num(sc)} / {max_sc}",
        tr("الهدف السلوكي (SMART)", "SMART Behavioral Objective"): base_obj + criterion_suffix,
    })
  st.table(pd.DataFrame(itp_rows))

  doc_itp_title = tr(f"تقرير التدريب: خطة التدخل الفردية (ITP) - ملف {case_id}", f"Training Report: Individualized Treatment Plan (ITP) - Case {case_id}")
  doc_itp = init_official_doc(doc_itp_title)
  add_doc_p(doc_itp, tr(f"تعريف الحالة: {child_code} | المعززات المعتمدة: {top_reinf_str}", f"Case: {child_code} | HP Reinforcers: {top_reinf_str}"))
  for r in itp_rows:
    add_doc_h2(doc_itp, f"{r[tr('البرنامج', 'Program')]} ({tr('الدرجة الحالية:', 'Baseline:')} {r[tr('الدرجة الحالية (Baseline)', 'Baseline Score')]})")
    add_doc_p(doc_itp, r[tr("الهدف السلوكي (SMART)", "SMART Behavioral Objective")])
  add_doc_chart(doc_itp, make_milestones_chart_buf())
  buf_itp = io.BytesIO()
  doc_itp.save(buf_itp)
  itp_bytes = buf_itp.getvalue()
  itp_fname = f"Puzzle_Train_ITP_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب وثيقة خطة التدخل الفردية (ITP) وحفظها (Word)", "↓ Export ITP Plan Document (Word)"), data=itp_bytes, file_name=itp_fname, use_container_width=True):
    archive_report(doc_itp_title, "Training (.docx)", itp_fname, itp_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_itp")

# التدريب 2
elif active == "mod_dtt":
  guide_dtt = tr(
      "<strong>التعريف الإكلينيكي:</strong> <strong>DTT</strong> التعليم بالمحاولات المنفصلة التتابعية <code>(A: S^D → Prompt → B: Response → C: Consequence → ITI)</code>، و<strong>DTI</strong> التعليم التزامني المتنوع السريع لرفع المرونة ومنع التحزير وتسريع التعميم.",
      "<strong>Clinical Overview:</strong> <strong>DTT</strong> (Discrete Trial Teaching) follows sequential <code>A-B-C</code> trials, while <strong>DTI</strong> (Discrete Trial Instruction) mixes mastered and acquisition targets rapidly with fluency to prevent rote guessing and accelerate generalization.",
  )
  st.markdown(f"<div class='guide-box'>{guide_dtt}</div>", unsafe_allow_html=True)

  dtt_t1, dtt_t2, dtt_t3, dtt_t4 = st.tabs([
      tr("ورقة تسجيل DTT (10 محاولات)", "DTT Data Sheet (10 Trials)"),
      tr("المساعدات والاقتران", "Prompts & Pairing"),
      tr("مراحل DTT و DTI", "DTT / DTI Phases"),
      tr("تصحيح الأخطاء (4-Steps)", "4-Step Error Correction"),
  ])

  with dtt_t1:
    h1, h2, h3 = st.columns(3)
    dtt_domain = h1.selectbox(tr("المجال:", "Domain:"), [DOMAIN_NAMES[k]["ar" if is_ar else "en"] for k in DOMAIN_NAMES], key="dtt_dom")
    dtt_trainer = h2.selectbox(tr("المدرب:", "Trainer:"), st.session_state.cfg_therapists, key="dtt_trn")
    dtt_phase = h3.selectbox("Phase:", ["Probe", "MT1: T only", "MT2: T+1D", "MT3: T+2D", "EXP: T+SDs", "RR: T1+T2+...", "Fluency", "Mixing (DTI)"], key="dtt_phs")

    h4, h5 = st.columns(2)
    dtt_reinforcers = h4.text_input(tr("المعززات المستعملة:", "Reinforcers Used:"), value=", ".join(st.session_state.spa_top_reinforcers))
    dtt_target_op = h5.text_input(tr("الهدف الإجرائي (SD):", "Operational Target (SD):"), value="أين التفاحة؟ / Where is the apple?")

    prompt_codes = ["-", "FP (Full Physical)", "PP (Partial Physical)", "M (Modeling)", "G (Gestural)", "V (Vocal)", "O (Stimulus Prompt)"]

    for idx in range(10):
      c_t, c_r, c_p, c_n = st.columns([0.7, 1.3, 1.6, 1.8])
      c_t.markdown(f"<div style='padding-top:28px; font-weight:800;'>T{idx + 1}</div>", unsafe_allow_html=True)
      st.session_state.dtt_block_trials[idx]["الاستجابة"] = c_r.selectbox("Response", ["C", "I", "P", "NR"], index=["C", "I", "P", "NR"].index(st.session_state.dtt_block_trials[idx]["الاستجابة"]), key=f"dtt_r_{idx}", label_visibility="collapsed" if idx > 0 else "visible")
      st.session_state.dtt_block_trials[idx]["نوع المساعدة"] = c_p.selectbox("Prompt", prompt_codes, index=prompt_codes.index(st.session_state.dtt_block_trials[idx]["نوع المساعدة"]), key=f"dtt_p_{idx}", label_visibility="collapsed" if idx > 0 else "visible")
      st.session_state.dtt_block_trials[idx]["ملاحظات"] = c_n.text_input("Notes", value=st.session_state.dtt_block_trials[idx]["ملاحظات"], key=f"dtt_n_{idx}", label_visibility="collapsed" if idx > 0 else "visible")

    c_count = sum(1 for r in st.session_state.dtt_block_trials if r["الاستجابة"] == "C")
    pct_correct = round((c_count / 10) * 100, 1)

    m_d1, m_d2, m_d3 = st.columns(3)
    m_d1.metric("% Correct", f"{fmt_num(pct_correct)}%")
    m_d2.metric(tr("الصحيح المستقل", "Independent (C)"), f"{c_count} / 10")
    st.session_state.dtt_dc_status = m_d3.checkbox("D/C (Discontinue)", value=st.session_state.dtt_dc_status)

    n_col1, n_col2 = st.columns(2)
    st.session_state.dtt_next_step = n_col1.text_input("Next:", value=st.session_state.dtt_next_step)
    st.session_state.dtt_session_notes = n_col2.text_input("Session Notes:", value=st.session_state.dtt_session_notes)

    dtt_doc_title = tr(f"تقرير التدريب: ورقة تسجيل بيانات DTT / DTI - ملف {case_id}", f"Training Report: DTT / DTI Data Sheet - Case {case_id}")
    doc_dtt = init_official_doc(dtt_doc_title)
    add_doc_p(doc_dtt, tr(f"الحالة: {child_code} | المجال: {dtt_domain} | المدرب: {dtt_trainer}", f"Case: {child_code} | Domain: {dtt_domain} | Trainer: {dtt_trainer}"))
    add_doc_p(doc_dtt, tr(f"المرحلة: {dtt_phase} | المثير التمييزي: {dtt_target_op} | المعززات: {dtt_reinforcers}", f"Phase: {dtt_phase} | SD: {dtt_target_op} | Reinforcers: {dtt_reinforcers}"))
    add_doc_p(doc_dtt, tr(f"نسبة الاستقلالية: {fmt_num(pct_correct)}% ({c_count} من 10) | الخطوة التالية: {st.session_state.dtt_next_step}", f"% Correct: {fmt_num(pct_correct)}% ({c_count}/10) | Next: {st.session_state.dtt_next_step}"))
    for r in st.session_state.dtt_block_trials:
      add_doc_p(doc_dtt, f"T{r['المحاولة']}: [{r['الاستجابة']}] | Prompt: {r['نوع المساعدة']} | {r['ملاحظات']}", bullet=True)
    buf_dtt = io.BytesIO()
    doc_dtt.save(buf_dtt)
    dtt_bytes = buf_dtt.getvalue()
    dtt_fname = f"Puzzle_Train_DTT_{case_id}_{today_str}.docx"
    if st.download_button(tr("↓ سحب ورقة بيانات DTT وحفظها (Word)", "↓ Export DTT Data Sheet (Word)"), data=dtt_bytes, file_name=dtt_fname, use_container_width=True):
      archive_report(dtt_doc_title, "Training (.docx)", dtt_fname, dtt_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_dtt")

  with dtt_t2:
    st.markdown(
        """
        <div class='clinical-card'>
        <strong>1. Prompts & Time Delay:</strong> Response Prompts (<code>FP, PP, M, G, V, Pictures, Shaping</code>) & Stimulus Prompts (<code>Color, Size, Position, Dimensions</code>). Time Delay: Simultaneous (0s), Progressive (1s → 2s → 3s), Constant (3–4s). Errorless (Most-to-Least 5-4-3-2-1) vs. No-No-Prompt.<br>
        <strong>2. Pairing & Instructional Control (6 Steps):</strong> Deliver SD <strong>once only</strong>. Steps: (1) Giver not taker, (2) Give & take back, (3) Give & take, (4) Interruption (3s → 7s × 3), (5) Follow demand (1–4 mastered tasks), (6) Construct.
        </div>
        """,
        unsafe_allow_html=True,
    )

  with dtt_t3:
    st.markdown(
        """
        <div class='clinical-card'>
        <strong>DTT → DTI Progression:</strong><br>
        • <strong>Probe:</strong> Target + 2 unknown distractors (5 trials, no reinforcement/feedback; 4–5/5 = Known).<br>
        • <strong>Phase 1 (Mass Trial):</strong> MT1 (Target alone, 3 consecutive independent), MT2 (Target + 1 unknown), MT3 (Target + 2 unknowns; step back after 5 errors).<br>
        • <strong>Phase 2 (Expanded Trial):</strong> Mastered distractors across domains (<code>1:1</code> to <code>5:1</code> or Collapsing 3×3; <strong>7 Steps</strong> if no mastered distractors exist).<br>
        • <strong>Phase 3 (Random Rotation):</strong> Mastered distractors within the same domain + 24h Generalization across people, settings, and stimuli without prompts/reinforcement.<br>
        • <strong>Phase 4 & 5 (Fluency & Mixing DTI):</strong> Speed fluency (5 cards/15s → 10s → 5s; 40–120/min) then monthly cross-domain Mixing (DTI).
        </div>
        """,
        unsafe_allow_html=True,
    )

  with dtt_t4:
    st.markdown("<div class='guide-box'><strong>4-Step Error Correction:</strong> 1. Prompt → 2. Fading → 3. Distract → 4. Check.</div>", unsafe_allow_html=True)
    err_stage = st.selectbox(
        tr("أين حدث الخطأ أثناء تنفيذ التصحيح؟", "Where did the error occur during correction?"),
        ["1. Prompt Step", "2. Fading Step", "3. Distract Step", "4. Final Check Step"],
    )
    if "Prompt" in err_stage:
      st.warning(tr("تدريب المهارات المسبقة كالتواصل البصري، تحليل المهارة، رفع مستوى المساعدة، أو تعليم الاستجابة للمساعدة نفسها.", "Train prerequisite skills (eye contact), task-analyze/simplify, increase prompt level, or teach prompt compliance."))
    elif "Fading" in err_stage:
      st.warning(tr("سحب المحاولة تدريجياً بالعمل على (P & D) لـ 5 إلى 10 مرات متتالية ثم الفحص (Check).", "Gradually fade by running Prompt + Distract (P & D) for 5–10 trials before Check."))
    elif "Distract" in err_stage:
      st.warning(tr("تطبيق 4-Steps على المشتت لـ 4 دورات، وإذا استمر الخطأ نُعيد المشتت للتدريب.", "Run 4-Steps on the distractor for 4 cycles; if errors persist, return distractor to acquisition."))
    else:
      st.warning(tr("تطبيق تسلسل (P - F - D) ثم إعادة الفحص (Check).", "Execute P - F - D sequence and re-run Check."))

# التدريب 3
elif active == "mod_appendages":
  app_t1, app_t2, app_t3, app_t4, app_t5 = st.tabs([
      tr("ملحق (1): نموذج التقييم", "App (1): Master Sheet"),
      tr("ملحق (2): تتبع المهارات", "App (2): Skill Tracking"),
      tr("ملحق (3): الرسم التراكمي", "App (3): Cumulative Graph"),
      tr("ملحق (4): الفحص (Y/N)", "App (4): Probe Sheet (Y/N)"),
      tr("ملحق (5): المتقن (1-100)", "App (5): Mastered (1-100)"),
  ])

  with app_t1:
    df_m1 = pd.DataFrame([
        {
            tr("المجال", "Domain"): DOMAIN_NAMES[k]["ar" if is_ar else "en"],
            "L1 (1-5)": fmt_num(min(5.0, st.session_state.scores[k])),
            "L2 (6-10)": fmt_num(max(0.0, min(5.0, st.session_state.scores[k] - 5.0))) if k not in ["Vocal", "Reading", "Writing", "Math"] else "-",
            "L3 (11-15)": fmt_num(max(0.0, st.session_state.scores[k] - 10.0)) if k in ["Mand", "Tact", "Listener", "VP-MTS", "Play", "Social"] else (fmt_num(st.session_state.scores[k]) if k in ["Reading", "Writing", "Math"] else "-"),
            "Total": f"{fmt_num(st.session_state.scores[k])} / {DOMAIN_NAMES[k]['max']}",
        }
        for k in st.session_state.scores.keys()
    ])
    st.table(df_m1)

  with app_t2:
    with st.expander(tr("+ إضافة هدف جديد إلى ورقة تتبع المهارات", "+ Add New Target to Skill Tracking"), expanded=False):
      new_dom = st.selectbox(tr("المجال:", "Domain:"), [DOMAIN_NAMES[k]["ar" if is_ar else "en"] for k in DOMAIN_NAMES], key="trk_dom")
      new_sd = st.text_input(tr("الهدف / المثير (SD):", "Target / SD:"))
      new_intro = st.text_input(tr("تاريخ التقديم:", "Date Introduced:"), value=today_str)
      new_gen = st.text_input(tr("ملاحظات التعميم:", "Generalization Notes:"), value="قيد التدريب / In Training")
      if st.button(tr("إضافة الهدف", "Add Target")) and new_sd:
        st.session_state.tracking_items.append({
            "المجال": new_dom,
            "الهدف / المثير (SD)": new_sd,
            "تاريخ التقديم": new_intro,
            "نتائج الفحص الأسبوعي": [],
            "تاريخ الإتقان": "قيد التدريب / In Training",
            "ملاحظات التعميم": new_gen,
        })
        st.rerun()

    df_m2 = pd.DataFrame([
        {"#": idx + 1, "Domain": item["المجال"], "Target (SD)": item["الهدف / المثير (SD)"], "Date Introduced": item["تاريخ التقديم"], "Date Mastered": item["تاريخ الإتقان"], "Generalization": item["ملاحظات التعميم"]}
        for idx, item in enumerate(st.session_state.tracking_items)
    ])
    st.table(df_m2)

  with app_t3:
    with st.expander(tr("+ تسجيل نقطة في الرسم التراكمي", "+ Add Cumulative Data Point"), expanded=False):
      wk_lbl = st.text_input(tr("الأسبوع:", "Week:"), value=f"W{len(st.session_state.cumulative_history) + 1}")
      case_type = st.selectbox(tr("حالة الأسبوع:", "Week Status:"), ["اعتيادي / Regular", "ثبات / Plateau", "حضور جزئي / Partial Attendance", "غياب أسبوع كامل / Data Path Break", "انقطاع طويل > شهر / Phase Change Line"])
      last_valid = next((r["المهارات المتقنة التراكمية"] for r in reversed(st.session_state.cumulative_history) if r["المهارات المتقنة التراكمية"] is not None), 0)
      cum_val = st.number_input(tr("إجمالي المهارات المتقنة:", "Cumulative Mastered Skills:"), 0, 500, int(last_valid))
      wk_note = st.text_input(tr("ملاحظة:", "Note:"), value="Regular")
      if st.button(tr("إضافة النقطة", "Plot Point")):
        final_y = None if "Break" in case_type else cum_val
        st.session_state.cumulative_history.append({"الأسبوع": wk_lbl, "التاريخ": today_str, "المهارات المتقنة التراكمية": final_y, "الحالة": case_type, "ملاحظة": wk_note})
        st.rerun()

    st.image(make_cumulative_chart_buf(), use_container_width=True)
    st.table(pd.DataFrame(st.session_state.cumulative_history))

  with app_t4:
    for idx, item in enumerate(st.session_state.tracking_items):
      probes_str = " - ".join(item["نتائج الفحص الأسبوعي"]) if item["نتائج الفحص الأسبوعي"] else "-"
      st.markdown(f"**{idx + 1}. {item['الهدف / المثير (SD)']}** ({item['المجال']}) | `{probes_str}` | **{item['تاريخ الإتقان']}**")
      p_c1, p_c2, p_c3, p_c4 = st.columns(4)
      if p_c1.button("Y", key=f"py_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("Y")
        req_y = st.session_state.cfg_mastery_sessions
        if len(item["نتائج الفحص الأسبوعي"]) >= req_y and all(x == "Y" for x in item["نتائج الفحص الأسبوعي"][-req_y:]):
          item["تاريخ الإتقان"] = today_str
          if item["الهدف / المثير (SD)"] not in st.session_state.mastered_items:
            st.session_state.mastered_items.append(item["الهدف / المثير (SD)"])
        st.rerun()
      if p_c2.button("N", key=f"pn_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("N")
        st.rerun()
      if p_c3.button("A", key=f"pa_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("A")
        st.rerun()
      if p_c4.button("ND", key=f"pnd_{idx}"):
        item["نتائج الفحص الأسبوعي"].append("ND")
        st.rerun()

  with app_t5:
    new_m_item = st.text_input(tr("إضافة عنصر متقن يدوياً:", "Add Mastered Item:"), placeholder="...")
    if st.button(tr("إضافة", "Add")) and new_m_item:
      st.session_state.mastered_items.append(new_m_item)
      st.rerun()
    st.table(pd.DataFrame([{"# (1-100)": i + 1, "Mastered Item": m} for i, m in enumerate(st.session_state.mastered_items)]))

  st.divider()
  doc_app_title = tr(f"تقرير التدريب: ملحقات التدريب الرسمية - ملف {case_id}", f"Training Report: Official Training Appendages - Case {case_id}")
  doc_app = init_official_doc(doc_app_title)
  add_doc_p(doc_app, tr(f"الحالة: {child_code} | إجمالي العناصر المتقنة: {len(st.session_state.mastered_items)}", f"Case: {child_code} | Total Mastered Items: {len(st.session_state.mastered_items)}"))
  add_doc_h2(doc_app, tr("تتبع المهارات والفحص:", "Skill Tracking & Probe Summary:"))
  for item in st.session_state.tracking_items:
    add_doc_p(doc_app, f"[{item['المجال']}] {item['الهدف / المثير (SD)']} -> {item['تاريخ الإتقان']} ({'-'.join(item['نتائج الفحص الأسبوعي'])})", bullet=True)
  add_doc_chart(doc_app, make_cumulative_chart_buf())
  add_doc_h2(doc_app, tr("ملخص العناصر المتقنة (1-100):", "Summary of Mastered Items (1-100):"))
  for idx, m in enumerate(st.session_state.mastered_items, 1):
    add_doc_p(doc_app, f"{idx}. {m}")
  buf_app = io.BytesIO()
  doc_app.save(buf_app)
  app_bytes = buf_app.getvalue()
  app_fname = f"Puzzle_Train_Appendages_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير الملحقات التدريبية بالرسم التراكمي (Word)", "↓ Export Training Appendages Visual Report (Word)"), data=app_bytes, file_name=app_fname, use_container_width=True):
    archive_report(doc_app_title, "Training (.docx)", app_fname, app_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_appendages")

# التدريب 4: مخطط النقاط المتصلة (Connected Dot Plot)
elif active == "mod_prepost":
  with st.expander(tr("تعديل درجات التقييم القبلي (Baseline)", "Edit Baseline (Pre) Scores"), expanded=False):
    pre_keys = list(st.session_state.pre_scores.keys())
    for i in range(0, len(pre_keys), 2):
      cols_pre = st.columns(2)
      for j in range(2):
        if i + j < len(pre_keys):
          k = pre_keys[i + j]
          max_v = float(DOMAIN_NAMES[k]["max"])
          with cols_pre[j]:
            st.session_state.pre_scores[k] = st.number_input(f"Pre: {DOMAIN_NAMES[k]['ar' if is_ar else 'en']}", 0.0, max_v, st.session_state.pre_scores[k], 0.5, key=f"pre_{k}")

  delta_pts = round(total_milestones - pre_total_milestones, 1)
  delta_age = dev_age - pre_dev_age
  m1, m2 = st.columns(2)
  m1.metric(tr("تطور رصيد المعالم", "Milestones Progress"), f"{fmt_num(total_milestones)} / 170", delta=f"{delta_pts:+.1f}")
  m2.metric(tr("نمو العمر التطوري", "Dev. Age Growth"), f"{dev_age} {tr('ش', 'm')}", delta=f"{delta_age:+d}")

  st.image(make_prepost_chart_buf(), use_container_width=True)

  doc_cmp_title = tr(f"تقرير التدريب: المقارنة القبلية والبعدية (Pre/Post) - ملف {case_id}", f"Training Report: Pre/Post Comparison - Case {case_id}")
  doc_cmp = init_official_doc(doc_cmp_title)
  add_doc_p(doc_cmp, tr(f"الحالة: {child_code} | القبلي: {fmt_num(pre_total_milestones)}/170 -> البعدي: {fmt_num(total_milestones)}/170 | صافي النمو: {delta_pts:+.1f} نقطة", f"Case: {child_code} | Baseline: {fmt_num(pre_total_milestones)}/170 -> Post: {fmt_num(total_milestones)}/170 | Net Gain: {delta_pts:+.1f} pts"))
  for k in st.session_state.scores.keys():
    diff = st.session_state.scores[k] - st.session_state.pre_scores[k]
    add_doc_p(doc_cmp, f"{DOMAIN_NAMES[k]['ar' if is_ar else 'en']}: {fmt_num(st.session_state.pre_scores[k])} -> {fmt_num(st.session_state.scores[k])} ({diff:+.1f})", bullet=True)
  add_doc_chart(doc_cmp, make_prepost_chart_buf())
  buf_cmp = io.BytesIO()
  doc_cmp.save(buf_cmp)
  cmp_bytes = buf_cmp.getvalue()
  cmp_fname = f"Puzzle_Train_PrePost_{case_id}_{today_str}.docx"
  if st.download_button(tr("↓ سحب تقرير المقارنة القبلية والبعدية بالرسم البياني (Word)", "↓ Export Pre/Post Visual Report (Word)"), data=cmp_bytes, file_name=cmp_fname, use_container_width=True):
    archive_report(doc_cmp_title, "Training (.docx)", cmp_fname, cmp_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_prepost")

# التدريب 5
elif active == "mod_family_archive":
  tab_master_rep, tab_fam, tab_rep_arch, tab_xl_case = st.tabs([
      tr("التقرير النهائي الشامل", "Master Final Report"),
      tr("تقرير ولي الأمر", "Caregiver Report"),
      tr(f"أرشيف التقارير ({len(st.session_state.reports_archive)})", f"Reports Archive ({len(st.session_state.reports_archive)})"),
      tr("حفظ / استرجاع Excel", "Excel Backup & Restore"),
  ])

  with tab_master_rep:
    st.markdown(
        f"<div class='guide-box'>{tr('<strong>التقرير الإكلينيكي النهائي الشامل:</strong> يجمع هذا التقرير كافة مخرجات مسار التقييمات ومسار التدريب مع جميع الرسوم البيانية، محمياً بعلامة مائية في المنتصف وترويسة معتمدة.', '<strong>Master Comprehensive Clinical Report:</strong> Consolidates all stages and charts from both Assessment and Training tracks into one watermarked official document.')}</div>",
        unsafe_allow_html=True,
    )
    st.metric(tr("حالة اكتمال المراحل المسجلة", "Recorded Stages Progress"), f"{len(st.session_state.completed_stages)} / 9")
    m_title, m_bytes = build_master_comprehensive_report(child_code)
    m_fname = f"Puzzle_Master_FinalReport_{case_id}_{today_str}.docx"
    if st.download_button(
        label=tr("↓ استخراج وتحميل التقرير النهائي الشامل بالرسوم البيانية (Word)", "↓ Export & Download Master Comprehensive Visual Report (Word)"),
        data=m_bytes,
        file_name=m_fname,
        use_container_width=True,
    ):
      archive_report(m_title, "Master Final Report (.docx)", m_fname, m_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_family_archive")

  with tab_fam:
    strongest = sorted(st.session_state.scores.items(), key=lambda x: x[1], reverse=True)[:3]
    weakest = sorted([(k, v) for k, v in st.session_state.scores.items() if k in ["Mand", "Listener", "Social", "Play", "Tact", "Imitation"]], key=lambda x: x[1])[:3]
    reinf_line = ", ".join(st.session_state.spa_top_reinforcers)
    placement_line = get_placement_recommendation(total_transition)

    if is_ar:
      s1_ar = DOMAIN_NAMES[strongest[0][0]]["ar"]
      s2_ar = DOMAIN_NAMES[strongest[1][0]]["ar"]
      s3_ar = DOMAIN_NAMES[strongest[2][0]]["ar"]
      w1_ar = DOMAIN_NAMES[weakest[0][0]]["ar"]
      w2_ar = DOMAIN_NAMES[weakest[1][0]]["ar"]
      w3_ar = DOMAIN_NAMES[weakest[2][0]]["ar"]
      report_text = (
          f"عزيزي ولي أمر الحالة ({child_code})، تحية طيبة وبعد،\n\n"
          f"بناءً على التقييم السلوكي الشامل الذي أُجري عبر منظومة (بازل) بتاريخ {today_str} ({eval_round_label})، نشارككم ملخص النتائج وأولويات المرحلة القادمة:\n\n"
          f"1. أبرز نقاط القوة لدى طفلكم حالياً:\n"
          f"يُظهر الطفل تميزاً في مهارات ({s1_ar})، ({s2_ar})، و({s3_ar}).\n\n"
          f"2. البرامج التأسيسية ذات الأولوية في المرحلة القادمة:\n"
          f"سنركز على تنمية مهارات ({w1_ar})، ({w2_ar})، و({w3_ar}) وتعميمها في المنزل والمركز.\n\n"
          f"3. المعززات المفضلة التي تحفز الطفل أثناء التدريب:\n"
          f"({reinf_line}).\n\n"
          f"4. توصية البيئة التعليمية والتنسيب:\n"
          f"{placement_line}\n\n"
          "مع خالص التقدير،\n"
          "غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)"
      )
    else:
      s1_en = DOMAIN_NAMES[strongest[0][0]]["en"]
      s2_en = DOMAIN_NAMES[strongest[1][0]]["en"]
      s3_en = DOMAIN_NAMES[strongest[2][0]]["en"]
      w1_en = DOMAIN_NAMES[weakest[0][0]]["en"]
      w2_en = DOMAIN_NAMES[weakest[1][0]]["en"]
      w3_en = DOMAIN_NAMES[weakest[2][0]]["en"]
      report_text = (
          f"Dear Parent/Guardian of Case ({child_code}),\n\n"
          f"Based on the comprehensive behavioral assessment conducted via the Puzzle Clinical System on {today_str} ({eval_round_label}), below is a summary of current strengths and intervention priorities:\n\n"
          f"1. Current Strengths:\n"
          f"The learner demonstrates strong performance in {s1_en}, {s2_en}, and {s3_en}.\n\n"
          f"2. Foundational Priorities:\n"
          f"Intervention will prioritize developing and generalizing {w1_en}, {w2_en}, and {w3_en}.\n\n"
          f"3. Identified High-Preference Reinforcers (HP):\n"
          f"{reinf_line}.\n\n"
          f"4. Educational Placement Recommendation (LRE):\n"
          f"{placement_line}\n\n"
          "Sincerely,\n"
          "Ghada Faisal – Certified Behavior Analyst (IBA #108739169 | QASP-S #14574)"
      )

    st.text_area(tr("نص تقرير الأسرة الجاهز للنسخ أو المشاركة:", "Caregiver Summary Report:"), value=report_text.strip(), height=260)

    fam_doc_title = tr(f"تقرير التدريب: تقرير ولي الأمر المبسط - ملف {case_id}", f"Training Report: Caregiver Summary - Case {case_id}")
    doc_fam = init_official_doc(fam_doc_title)
    for line in report_text.strip().split("\n"):
      if line.strip():
        add_doc_p(doc_fam, line.strip())
    add_doc_chart(doc_fam, make_milestones_chart_buf())
    buf_fam = io.BytesIO()
    doc_fam.save(buf_fam)
    fam_bytes = buf_fam.getvalue()
    fam_fname = f"Puzzle_Train_FamilyReport_{case_id}_{today_str}.docx"
    if st.download_button(tr("↓ سحب تقرير الأسرة بالرسم البياني وحفظه (Word)", "↓ Export Caregiver Visual Report (Word)"), data=fam_bytes, file_name=fam_fname, use_container_width=True):
      archive_report(fam_doc_title, "Training (.docx)", fam_fname, fam_bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "mod_family_archive")

  with tab_rep_arch:
    st.subheader(tr("أرشيف التقارير والملفات التي أنشأها الأخصائي أو الأهل:", "Archive of Generated Reports (Therapist / Caregiver):"))
    st.caption(tr("تنبيه: الأرشيف داخل التطبيق يحفظ تقارير الجلسة الحالية؛ يُنصح بالاحتفاظ بالملفات المحمّلة على الجهاز أو ربط التخزين السحابي الدائم.", "Note: In-app archive is session-scoped; keep downloaded files or use persistent cloud storage."))
    if not st.session_state.reports_archive:
      st.info(tr("لا توجد تقارير مؤرشفة بعد. عند سحب أي تقرير مرحلي أو التقرير النهائي الشامل سيُحفظ هنا تلقائياً لسهولة الرجوع إليه.", "No archived reports yet. Any exported stage report or master report will automatically appear here."))
    else:
      df_arch_view = pd.DataFrame([
          {
              tr("التاريخ والوقت", "Date & Time"): r["timestamp"],
              tr("كود الحالة", "Case ID"): r["case_id"],
              tr("عنوان التقرير", "Report Title"): r["title"],
              tr("الصيغة", "Format"): r["type"],
              tr("اسم الملف", "File Name"): r["file_name"],
          }
          for r in st.session_state.reports_archive
      ])
      st.table(df_arch_view)

      for idx, r in enumerate(st.session_state.reports_archive):
        st.download_button(
            label=f"↓ {tr('إعادة تحميل:', 'Re-download:')} {r['file_name']} ({r['timestamp']})",
            data=r["bytes"],
            file_name=r["file_name"],
            mime=r["mime"],
            key=f"arch_dl_{idx}",
            use_container_width=True,
        )

  with tab_xl_case:
    excel_buf = io.BytesIO()
    df_meta = pd.DataFrame([{
        "Case_ID": case_id,
        "Chrono_Age": chrono_age,
        "Child_Code": st.session_state.child_code,
        "Eval_Round": eval_round_label,
        "Date_Saved": today_str,
    }])
    df_scores_xl = pd.DataFrame([
        {"Domain": k, "Post_Score": st.session_state.scores[k], "Pre_Score": st.session_state.pre_scores[k]}
        for k in st.session_state.scores.keys()
    ])
    df_barriers_xl = pd.DataFrame([
        {"Barrier": k, "Score": v} for k, v in st.session_state.barriers.items()
    ])
    df_trans_xl = pd.DataFrame([
        {"Axis": k, "Score": v} for k, v in st.session_state.transition_scores.items()
    ])
    df_mastered_xl = pd.DataFrame([
        {"Mastered_Item": m} for m in st.session_state.mastered_items
    ])

    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
      df_meta.to_excel(writer, index=False, sheet_name="Case_Info")
      df_scores_xl.to_excel(writer, index=False, sheet_name="Milestones_Scores")
      df_barriers_xl.to_excel(writer, index=False, sheet_name="Barriers_Scores")
      df_trans_xl.to_excel(writer, index=False, sheet_name="Transition_Scores")
      df_mastered_xl.to_excel(writer, index=False, sheet_name="Mastered_Items")

    xl_bytes = excel_buf.getvalue()
    xl_fname = f"Puzzle_Case_{case_id}_{today_str}.xlsx"
    dl_btn_lbl = tr(f"↓ حفظ وتنزيل ملف الحالة الشامل رقم ({case_id}) بصيغة Excel", f"↓ Save & Download Full Case File ({case_id}) as Excel (.xlsx)")
    if st.download_button(
        label=dl_btn_lbl,
        data=xl_bytes,
        file_name=xl_fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    ):
      archive_report(f"Full Case Excel ({case_id})", "Excel (.xlsx)", xl_fname, xl_bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    uploaded_xlsx = st.file_uploader(tr("استرجاع ملف حالة محفوظ سابقاً (.xlsx):", "Restore Saved Case File (.xlsx):"), type=["xlsx"])
    if uploaded_xlsx is not None:
      try:
        if st.button(tr("تحميل كافة بيانات الحالة من ملف Excel الآن", "Restore All Case Data from Excel Now")):
          xl_meta = pd.read_excel(uploaded_xlsx, sheet_name="Case_Info").iloc[0]
          st.session_state.case_id = str(xl_meta["Case_ID"])
          st.session_state.chrono_age = int(xl_meta["Chrono_Age"])
          st.session_state.child_code = str(xl_meta["Child_Code"])

          xl_sc = pd.read_excel(uploaded_xlsx, sheet_name="Milestones_Scores")
          for _, row in xl_sc.iterrows():
            dom = str(row["Domain"])
            if dom in st.session_state.scores:
              st.session_state.scores[dom] = float(row["Post_Score"])
              st.session_state.pre_scores[dom] = float(row["Pre_Score"])

          xl_bar = pd.read_excel(uploaded_xlsx, sheet_name="Barriers_Scores")
          for _, row in xl_bar.iterrows():
            b_key = str(row["Barrier"])
            if b_key in st.session_state.barriers:
              st.session_state.barriers[b_key] = int(row["Score"])

          xl_tr = pd.read_excel(uploaded_xlsx, sheet_name="Transition_Scores")
          for _, row in xl_tr.iterrows():
            t_key = str(row["Axis"])
            if t_key in st.session_state.transition_scores:
              st.session_state.transition_scores[t_key] = int(row["Score"])

          xl_mst = pd.read_excel(uploaded_xlsx, sheet_name="Mastered_Items")
          st.session_state.mastered_items = [str(x) for x in xl_mst["Mastered_Item"].dropna().tolist()]

          st.success(tr("تم استرجاع ملف الحالة من Excel بنجاح!", "Case file restored from Excel successfully!"))
          st.rerun()
      except Exception:
        st.error(tr("تعذر قراءة ملف Excel؛ تأكدي من رفع ملف صادر عن منظومة بازل.", "Could not read Excel file; please ensure it was exported from Puzzle."))

if active != "home":
  st.divider()
  render_nav_bar("bottom")

# 6. التذييل التنفيذي
contact_hdr = tr("تواصل مباشر", "Direct Contact")
acc_hdr = tr("الاعتمادات الموثقة", "Verified Accreditations")
sup_line = tr(
    "إشراف إكلينيكي: غادة فيصل • محلل سلوك دولي معتمد (IBA #108739169 | QASP-S #14574)",
    "Clinical Supervision: Ghada Faisal • Certified Behavior Analyst (IBA #108739169 | QASP-S #14574)",
)
rights_line = tr(
    "جميع الحقوق محفوظة - غادة فيصل أبو غالية © 2025",
    "All Rights Reserved - Ghada Faisal Abughalieh © 2025",
)

footer_html = (
    f"<div class='footer-executive-panel'>"
    f"<div class='footer-section-title'>{contact_hdr}</div>"
    f"<div class='footer-accent-bar'></div>"
    f"<div class='contact-grid'>"
    f"<a class='contact-item-row' href='mailto:ghada198718@gmail.com'>"
    f"<div class='contact-icon-box'><i class='bi bi-envelope'></i></div>"
    f"<span dir='ltr'>ghada198718@gmail.com</span>"
    f"</a>"
    f"<a class='contact-item-row' href='https://wa.me/962797987784' target='_blank'>"
    f"<div class='contact-icon-box'><i class='bi bi-whatsapp'></i></div>"
    f"<span>{tr('واتساب:', 'WhatsApp:')} <span dir='ltr'>+962 797987784</span></span>"
    f"</a>"
    f"<div class='contact-item-row'>"
    f"<div class='contact-icon-box'><i class='bi bi-geo-alt'></i></div>"
    f"<span>{tr('عمان، الأردن', 'Amman, Jordan')}</span>"
    f"</div>"
    f"</div>"
    f"<div class='footer-section-title' style='font-size:12px; margin-top:12px;'>{acc_hdr}</div>"
    f"<div class='footer-accent-bar'></div>"
    f"<div class='accreditations-row'>"
    f"<div class='acc-circle-badge'>"
    f"<div class='acc-stars'>★ ★ ★</div>"
    f"<div class='acc-code'>ACP</div>"
    f"<div class='acc-desc'>{tr('محتوى IBA معتمد', 'Approved IBA Content')}</div>"
    f"</div>"
    f"<div class='acc-circle-badge'>"
    f"<div class='acc-stars'>★ ★ ★</div>"
    f"<div class='acc-code'>ACP</div>"
    f"<div class='acc-desc'>{tr('محتوى IBT معتمد', 'Approved IBT Content')}</div>"
    f"</div>"
    f"<div class='acc-circle-badge'>"
    f"<div class='acc-stars'>★ ★ ★</div>"
    f"<div class='acc-code'>CEU</div>"
    f"<div class='acc-desc'>{tr('مزود معتمد', 'Approved Provider')}</div>"
    f"</div>"
    f"</div>"
    f"<div style='border-top:1px solid rgba(255,255,255,0.12); padding-top:10px; text-align:center !important;'>"
    f"<div style='font-size:11px; font-weight:700; color:#F5B7A6 !important; margin-bottom:3px;'>{sup_line}</div>"
    f"<div style='font-size:10px; color:#94A3B8 !important;'>{rights_line}</div>"
    f"</div>"
    f"</div>"
)
st.markdown(footer_html, unsafe_allow_html=True)
