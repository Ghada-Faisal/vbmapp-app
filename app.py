import base64
import datetime
import io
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

# القاموس الإكلينيكي ثنائي اللغة للمجالات الـ 16 مع الدرجة القصوى لكل مجال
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
    "Linguistic": {
        "ar": "البنية اللغوية (Linguistic)",
        "en": "Linguistic Structure",
        "max": 10,
    },
    "Reading": {"ar": "القراءة (Reading)", "en": "Reading", "max": 5},
    "Writing": {"ar": "الكتابة (Writing)", "en": "Writing", "max": 5},
    "Math": {"ar": "الرياضيات (Math)", "en": "Mathematics", "max": 5},
}

ALL_MODULES_META = [
    {
        "id": "mod_milestones",
        "stage": "eval",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "1. تقييم المعالم النمائية (170 معلماً)",
        "title_en": "1. Milestones Assessment (170)",
        "sub_ar": "المستويات الثلاثة والشبكة التفصيلية + تقرير المرحلة",
        "sub_en": "3 Developmental Levels, Grid & Stage Report",
    },
    {
        "id": "mod_barriers",
        "stage": "eval",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "2. تقييم عوائق التعلم (24 عائقاً)",
        "title_en": "2. Barriers Assessment (24)",
        "sub_ar": "تحديد أولويات التدخل السلوكي (BIP) + تقرير المرحلة",
        "sub_en": "Behavioral Intervention Plan (BIP) & Stage Report",
    },
    {
        "id": "mod_transition",
        "stage": "eval",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "3. تقييم الجاهزية الانتقالية (18 محوراً)",
        "title_en": "3. Transition Assessment (18)",
        "sub_ar": "تحديد التنسيب التعليمي (LRE) + تقرير المرحلة",
        "sub_en": "LRE Placement & Stage Report",
    },
    {
        "id": "mod_spa",
        "stage": "eval",
        "stage_ar": "قسم التقييمات الإكلينيكية",
        "stage_en": "Clinical Assessments",
        "title_ar": "4. تقييم المعززات (SPA) + الرسم البياني",
        "title_en": "4. Stimulus Preference Assessment (SPA)",
        "sub_ar": "المفرد، المزدوج، المتعدد، السلوك الحر + الأعمدة البيانية",
        "sub_en": "Paired, Single, MSWO/MSW, Free Operant & Bar Chart",
    },
    {
        "id": "mod_itp",
        "stage": "train",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "1. خطة البرامج التدريبية (ITP)",
        "title_en": "1. Individualized Treatment Plan (ITP)",
        "sub_ar": "ترتيب الأولويات وبناء البرامج + وثيقة الخطة",
        "sub_en": "Clinical Prioritization & ITP Document",
    },
    {
        "id": "mod_dtt",
        "stage": "train",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "2. التدريب (DTT / DTI) وتصحيح الأخطاء",
        "title_en": "2. DTT / DTI & Error Correction",
        "sub_ar": "المساعدات، الاقتران، المراحل + ورقة 10 محاولات",
        "sub_en": "Prompts, Pairing, Phases & 10-Trial Sheet",
    },
    {
        "id": "mod_appendages",
        "stage": "train",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "3. ملحقات التدريب الرسمية (1 – 5)",
        "title_en": "3. Training Appendages (1 – 5)",
        "sub_ar": "التتبع، الرسم التراكمي، الفحص Y/N، المتقن + التقرير",
        "sub_en": "Tracking, Cumulative Graph, Probe & Report",
    },
    {
        "id": "mod_prepost",
        "stage": "train",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "4. المقارنة القبلية والبعدية",
        "title_en": "4. Pre / Post Assessment Comparison",
        "sub_ar": "قياس الأثر النمائي + تقرير المقارنة",
        "sub_en": "Baseline vs. Current Outcome & Report",
    },
    {
        "id": "mod_family_archive",
        "stage": "train",
        "stage_ar": "قسم التدريب والملحقات",
        "stage_en": "Training & Follow-up",
        "title_ar": "5. تقرير الأسرة، التقرير الشامل والأرشيف",
        "title_en": "5. Family Report, Master Report & Archive",
        "sub_ar": "التقرير النهائي المجمّع، أرشيف التقارير، وملف Excel",
        "sub_en": "Master Report, Reports Log & .xlsx Archive",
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

# تهيئة حالة الجلسة واللغة والمسار النشط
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
if "eval_round" not in st.session_state:
  st.session_state.eval_round = "التقييم الأول / Initial Assessment"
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

if "completed_stages" not in st.session_state:
  st.session_state.completed_stages = set()
if "reports_archive" not in st.session_state:
  st.session_state.reports_archive = []

if "student_registry" not in st.session_state:
  st.session_state.student_registry = {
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
if "reveal_real_name_in_reports" not in st.session_state:
  st.session_state.reveal_real_name_in_reports = False

if "admin_unlocked" not in st.session_state:
  st.session_state.admin_unlocked = False
if "admin_pin" not in st.session_state:
  st.session_state.admin_pin = "14574"

query_admin = st.query_params.get("admin", "")
if query_admin == st.session_state.admin_pin:
  st.session_state.admin_unlocked = True
  st.session_state.selected_tool = "admin"

if "cfg_primary_color" not in st.session_state:
  st.session_state.cfg_primary_color = "#1B2A4A"
if "cfg_accent_color" not in st.session_state:
  st.session_state.cfg_accent_color = "#E87A5D"
if "cfg_bg_color" not in st.session_state:
  st.session_state.cfg_bg_color = "#F7F5F0"
if "cfg_hover_color" not in st.session_state:
  st.session_state.cfg_hover_color = "#EEF1F8"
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
  st.session_state.cfg_clinic_name_ar = "منظومة الاستدلال السلوكي والتدخل الإكلينيكي"
if "cfg_clinic_name_en" not in st.session_state:
  st.session_state.cfg_clinic_name_en = "Behavioral Reasoning & Clinical Intervention System"
if "cfg_hero_desc_ar" not in st.session_state:
  st.session_state.cfg_hero_desc_ar = (
      "منصة سريرية متكاملة مقسمة إلى مسارين مستقلين: مسار التقييمات الإكلينيكية"
      " (المعالم، العوائق، الانتقالية، المعززات) ومسار برامج التدريب والمتابعة"
      " (ITP, DTT/DTI, الملحقات، والأرشيف)، مع إمكانية سحب تقرير لكل مرحلة"
      " وتقرير نهائي شامل."
  )
if "cfg_hero_desc_en" not in st.session_state:
  st.session_state.cfg_hero_desc_en = (
      "An integrated clinical platform organized into two clear tracks: Clinical"
      " Assessments (Milestones, Barriers, Transition, SPA) and Training &"
      " Follow-up (ITP, DTT/DTI, Appendages, Archive), supporting stage-by-stage"
      " and comprehensive final reports."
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

# 2. CSS متجاوب بالكامل مع إطار الشعار الأنيق داخل الـ Navbar
p_col = st.session_state.cfg_primary_color
a_col = st.session_state.cfg_accent_color
bg_col = st.session_state.cfg_bg_color
hov_col = st.session_state.cfg_hover_color

st.markdown(
    f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&family=Inter:wght@400;600;700;800&display=swap');

@keyframes editorialFade {{
    from {{ opacity: 0; transform: translateY(5px); }}
    to {{ opacity: 1; transform: translateY(0); }}
}}

html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
    direction: LTR !important;
    font-family: 'Cairo', 'Inter', sans-serif !important;
    background-color: #FFFFFF !important;
    color: {p_col} !important;
    max-width: 100vw !important;
    overflow-x: hidden !important;
}}

section[data-testid="stSidebar"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"],
#MainMenu, footer, header {{
    display: none !important;
    position: fixed !important;
    left: -9999px !important;
    width: 0px !important;
    height: 0px !important;
    opacity: 0 !important;
    pointer-events: none !important;
}}

.block-container {{
    direction: {dir_css} !important;
    text-align: {align_css} !important;
    padding-left: 0.9rem !important;
    padding-right: 0.9rem !important;
    padding-top: 1rem !important;
    max-width: 780px !important;
    box-sizing: border-box !important;
}}

label, p, h1, h2, h3, h4, h5, h6, .stMarkdown, [data-testid="stWidgetLabel"] {{
    direction: {dir_css} !important;
    text-align: {align_css} !important;
    font-family: 'Cairo', 'Inter', sans-serif !important;
    color: {p_col} !important;
    word-wrap: break-word !important;
}}

[data-baseweb="select"], [data-baseweb="select"] > div, [data-baseweb="popover"],
ul[role="listbox"], li[role="option"], [data-testid="stSelectbox"] div {{
    direction: {dir_css} !important;
    text-align: {align_css} !important;
    font-family: 'Cairo', 'Inter', sans-serif !important;
}}
[data-baseweb="select"] > div {{
    background-color: #FFFFFF !important;
    border-radius: 10px !important;
    border: 1px solid #E2E6F0 !important;
}}

[data-testid="stHorizontalBlock"] {{
    direction: {dir_css} !important;
    width: 100% !important;
    max-width: 100% !important;
    box-sizing: border-box !important;
    gap: 8px !important;
}}
[data-testid="stColumn"], [data-testid="column"] {{
    min-width: 0 !important;
    box-sizing: border-box !important;
}}

@media (max-width: 640px) {{
    [data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) {{
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        width: 100% !important;
        gap: 6px !important;
    }}
    [data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) > [data-testid="stColumn"],
    [data-testid="stHorizontalBlock"]:not(:has(input)):not(:has([data-baseweb="select"])) > [data-testid="column"] {{
        flex: 1 1 0px !important;
        width: 0px !important;
        min-width: 0px !important;
        max-width: 100% !important;
    }}
    [data-testid="stHorizontalBlock"]:has(input),
    [data-testid="stHorizontalBlock"]:has([data-baseweb="select"]) {{
        flex-direction: column !important;
    }}
    
