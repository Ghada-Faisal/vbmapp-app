import datetime
import io
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# 1. إعداد الصفحة
st.set_page_config(
    page_title="G-Ai VBMAPP Clinical System",
    page_icon="🧠",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# 2. تنسيقات CSS متجاوبة للهاتف وتفرض RTL
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');

html, body, [data-testid="stAppViewContainer"] {
    direction: RTL;
    text-align: right;
    font-family: 'Cairo', sans-serif;
    background-color: #f8f9fa;
}

#MainMenu, footer, header {visibility: hidden;}

.hero-section {
    text-align: center;
    padding: 15px 0 8px 0;
}
.hero-badge {
    display: inline-block;
    background-color: #fff0f6;
    color: #d63384;
    border: 1px solid #f8bbd0;
    padding: 4px 14px;
    border-radius: 50px;
    font-size: 12px;
    font-weight: 700;
    margin-bottom: 8px;
}
.hero-title {
    font-size: 26px;
    font-weight: 800;
    color: #1a202c;
    margin: 4px 0;
}
.hero-desc {
    color: #4a5568;
    font-size: 13.5px;
    margin-bottom: 14px;
}

/* أزرار البطاقات */
div.stButton > button {
    width: 100%;
    border-radius: 16px;
    border: 1.5px solid #e2e8f0;
    background-color: #ffffff;
    color: #2d3748;
    padding: 12px 6px;
    font-size: 13.5px;
    font-weight: 700;
    transition: all 0.2s ease;
    box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    min-height: 66px;
}
div.stButton > button:hover, div.stButton > button:focus {
    border-color: #e84393;
    background-color: #fff0f6;
    color: #e84393;
}

/* بطاقات المؤشرات */
[data-testid="stMetric"] {
    background-color: #ffffff;
    border: 1px solid #edf2f7;
    padding: 12px 14px;
    border-radius: 16px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.02);
}
</style>
""",
    unsafe_allow_html=True,
)

# تهيئة حالة الجلسة
if "selected_tool" not in st.session_state:
  st.session_state.selected_tool = "تقييم VB-MAPP الشامل"

if "scores" not in st.session_state:
  st.session_state.scores = {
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

if "barriers" not in st.session_state:
  st.session_state.barriers = {
      "السلوكيات السلبية": 3,
      "التحكم التعليمي والهروب": 4,
      "ضعف الطلب الوظيفي": 4,
      "ضعف التسمية": 2,
      "ضعف التقليد الحركي": 2,
      "ضعف التقليد اللفظي": 2,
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

if "trials" not in st.session_state:
  st.session_state.trials = []

# القاموس السريري لصياغة الأهداف السلوكية المخصصة وفق معايير ABA
DOMAIN_OBJECTIVES = {
    "Mand": (
        "أن يبادر الطفل بطلب 10 معززات أو أنشطة مختلفة تلقائياً وبشكل وظيفي"
        " (بالكلمة أو الإشارة) عند توفر الدافعية (MO) وبدون تلقين لفظي،"
        " بمعيار إتقان 80% عبر 3 جلسات متتالية و3 معالجين."
    ),
    "Listener": (
        "أن يستجيب الطفل كـ مستمع لتنفيذ 15 تعليمة حركية وتمييز 25 مثيراً"
        " بصرياً من بين مصفوفة مشتتات، بمعيار إتقان 80% عبر 3 جلسات متتالية."
    ),
    "Tact": (
        "أن يسمّي الطفل 25 عنصراً وفعلاً مألوفاً في البيئة الطبيعية عند رؤيتها"
        " دون تلقين إيكوي، بمعيار إتقان 80% عبر 3 جلسات متتالية و3 بيئات."
    ),
    "Social": (
        "أن يبادر الطفل بالتفاعل الاجتماعي مع الأقران (المشاركة، تبادل الأدوار،"
        " أو متابعة اهتمام القرين) لـ 5 مرات في الجلسة بمعيار إتقان 80%."
    ),
    "Play": (
        "أن ينخرط الطفل في لعب وظيفي وبنائي مستقل ومتنوع لمدة 10 دقائق متواصلة"
        " دون سلوكيات نمطية، بمعيار إتقان 80% عبر 3 جلسات."
    ),
    "Imitation": (
        "أن يقلد الطفل 15 حركة كبرى ودقيقة مع أشياء وبدونها فور عرض النموذج"
        " (S^D)، بمعيار إتقان 80% عبر 3 جلسات متتالية."
    ),
    "Echoic": (
        "أن يكرر الطفل 20 مقطعاً صوتياً وكلمة ثنائية المقطع بوضوح وتطابق صوتي"
        " فور سماعها، بمعيار إتقان 80% عبر 3 جلسات."
    ),
    "VP-MTS": (
        "أن يطابق الطفل 25 صورة ومجسماً غير متطابق تماماً (Non-identical) ويصنف"
        " حسب الفئة، بمعيار إتقان 80% عبر 3 جلسات."
    ),
    "Vocal": (
        "أن يصدر الطفل 15 تنويعاً صوتياً وكلمة تلقائية وظيفية أثناء اللعب"
        " الحر خلال 30 دقيقة، بمعيار إتقان 80%."
    ),
    "LRFFC": (
        "أن يختار الطفل العنصر الصحيح من مصفوفة بناءً على وظيفته أو صفته أو"
        " فئته لـ 15 مثيراً، بمعيار إتقان 80% عبر 3 جلسات."
    ),
    "Intraverbal": (
        "أن يجيب الطفل على 15 سؤالاً حوارياً بسيطاً (ماذا، أين، من) ويكمل"
        " العبارات المألوفة دون مثير بصري، بمعيار إتقان 80%."
    ),
    "Group": (
        "أن يتبع الطفل التعليمات الجماعية والروتين الصفي ضمن مجموعة من 3 أطفال"
        " لمدة 15 دقيقة دون هروب، بمعيار إتقان 80%."
    ),
    "Linguistic": (
        "أن يستخدم الطفل جملاً مكونة من 3 كلمات تتضمن الصفات والضمائر وحروف"
        " الجر بشكل صحيح، بمعيار إتقان 80%."
    ),
    "Reading": (
        "أن يطابق الطفل 15 كلمة مكتوبة مع صورها ويميز أصوات الحروف الأساسية،"
        " بمعيار إتقان 80%."
    ),
    "Writing": (
        "أن ينسخ الطفل اسمه و10 حروف وأشكال هندسية بدقة حركية ضمن السطر،"
        " بمعيار إتقان 80%."
    ),
    "Math": (
        "أن يطابق الطفل الأرقام (1-10) بالكميات المقابلة ويعدّ الأشياء وظيفياً،"
        " بمعيار إتقان 80%."
    ),
}

# 3. الترويسة المركزية الموثقة
st.markdown(
    """
<div class="hero-section">
    <div class="hero-badge">نظام التقييم والتخطيط السلوكي المعتمد • إشراف: غادة فيصل (IBA #108739169 | QASP-S #14574)</div>
    <div class="hero-title">منصة التحليل السلوكي التطبيقي</div>
    <div class="hero-desc">استدلال سريري حتمي مبني على مصفوفة VB-MAPP ومعايير الممارسة المبنية على البراهين</div>
</div>
""",
    unsafe_allow_html=True,
)

# 4. شريط تعريف الحالة السريع
col_id, col_age, col_name = st.columns([1.4, 1.4, 1.8])
with col_id:
  case_id = st.text_input("رقم الملف", value="4180")
with col_age:
  chrono_age = st.number_input("العمر (شهور)", 1, 240, 48)
with col_name:
  child_code = st.text_input("رمز الحالة", value="أ. م.")

# 5. شبكة البطاقات السريرية الثماني
st.markdown(
    "<p style='font-size:13px; color:#4a5568; margin-top:8px;"
    " font-weight:700;'>اختر الوحدة الإكلينيكية:</p>",
    unsafe_allow_html=True,
)

r1c1, r1c2, r1c3, r1c4 = st.columns(4)
with r1c1:
  if st.button("📊\nتقييم VB-MAPP"):
    st.session_state.selected_tool = "تقييم VB-MAPP الشامل"
with r1c2:
  if st.button("🚧\nتحليل العوائق"):
    st.session_state.selected_tool = "تحليل العوائق الـ 24"
with r1c3:
  if st.button("🎯\nخطة ITP فردية"):
    st.session_state.selected_tool = "خطة التدخل الفردية ITP"
with r1c4:
  if st.button("🧩\nمنهج كارولينا"):
    st.session_state.selected_tool = "منهج كارولينا والنمو المبكر"

r2c1, r2c2, r2c3, r2c4 = st.columns(4)
with r2c1:
  if st.button("📋\nورقة بيانات"):
    st.session_state.selected_tool = "ورقة جمع البيانات DTT"
with r2c2:
  if st.button("🛡️\nبروتوكولات"):
    st.session_state.selected_tool = "البروتوكولات التأسيسية"
with r2c3:
  if st.button("📈\nمؤشرات BI"):
    st.session_state.selected_tool = "لوحة مؤشرات الأداء BI"
with r2c4:
  if st.button("📑\nتقرير الأسرة"):
    st.session_state.selected_tool = "تقرير ولي الأمر المبسط"

st.divider()
active = st.session_state.selected_tool
st.subheader(f"الوحدة النشطة: {active} (ملف {case_id})")

# الحسابات السريرية المشتركة
total_milestones = sum(st.session_state.scores.values())
if total_milestones <= 25:
  dev_age = round((total_milestones / 25) * 12)
elif total_milestones <= 75:
  dev_age = round(12 + ((total_milestones - 25) / 50) * 18)
else:
  dev_age = round(30 + ((total_milestones - 75) / 95) * 18)
clinical_gap = max(0, chrono_age - dev_age)
total_barriers = sum(st.session_state.barriers.values())
today_str = datetime.date.today().strftime("%Y-%m-%d")

# دالة الاستدلال السريري الحتمي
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
        "تباين إجرائي ومهارات معزولة (Splinter Skills): تفوق ملحوظ في"
        f" المعالجة البصرية ({st.session_state.scores['VP-MTS']}/15) مقابل"
        f" ضعف حاد في الطلب الوظيفي ({st.session_state.scores['Mand']}/15)؛"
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

# =========================================================
# الوحدة 1: تقييم VB-MAPP الشامل (16 مجالاً)
# =========================================================
if active == "تقييم VB-MAPP الشامل":
  tab1, tab2, tab3 = st.tabs([
      "المجالات الأساسية (1-6)",
      "الاجتماعية واللفظية (7-11)",
      "الأكاديمية المتقدمة (12-16)",
  ])
  with tab1:
    c1, c2 = st.columns(2)
    st.session_state.scores["Mand"] = c1.number_input(
        "1. الطلب (Mand /15)", 0.0, 15.0, st.session_state.scores["Mand"], 0.5
    )
    st.session_state.scores["Tact"] = c2.number_input(
        "2. التسمية (Tact /15)",
        0.0,
        15.0,
        st.session_state.scores["Tact"],
        0.5,
    )
    st.session_state.scores["Listener"] = c1.number_input(
        "3. المستمع (Listener /15)",
        0.0,
        15.0,
        st.session_state.scores["Listener"],
        0.5,
    )
    st.session_state.scores["VP-MTS"] = c2.number_input(
        "4. المطابقة (VP-MTS /15)",
        0.0,
        15.0,
        st.session_state.scores["VP-MTS"],
        0.5,
    )
    st.session_state.scores["Play"] = c1.number_input(
        "5. اللعب (Play /15)", 0.0, 15.0, st.session_state.scores["Play"], 0.5
    )
    st.session_state.scores["Social"] = c2.number_input(
        "6. الاجتماعي (Social /15)",
        0.0,
        15.0,
        st.session_state.scores["Social"],
        0.5,
    )

  with tab2:
    c1, c2 = st.columns(2)
    st.session_state.scores["Imitation"] = c1.number_input(
        "7. التقليد الحركي (Imitation /10)",
        0.0,
        10.0,
        st.session_state.scores["Imitation"],
        0.5,
    )
    st.session_state.scores["Echoic"] = c2.number_input(
        "8. التقليد اللفظي (Echoic /10)",
        0.0,
        10.0,
        st.session_state.scores["Echoic"],
        0.5,
    )
    st.session_state.scores["Vocal"] = c1.number_input(
        "9. اللفظ التلقائي (Vocal /5)",
        0.0,
        5.0,
        st.session_state.scores["Vocal"],
        0.5,
    )
    st.session_state.scores["LRFFC"] = c2.number_input(
        "10. المستمع بالفئة (LRFFC /10)",
        0.0,
        10.0,
        st.session_state.scores["LRFFC"],
        0.5,
    )
    st.session_state.scores["Intraverbal"] = c1.number_input(
        "11. الحوار (Intraverbal /10)",
        0.0,
        10.0,
        st.session_state.scores["Intraverbal"],
        0.5,
    )

  with tab3:
    c1, c2 = st.columns(2)
    st.session_state.scores["Group"] = c1.number_input(
        "12. الروتين الصفي (Group /10)",
        0.0,
        10.0,
        st.session_state.scores["Group"],
        0.5,
    )
    st.session_state.scores["Linguistic"] = c2.number_input(
        "13. البنية اللغوية (Linguistic /10)",
        0.0,
        10.0,
        st.session_state.scores["Linguistic"],
        0.5,
    )
    st.session_state.scores["Reading"] = c1.number_input(
        "14. القراءة (Reading /5)",
        0.0,
        5.0,
        st.session_state.scores["Reading"],
        0.5,
    )
    st.session_state.scores["Writing"] = c2.number_input(
        "15. الكتابة (Writing /5)",
        0.0,
        5.0,
        st.session_state.scores["Writing"],
        0.5,
    )
    st.session_state.scores["Math"] = c1.number_input(
        "16. الرياضيات (Math /5)", 0.0, 5.0, st.session_state.scores["Math"], 0.5
    )

  # عرض المؤشرات في صفين (2x2) لوضوح تام على الهاتف
  m_r1c1, m_r1c2 = st.columns(2)
  m_r1c1.metric("رصيد المعالم الكلي", f"{sum(st.session_state.scores.values())} / 170")
  m_r1c2.metric("العمر التطوري التقديري", f"{dev_age} شهراً")

  m_r2c1, m_r2c2 = st.columns(2)
  m_r2c1.metric("الفجوة النمائية", f"{clinical_gap} شهراً")
  m_r2c2.metric("عبء العوائق السلوكية", f"{total_barriers} / 96")

  plt.close("all")
  fig, ax = plt.subplots(figsize=(9, 6))
  labels = list(st.session_state.scores.keys())[::-1]
  vals = [st.session_state.scores[k] for k in labels]
  ax.barh(labels, vals, color="#e84393", height=0.65)
  ax.axvline(5, color="#00b894", linestyle="--", label="Level 1 (5)")
  ax.axvline(10, color="#fdcb6e", linestyle="--", label="Level 2 (10)")
  ax.axvline(15, color="#6c5ce7", linestyle="--", label="Level 3 (15)")
  ax.set_xlim(0, 16.5)
  ax.set_title(f"Case {case_id} | 16-Domain VB-MAPP Profile ({today_str})")
  ax.legend(loc="lower right")
  st.pyplot(fig)

  # الاستنتاج الإكلينيكي
  findings = get_clinical_findings()
  st.subheader("الاستنتاج الإكلينيكي وتحديد الأولويات:")
  for f in findings:
    st.info(f)

  # تصدير Word الرسمي الموثق
  doc = Document()
  h = doc.add_heading(
      f"تقرير التقييم السريري الشامل (VB-MAPP) - ملف {case_id}", 1
  )
  h.alignment = WD_ALIGN_PARAGRAPH.RIGHT
  doc.add_paragraph(
      f"تاريخ التقرير: {today_str} | رمز الحالة: {child_code} | العمر الزمني:"
      f" {chrono_age} شهراً"
  )
  doc.add_paragraph(
      f"رصيد المعالم: {sum(st.session_state.scores.values())} / 170 | العمر"
      f" التطوري التقديري: {dev_age} شهراً | الفجوة النمائية: {clinical_gap}"
      f" شهراً | عبء العوائق: {total_barriers} / 96"
  )
  doc.add_heading("الاستنتاجات الإكلينيكية والتوصيات:", 2)
  for f in findings:
    doc.add_paragraph(f, style="List Bullet")
  doc.add_heading("تفصيل الدرجات عبر المجالات الـ 16:", 2)
  for k, v in st.session_state.scores.items():
    doc.add_paragraph(f"{k}: {v}", style="List Bullet")
  doc.add_paragraph("\n---")
  doc.add_paragraph(
      "الاعتماد الإكلينيكي: غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169 |"
      " QASP-S #14574). صدر هذا التقرير وفق المعايير المهنية والأخلاقية"
      " للتحليل السلوكي التطبيقي."
  )
  buf = io.BytesIO()
  doc.save(buf)
  st.download_button(
      "📥 تحميل التقرير السريري الرسمي الموثق (Word)",
      data=buf.getvalue(),
      file_name=f"VBMAPP_Official_{case_id}_{today_str}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 2: تحليل العوائق السلوكية الـ 24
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
  st.metric("إجمالي عبء العوائق", f"{sum(st.session_state.barriers.values())} / 96")

  st.subheader("العوائق الحرجة ذات الأولوية (درجة 3 أو 4):")
  if high_barriers:
    for hb, score in high_barriers.items():
      st.warning(
          f"**{hb} ({score}/4):** يتطلب خطة تدخل سلوكي وظيفي (BIP) وبروتوكول"
          " تأسيسي قبل التوسع في المطالب المعرفية."
      )
  else:
    st.success("لا توجد عوائق سلوكية حرجة مرتفعة حالياً.")

# =========================================================
# الوحدة 3: توليد خطة التدخل الفردية (ITP) بمنطق الأولويات النمائية
# =========================================================
elif active == "خطة التدخل الفردية ITP":
  st.success(
      "تم ترتيب الأهداف وفق التسلسل النمائي الصارم (إعطاء الأولوية للمهارات"
      " التواصلية والتأسيسية قبل المجالات الأكاديمية):"
  )

  # تصنيف المجالات لمنع القفز للأكاديمي قبل التأسيس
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

  # اختيار المجالات ذات الأولوية حسب الجاهزية النمائية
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
  if total_milestones >= 75 and len(candidates) < 5:
    candidates += [(k, st.session_state.scores[k]) for k in academic_keys]

  priority_domains = sorted(candidates, key=lambda x: x[1])[:5]

  itp_rows = []
  for dom, sc in priority_domains:
    obj_text = DOMAIN_OBJECTIVES.get(dom, "")
    itp_rows.append({
        "المجال المستهدف": dom,
        "الرصيد الحالي": sc,
        "الهدف السلوكي القابل للقياس (SMART)": obj_text,
    })

  df_itp = pd.DataFrame(itp_rows)
  st.table(df_itp)

  if total_milestones < 75:
    st.caption(
        "ملاحظة سريرية: تم تأجيل أهداف القراءة والكتابة والرياضيات تلقائياً"
        " لعدم استيفاء الطفل متطلبات الجاهزية التواصلية واللغوية (المستوى"
        " الأول والثاني)."
    )

  doc_itp = Document()
  doc_itp.add_heading(
      f"خطة التدخل الفردية (ITP) - ملف {case_id} ({today_str})", 1
  )
  for r in itp_rows:
    doc_itp.add_heading(
        f"المجال: {r['المجال المستهدف']} (الرصيد: {r['الرصيد الحالي']})", 2
    )
    doc_itp.add_paragraph(r["الهدف السلوكي القابل للقياس (SMART)"])
  doc_itp.add_paragraph(
      "\nالاعتماد الإكلينيكي: غادة فيصل – محلل سلوك دولي معتمد (IBA #108739169"
      " | QASP-S #14574)."
  )
  buf_itp = io.BytesIO()
  doc_itp.save(buf_itp)
  st.download_button(
      "📥 تحميل خطة ITP المعتمدة (Word)",
      data=buf_itp.getvalue(),
      file_name=f"ITP_{case_id}_{today_str}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 4: منهج كارولينا والنمو المبكر
# =========================================================
elif active == "منهج كارولينا والنمو المبكر":
  st.info(
      f"مواءمة مهارات الاستقلالية والحياة اليومية للعمر التطوري ({dev_age}"
      " شهراً):"
  )
  c1, c2 = st.columns(2)
  cognition = c1.slider("الإدراك وحل المشكلات (%)", 0, 100, 45)
  self_help = c2.slider("العناية بالذات والأكل واللبس (%)", 0, 100, 40)
  fine_motor = c1.slider("الحركات الدقيقة والتآزر (%)", 0, 100, 55)
  gross_motor = c2.slider("الحركات الكبرى والتوازن (%)", 0, 100, 70)

  st.markdown("**توصيات الدمج مع برنامج VB-MAPP:**")
  if self_help < 50:
    st.markdown(
        "* **أولوية العناية بالذات:** تقسيم مهارات غسل اليدين وارتداء الملابس"
        " عبر تحليل المهام (Task Analysis) والتسلسل العكسي (Backward Chaining)."
    )
  if fine_motor < 60:
    st.markdown(
        "* **الحركات الدقيقة:** دمج أنشطة اللضم، الفك والتركيب، ومسك القلم"
        " ضمن حصص اللعب المستقل والمطابقة البصرية."
    )

# =========================================================
# الوحدة 5: ورقة جمع البيانات الرقمية أثناء الجلسة (DTT)
# =========================================================
elif active == "ورقة جمع البيانات DTT":
  target_skill = st.text_input(
      "الهدف التدريبي في الجلسة", value="الطلب الوظيفي (Mand) لـ 5 معززات"
  )
  prompt_level = st.selectbox(
      "مستوى التلقين المخطط",
      ["مستقل (Independent)", "تلقين لفظي جزئي", "تلقين إيمائي", "تلقين جسدي كامل"],
  )

  st.markdown("**تسجيل المحاولات الفوري:**")
  b1, b2, b3, b4 = st.columns(4)
  if b1.button("✅ مستقل (+)"):
    st.session_state.trials.append("+")
  if b2.button("🟡 بتلقين (P)"):
    st.session_state.trials.append("P")
  if b3.button("❌ خطأ (-)"):
    st.session_state.trials.append("-")
  if b4.button("🔄 مسح"):
    st.session_state.trials = []

  total_t = len(st.session_state.trials)
  if total_t > 0:
    ind_count = st.session_state.trials.count("+")
    mastery_pct = round((ind_count / total_t) * 100, 1)

    m1, m2 = st.columns(2)
    m1.metric("إجمالي المحاولات", total_t)
    m2.metric("نسبة الاستقلالية", f"{mastery_pct}% (المعيار ≥80%)")
    st.write("سجل المحاولات:", " | ".join(st.session_state.trials))

    # تصدير سجل DTT إلى Excel
    dtt_buf = io.BytesIO()
    df_dtt = pd.DataFrame({
        "رقم المحاولة": list(range(1, total_t + 1)),
        "الاستجابة": st.session_state.trials,
        "الهدف": [target_skill] * total_t,
        "التاريخ": [today_str] * total_t,
        "رقم الملف": [case_id] * total_t,
    })
    with pd.ExcelWriter(dtt_buf, engine="openpyxl") as writer:
      df_dtt.to_excel(writer, index=False, sheet_name="DTT_Session")
    st.download_button(
        "📥 تصدير سجل الجلسة (Excel)",
        data=dtt_buf.getvalue(),
        file_name=f"DTT_{case_id}_{today_str}.xlsx",
        use_container_width=True,
    )
  else:
    st.caption("لم يتم تسجيل أي محاولات في هذه الجلسة بعد.")

# =========================================================
# الوحدة 6: البروتوكولات التأسيسية (Foundational Protocols)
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
# الوحدة 7: لوحة مؤشرات الأداء السريري (BI Dashboard)
# =========================================================
elif active == "لوحة مؤشرات الأداء BI":
  m1, m2 = st.columns(2)
  m1.metric("نسبة الإنجاز الكلية", f"{round((total_milestones/170)*100, 1)}%")
  m2.metric("نسبة العوائق السلوكية", f"{round((total_barriers/96)*100, 1)}%")
  st.metric(
      "كثافة التدخل السريري الموصى بها",
      "25 - 30 ساعة/أسبوع" if clinical_gap >= 18 else "15 - 20 ساعة/أسبوع",
  )

  lvl_data = pd.DataFrame({
      "المجال": list(st.session_state.scores.keys()),
      "الدرجة المحققة": list(st.session_state.scores.values()),
  })
  st.bar_chart(lvl_data.set_index("المجال"))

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

بناءً على التقييم السلوكي الشامل الذي أُجري للطفل بتاريخ {today_str} (العمر الزمني: {chrono_age} شهراً)، نشارككم ملخص نقاط القوة وأولويات المرحلة القادمة:

1. أبرز نقاط القوة لدى طفلكم حالياً:
يُظهر الطفل تميزاً واضحاً في مهارات ({strongest[0][0]})، ({strongest[1][0]})، و({strongest[2][0]})، وهي مهارات نعتمد عليها كركيزة أساسية لتطوير تواصله اليومي.

2. المهارات التأسيسية التي سنركز عليها في المركز والمنزل:
سنعمل معاً خلال الفترة القادمة على تنمية مهارات ({weakest[0][0]})، ({weakest[1][0]})، و({weakest[2][0]}) لمساعدة الطفل على التعبير عن احتياجاته باستقلالية أكبر.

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
