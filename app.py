import io
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from docx import Document

# 1. إعداد الصفحة
st.set_page_config(
    page_title="G-Ai VBMAPP Studio",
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
.hero-sub {
    color: #718096;
    font-size: 13px;
    margin-bottom: 6px;
}
.hero-title {
    font-size: 28px;
    font-weight: 800;
    color: #1a202c;
    margin: 4px 0;
}
.hero-desc {
    color: #4a5568;
    font-size: 14px;
    margin-bottom: 16px;
}

/* أزرار البطاقات */
div.stButton > button {
    width: 100%;
    border-radius: 16px;
    border: 1.5px solid #e2e8f0;
    background-color: #ffffff;
    color: #2d3748;
    padding: 14px 8px;
    font-size: 14px;
    font-weight: 700;
    transition: all 0.2s ease;
    box-shadow: 0 2px 6px rgba(0,0,0,0.03);
    min-height: 68px;
}
div.stButton > button:hover, div.stButton > button:focus {
    border-color: #e84393;
    background-color: #fff0f6;
    color: #e84393;
}

/* زر التشغيل الرئيسي الوردي */
.primary-btn div.stButton > button {
    background-color: #e84393 !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 16px !important;
    min-height: 48px !important;
    font-size: 15px !important;
    box-shadow: 0 4px 12px rgba(232, 67, 147, 0.25) !important;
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

# تهيئة حالة الجلسة لتخزين بيانات التقييم ومشاركتها بين جميع الأدوات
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

# 3. الترويسة المركزية
st.markdown(
    """
<div class="hero-section">
    <div class="hero-sub">استوديو التحليل السلوكي المؤتمت • إشراف: غادة فيصل IBA & QASP-S</div>
    <div class="hero-title">ماذا نُنشئ اليوم؟</div>
    <div class="hero-desc">اختاري الأداة السريرية لتوليد التقييم، خطط التدخل، أو أوراق جمع البيانات فوراً</div>
</div>
""",
    unsafe_allow_html=True,
)

# 4. شريط تعريف الحالة السريع
col_id, col_age, col_name = st.columns([1.5, 1.5, 2])
with col_id:
  case_id = st.text_input("معرّف الملف", value="4180")
with col_age:
  chrono_age = st.number_input("العمر (شهور)", 1, 240, 48)
with col_name:
  child_code = st.text_input("الاسم الرمزي للطفل", value="أ. م.")

# 5. شبكة البطاقات السريرية الثماني (تفاعلية بالكامل)
st.markdown(
    "<p style='font-size:13px; color:#718096; margin-top:8px;"
    " font-weight:600;'>اختاري الوحدة السريرية:</p>",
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

# الحسابات المشتركة
total_milestones = sum(st.session_state.scores.values())
if total_milestones <= 25:
  dev_age = round((total_milestones / 25) * 12)
elif total_milestones <= 75:
  dev_age = round(12 + ((total_milestones - 25) / 50) * 18)
else:
  dev_age = round(30 + ((total_milestones - 75) / 95) * 18)
clinical_gap = max(0, chrono_age - dev_age)
total_barriers = sum(st.session_state.barriers.values())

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

  m1, m2, m3, m4 = st.columns(4)
  m1.metric("رصيد المعالم", f"{sum(st.session_state.scores.values())} / 170")
  m2.metric("العمر التطوري", f"{dev_age} شهراً")
  m3.metric("الفجوة النمائية", f"{clinical_gap} شهراً")
  m4.metric("عبء العوائق", f"{total_barriers} / 96")

  plt.close("all")
  fig, ax = plt.subplots(figsize=(9, 6))
  labels = list(st.session_state.scores.keys())[::-1]
  vals = [st.session_state.scores[k] for k in labels]
  ax.barh(labels, vals, color="#e84393", height=0.65)
  ax.axvline(5, color="#00b894", linestyle="--", label="Level 1 (5)")
  ax.axvline(10, color="#fdcb6e", linestyle="--", label="Level 2 (10)")
  ax.axvline(15, color="#6c5ce7", linestyle="--", label="Level 3 (15)")
  ax.set_xlim(0, 16.5)
  ax.set_title(f"Case {case_id} | 16-Domain VB-MAPP Profile")
  ax.legend(loc="lower right")
  st.pyplot(fig)

  # تصدير Word
  doc = Document()
  doc.add_heading(f"تقرير التقييم السريري الشامل VB-MAPP - ملف {case_id}", 1)
  doc.add_paragraph(
      f"الطفل: {child_code} | العمر الزمني: {chrono_age} شهراً | العمر"
      f" التطوري: {dev_age} شهراً | الفجوة: {clinical_gap} شهراً"
  )
  for k, v in st.session_state.scores.items():
    doc.add_paragraph(f"{k}: {v}", style="List Bullet")
  buf = io.BytesIO()
  doc.save(buf)
  st.download_button(
      "📥 تحميل التقرير السريري الكامل (Word)",
      data=buf.getvalue(),
      file_name=f"VBMAPP_{case_id}.docx",
      use_container_width=True,
  )

# =========================================================
# الوحدة 2: تحليل العوائق السلوكية الـ 24
# =========================================================
elif active == "تحليل العوائق الـ 24":
  st.info(
      "قيّمي كل عائق من 0 (لا يوجد) إلى 4 (عائق شديد يعيق التعلم). الدرجات"
      " 3 و 4 تستدعي تدخلاً فورياً."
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
          f"**{hb} ({score}/4):** يتطلب خطة تعديل سلوك وظيفية (BIP) وبروتوكول"
          " تأسيسي قبل التوسع في الأهداف الأكاديمية."
      )
  else:
    st.success("لا توجد عوائق سلوكية حرجة مرتفعة حالياً.")

# =========================================================
# الوحدة 3: توليد خطة التدخل الفردية (ITP) تلقائياً
# =========================================================
elif active == "خطة التدخل الفردية ITP":
  st.success(
      "تم استخراج الأهداف السلوكية ذات الأولوية تلقائياً بناءً على أدنى"
      " الدرجات في مصفوفة VB-MAPP المدخلة:"
  )
  # ترتيب المجالات من الأضعف للأقوى
  sorted_domains = sorted(st.session_state.scores.items(), key=lambda x: x[1])
  priority_domains = sorted_domains[:5]

  itp_rows = []
  for dom, sc in priority_domains:
    goal_text = (
        f"أن يظهر الطفل {child_code} استجابات مستقلة في مهارات ({dom}) لرفع"
        f" رصيده من {sc} إلى {min(15.0, sc + 2.0)} نقطة بمعيار إتقان 80% خلال 3"
        " جلسات متتالية عبر 3 معالجين."
    )
    itp_rows.append(
        {"المجال المستهدف": dom, "الرصيد الحالي": sc, "الهدف السلوكي المقترح": goal_text}
    )

  df_itp = pd.DataFrame(itp_rows)
  st.table(df_itp)

  doc_itp = Document()
  doc_itp.add_heading(f"خطة التدخل الفردية (ITP) - ملف {case_id}", 1)
  for r in itp_rows:
    doc_itp.add_heading(
        f"المجال: {r['المجال المستهدف']} (الرصيد: {r['الرصيد الحالي']})", 2
    )
    doc_itp.add_paragraph(r["الهدف السلوكي المقترح"])
  buf_itp = io.BytesIO()
  doc_itp.save(buf_itp)
  st.download_button(
      "📥 تحميل خطة ITP بصيغة Word",
      data=buf_itp.getvalue(),
      file_name=f"ITP_{case_id}.docx",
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
      "الهدف التدريبي الحالي في الجلسة", value="الطلب الوظيفي (Mand) لـ 5 معززات"
  )
  prompt_level = st.selectbox(
      "مستوى التلقين المخطط",
      ["مستقل (Independent)", "تلقين لفظي جزئي", "تلقين إيمائي", "تلقين جسدي كامل"],
  )

  st.markdown("**تسجيل المحاولات الفوري (اضغطي لتسجيل كل محاولة):**")
  b1, b2, b3, b4 = st.columns(4)
  if b1.button("✅ استجابة مستقلة (+)"):
    st.session_state.trials.append("+")
  if b2.button("🟡 بتلقين (P)"):
    st.session_state.trials.append("P")
  if b3.button("❌ استجابة خاطئة (-)"):
    st.session_state.trials.append("-")
  if b4.button("🔄 مسح المحاولات"):
    st.session_state.trials = []

  total_t = len(st.session_state.trials)
  if total_t > 0:
    ind_count = st.session_state.trials.count("+")
    prompt_count = st.session_state.trials.count("P")
    err_count = st.session_state.trials.count("-")
    mastery_pct = round((ind_count / total_t) * 100, 1)

    m1, m2, m3 = st.columns(3)
    m1.metric("إجمالي المحاولات", total_t)
    m2.metric("نسبة الاستقلالية", f"{mastery_pct}%")
    m3.metric(
        "حالة الإتقان",
        "متقن (≥80%)" if mastery_pct >= 80 else "قيد التدريب",
    )
    st.write("سجل المحاولات:", " | ".join(st.session_state.trials))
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
  m1, m2, m3 = st.columns(3)
  m1.metric("نسبة الإنجاز الكلية", f"{round((total_milestones/170)*100, 1)}%")
  m2.metric("مؤشر كثافة التدخل الموصى به", "25 - 30 ساعة/أسبوع" if clinical_gap >= 18 else "15 - 20 ساعة/أسبوع")
  m3.metric("نسبة العوائق السلوكية", f"{round((total_barriers/96)*100, 1)}%")

  # توزيع النقاط حسب المستويات
  lvl_data = pd.DataFrame({
      "المجال": list(st.session_state.scores.keys()),
      "الدرجة المحققة": list(st.session_state.scores.values()),
  })
  st.bar_chart(lvl_data.set_index("المجال"))

# =========================================================
# الوحدة 8: تقرير ولي الأمر المبسط (Family Report)
# =========================================================
elif active == "تقرير ولي الأمر المبسط":
  strongest = sorted(st.session_state.scores.items(), key=lambda x: x[1], reverse=True)[:3]
  weakest = sorted(st.session_state.scores.items(), key=lambda x: x[1])[:3]

  report_text = f"""
عزيزي ولي أمر الطفل ({child_code})، تحية طيبة وبعد،

بناءً على التقييم السلوكي الشامل الذي أُجري للطفل (عمره الزمني {chrono_age} شهراً)، يسرنا مشاركتكم ملخص نقاط القوة وأولويات المرحلة القادمة بلغة واضحة:

1. أبرز نقاط القوة لدى طفلكم حالياً:
يُظهر الطفل تميزاً واضحاً في مهارات ({strongest[0][0]})، ({strongest[1][0]})، و({strongest[2][0]})، وهي مهارات نعتمد عليها كركيزة أساسية لتطوير تواصله وتفاعله اليومي.

2. المهارات التي سنركز عليها في المنزل والمركز:
سنعمل معاً خلال الفترة القادمة على تنمية مهارات ({weakest[0][0]})، ({weakest[1][0]})، و({weakest[2][0]}) لمساعدة الطفل على التعبير عن احتياجاته باستقلالية أكبر.

3. دور الأسرة الداعم في المنزل:
* تشجيع الطفل على استخدام الكلمة أو الإشارة لطلب الأشياء المحببة قبل إعطائها له مباشرة.
* الحفاظ على روتين يومي هادئ وتعزيز محاولات التواصل الإيجابية فوراً.

مع خالص التقدير،
غادة فيصل – محلل سلوك دولي معتمد (IBA & QASP-S)
"""
  st.text_area("نص التقرير الجاهز للنسخ أو الإرسال عبر واتساب:", value=report_text.strip(), height=320)
