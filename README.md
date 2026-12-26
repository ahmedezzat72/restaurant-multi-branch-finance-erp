# نظام مالية المطاعم متعددة الفروع — Restaurant Multi-Branch Finance ERP

![معاينة توضيحية للوحة المؤشرات — SAMPLE](preview.svg)

> **وعد واحد:** كل يوم تعرف مبيعات كل فرع، ما تم تحصيله فعلًا بكل وسيلة، أين الفرق ومن يتابعه غدًا، وكم ربح كل فرع — بأرقام مترابطة تثبتها فحوصات صفرية.

**SAMPLE — بيانات تجريبية خيالية بالكامل.** الفروع أسماء عامة (فرع أ / ب / ج)، ولا توجد أسماء شركات أو أرقام حقيقية. نموذج Portfolio/تعليمي من تصميم محاسب، ونموذج الويب التفاعلي بُني بمساعدة الذكاء الاصطناعي.

- 🌐 **العرض الحي (PLACEHOLDER — لم يُنشر بعد):** https://ahmedezzat72.github.io/restaurant-multi-branch-finance-erp/
  > هذا الرابط Placeholder مخطط للنشر على GitHub Pages، وهو **غير منشور حاليًا**. افتح `index.html` محليًا لتجربة النموذج الآن.
- 📊 **ملف Excel:** `restaurant-multi-branch-finance-erp.xlsx` (7 شيتات عربية RTL، بدون ماكرو أو روابط خارجية)
- 👤 **المؤلف:** Ahmed Ezzat Ahmed — محاسب تقارير مالية وP&L وتسوية إيرادات وأنظمة Excel — Cairo & Remote
- 🔗 **المعرض:** https://ahmedezzat72.github.io/ · **GitHub:** https://github.com/ahmedezzat72

---

## لمن هذا النظام؟

- **محاسب مطاعم/كافيهات متعددة الفروع** يراجع المبيعات مقابل التحصيل يوميًا ويريد سجل فروق واضحًا بمتابعة اليوم التالي.
- **صاحب/مدير فروع** يريد P&L لكل فرع ومقارنة عادلة (Prime Cost، عمولات، هامش) دون انتظار نهاية الشهر.
- **محاسب يبني معرض أعماله** ويريد نموذجًا عمليًا يشرح منهجه: تسوية أولًا، ثم ربحية، وفحص صفري قبل اعتماد أي رقم.

## الوحدات والمزايا

| الوحدة | ماذا تفعل |
|---|---|
| **لوحة المؤشرات** | 6 بطاقات KPI (مبيعات، تحصيل، فرق، عمولات، Prime Cost، صافي تقديري) + أعمدة مبيعات الفروع + دونات مزيج التحصيل + قائمة فروق مفتوحة |
| **التسوية اليومية** | مبيعات مقابل تحصيل (نقدي/بطاقات/بوابة دفع/توصيل) لكل فرع/يوم، فرق محسوب تلقائيًا، إضافة/تعديل/حذف صفوف |
| **العمولات** | نسب بوابة دفع وتوصيل **قابلة للتعديل** (افتراضات SAMPLE: 2.5% و15% — ليست أسعارًا مؤكدة لأي جهة) مع أساس وعمولة كل فرع |
| **فروق النقدية** | سجل كل فرق غير صفري (نقص/زيادة) مع حالة متابعة: قيد المتابعة — اليوم التالي / تمت التسوية في اليوم التالي |
| **المصروفات** | حسب الفرع والتصنيف (طعام، أجور، إيجار حصة فترة، مرافق، صيانة، تسويق، أخرى) مع إضافة/تعديل/حذف |
| **P&L الفروع** | قائمة دخل شهرية لكل فرع + مجمّع: إيراد، طعام، أجور، Prime Cost ونسبته، عمولات، مصروفات أخرى، صافي وهامشه |
| **مقارنة الفروع** | حصة الإيراد، Prime Cost %، العمولات، الصافي والهامش، وفرق التحصيل — مع تمييز أعلى هامش |
| **الفحوصات الصفرية** | 5 فحوصات في الويب و6 في Excel، كلها يجب أن تساوي **0.00 ✓** |

مزايا عامة: تصفية بالفرع والشهر والبحث تحدّث المؤشرات والرسوم والجداول معًا · تصدير/استيراد CSV · حفظ محلي `localStorage` · إعادة تعيين إلى SAMPLE ومسح كامل · طباعة نظيفة · عربي RTL متجاوب · جداول داخل حاويات تمرير أفقي · ملف واحد `index.html` بدون أي مكتبات أو CDN.

## المعاينة واللقطات

الصورة أعلاه (`preview.svg`) **رسم توضيحي مُولّد من قيم SAMPLE** (مبيعات 425,000 ج.م، تحصيل 424,590 ج.م، صافي تقديري 104,494.75 ج.م، Prime Cost ‏63.84%) — **ليست لقطة شاشة من متصفح**. لقطات حقيقية من المتصفح تُضاف عند النشر.

<details>
<summary>أرقام SAMPLE الأساسية (ديسمبر 2026، 18 صف تسوية + 12 مصروف)</summary>

| الفرع | المبيعات ج.م |
|---|---:|
| فرع أ | 200,950 |
| فرع ب | 134,200 |
| فرع ج | 89,850 |
| **الإجمالي** | **425,000** |

إجمالي التحصيل 424,590 ج.م · فرق التحصيل 410 ج.م (6 فروق صغيرة، 2 منها قيد متابعة اليوم التالي) · عمولات تقديرية 14,205.25 ج.م · صافي تقديري 104,494.75 ج.م (هامش 24.59%).

</details>

## البدء السريع

**الويب:** افتح `index.html` في أي متصفح — لا تثبيت ولا إنترنت. عدّل الصفوف والنسب، وكل شيء يُحفظ محليًا في متصفحك.

**Excel:** افتح `restaurant-multi-branch-finance-erp.xlsx` — لا تفعيل ماكرو. **الأصفر = إدخال، الأزرق = معادلة.** لإعادة توليد الملف:

```bash
python3 build_workbook.py            # يكتب xlsx بجانب السكربت
python3 build_workbook.py out.xlsx   # أو مسار اختياري
python3 tests/run_tests.py           # الاختبارات
```

**CSV:** `sample-data.csv` بنفس أعمدة التسوية اليومية (`date,branch,sales,cash,card,gateway,delivery,follow_status,note`) — استورده من واجهة الويب أو عدّله ثم أعد استيراده.

## منطق الحساب

- **إجمالي التحصيل** = نقدي + بطاقات + بوابة دفع + توصيل.
- **فرق التحصيل** = المبيعات − إجمالي التحصيل. الموجب نقص تحصيل يحتاج متابعة اليوم التالي، والسالب زيادة.
- **عمولة البوابة** = تحصيل بوابة الدفع × نسبة البوابة (قابلة للتعديل) · **عمولة التوصيل** = تحصيل التوصيل × نسبة التوصيل (قابلة للتعديل).
- **Prime Cost** = تكلفة الطعام والمشروبات + الأجور والرواتب · **Prime Cost %** = Prime Cost ÷ الإيراد.
- **صافي الربح التقديري** = الإيراد − الطعام − الأجور − العمولات − مصروفات التشغيل الأخرى.
- **مصروفات أخرى** = إجمالي المصروفات − الطعام − الأجور (حتى لا يُحسب بند مرتين).

## شيتات ملف Excel

| الشيت | المحتوى |
|---|---|
| شرح | الهدف، قاعدة الأصفر/الأزرق، حدود النموذج، بداية شهر جديد |
| إعدادات | نسبتا العمولة (أصفر، قابلة للتعديل)، الشهر، العملة، أسماء الفروع |
| تسوية يومية | 18 صف SAMPLE + صفوف احتياطية بمعادلات جاهزة، قوائم منسدلة، تنسيق شرطي للفروق، تجميد وفلاتر |
| مصروفات | 12 صف SAMPLE + احتياطي، قوائم فرع/تصنيف |
| P&L فروع | SUMIFS لكل فرع + مجمّع، Prime Cost % وهامش |
| لوحة المؤشرات | KPI حية + جدول إيراد الفروع + رسم أعمدة |
| فحوصات | 6 فحوصات صفرية مع حالة ✓/⚠ |

كل الشيتات عربية RTL، إعداد طباعة A4 (عرض صفحة واحدة، عناوين مكررة، تذييل)، بدون ماكرو وبدون روابط خارجية.

## الفحوصات الصفرية

1. المبيعات − التحصيل − الفرق = 0.00
2. مجموع إيرادات الفروع − الإيراد الإجمالي = 0.00
3. صافي P&L − إعادة حسابه من مكوناته = 0.00
4. مجموع وسائل التحصيل − إجمالي التحصيل = 0.00
5. (طعام + أجور + أخرى) − إجمالي المصروفات = 0.00
6. (Excel) إجمالي مصروفات الشيت − إجمالي P&L = 0.00

## النطاق الصادق — ما هذا وما ليس هذا

**هذا:** نموذج تعليمي/Portfolio ببيانات خيالية يوضح منهج محاسب في تسوية المبيعات والتحصيل اليومية وP&L الفروع، بنسختين متطابقتين منطقيًا (ويب + Excel).

**ليس هذا:** ليس نظام تشغيل مطاعم أو نقاط بيع، ولا بديلًا عن نظام محاسبي كامل أو مكتب ضرائب، ولا يقدم إقرارات ضريبية، ولا يدّعي خبرة برمجية — نموذج الويب بُني بمساعدة الذكاء الاصطناعي، والتصميم المحاسبي ومنطق التسوية من المؤلف. نسب العمولات افتراضات عرض قابلة للتعديل وليست أسعار أي بوابة دفع أو منصة توصيل.

## الترخيص

© Ahmed Ezzat Ahmed — نموذج Portfolio ببيانات SAMPLE. الاطلاع والتعلم مسموحان؛ للاستخدام التجاري تواصل مع المؤلف أولًا.

## المؤلف

**Ahmed Ezzat Ahmed** — محاسب (تقارير مالية، P&L وتسوية إيرادات، أنظمة Excel) — Cairo & Remote
المعرض: https://ahmedezzat72.github.io/ · GitHub: https://github.com/ahmedezzat72

---

## English summary

**Restaurant Multi-Branch Finance ERP** is an original portfolio/learning SAMPLE designed by accountant **Ahmed Ezzat Ahmed** (financial reporting, P&L & revenue reconciliation, Excel systems; Cairo & Remote). It pairs a single-file Arabic RTL web demo (zero dependencies; built with AI assistance) with a 7-sheet Arabic RTL Excel workbook (no macros, no external links) sharing the same logic and fictional SAMPLE data (generic Branch A/B/C — no real company names or figures).

Modules: dashboard KPIs and CSS/SVG charts; daily sales vs collections reconciliation (cash/card/payment gateway/delivery); editable gateway/delivery commission assumptions; cash-difference log with next-day follow-up status; expenses; monthly P&L per branch plus combined; prime cost (food + labor) %; branch comparison; and a zero-difference checks panel (every check must read 0.00). Filters (branch/month/search) update KPIs, charts and tables together; daily and expense rows support add/edit/delete; CSV export/import, print styles, `localStorage` persistence, reset-to-SAMPLE and clear are included.

Live demo link above is a **placeholder, not yet published** — open `index.html` locally. The preview image is an illustration generated from SAMPLE values, not a browser screenshot. This is not a restaurant operating/POS system, not a replacement for a full accounting system or tax office, and commission rates are editable display assumptions, not confirmed provider prices.

© Ahmed Ezzat Ahmed — portfolio SAMPLE; contact the author for commercial use.
Portfolio: https://ahmedezzat72.github.io/ · GitHub: https://github.com/ahmedezzat72
