# مهارة ملفات Excel العربية (arabic-xlsx)

مهارة لوكلاء البرمجة (Agent Skill) لبناء وتعديل ملفات Excel عربية باتجاه
يمين-ليسار (RTL) سليم، تفتح في Excel الحقيقي من غير رسائل إصلاح ومن غير
أخطاء `#NAME?`.

## المشكلة

أغلب مهارات Excel العامة لا تعالج العربية، فتخرج ملفات فيها:

- ورقة أو أكثر باتجاه يسار-ليمين لأن علم الاتجاه لكل ورقة على حدة ونُسيت
  ورقة الإعدادات أو الورقة المخفية.
- أعمدة معكوسة يدويًا فوق علم الاتجاه، فتنعكس مرتين وتتكسر الصيغ.
- نص مختلط عربي/إنجليزي/أرقام بترتيب بصري غلط.
- دوال حديثة مكتوبة برمجيًا تظهر `#NAME?` في Excel 2021 لأنها تحتاج بادئة
  `_xlfn.` في XML الملف.
- ملف يفتح تمامًا في LibreOffice لكن Excel يطلب إصلاحه
  («واجهنا مشكلة مع بعض المحتوى») بسبب مكتبة البناء أو بنية الرسم البياني.

## الحل

ملف [`skills/arabic-xlsx/SKILL.md`](skills/arabic-xlsx/SKILL.md) يجمع
القواعد المجربة: علم الاتجاه لكل ورقة، ترتيب قراءة الخلايا، خطوط تدعم
العربية، النسب ككسور، بدائل الدوال القديمة الآمنة (ومنها روابط واتساب
بـ `SUBSTITUTE` بدل `ENCODEURL`)، قاعدة الرسوم البيانية المعكوسة، وفحص
إلزامي قبل التسليم يشمل فتح الملف في Excel الحقيقي.

## الاستخدام مع وكلاء البرمجة

انسخ مجلد `skills/arabic-xlsx/` إلى مجلد مهارات وكيلك (مثلًا
`.claude/skills/` أو `~/.config/.../skills/` حسب الأداة)، أو الصق محتوى
`SKILL.md` في تعليمات المشروع. بعدها اطلب من الوكيل بناء ملف Excel عربي
وسيطبق القواعد وفحص ما قبل التسليم.

## مثال وفحص

```bash
pip install xlsxwriter
python3 examples/make_grades_example.py          # يبني ملف درجات تجريبي
python3 scripts/audit_arabic_xlsx.py grades-example.xlsx
```

- [`examples/make_grades_example.py`](examples/make_grades_example.py):
  يبني مصنف درجات عربي صغير ببيانات وهمية: ورقة إعدادات وورقة درجات،
  صيغ حية بدوال قديمة آمنة، ونسب وتقديرات.
- [`scripts/audit_arabic_xlsx.py`](scripts/audit_arabic_xlsx.py): فحص
  بالمكتبة القياسية فقط (قراءة فقط): علم الاتجاه لكل ورقة، ومسح XML عن
  `_xlfn` والدوال الحديثة وأخطاء `#REF!`/`#NAME?`، ومراجع فئات الرسوم.

## الترخيص

MIT — انظر [LICENSE](LICENSE).

---

## English summary

**arabic-xlsx** is an Agent Skill for building and editing Arabic RTL
`.xlsx` workbooks that open cleanly in real Excel (tested against Excel
2021): per-sheet right-to-left flags, cell reading order for mixed
Arabic/Latin/number text, Arabic-capable fonts, percents as fractions,
pre-2007 function equivalents to avoid `#NAME?` from missing `_xlfn.`
prefixes, reversed-category charts, and a mandatory pre-delivery audit
(direction check, XML scan, recalculation on a copy, visual preview, and
opening the file in real Excel — LibreOffice alone is not proof, since some
library/version combinations produce files Excel asks to repair).

Copy `skills/arabic-xlsx/` into your agent's skills folder, or paste
`SKILL.md` into your project instructions. Includes a dummy-data grades
example (`examples/`) and a stdlib-only audit script (`scripts/`).
MIT licensed.
