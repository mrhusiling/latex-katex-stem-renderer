[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

<div dir="rtl">

# محرك تطبيع صيغ LaTeX و KaTeX و mhchem مع عزل الرموز

</div>

[![CI](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/latex-katex-stem-renderer/actions/workflows/ci.yml)
[![Live Portfolio](https://img.shields.io/badge/Interactive_Portfolio-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

<div dir="rtl">

> **معالجة رموز الرياضيات المفقودة (`U+1D400–U+1D7FF`) وحماية المتباينات داخل الصيغ أثناء ترميز HTML، مع معاينة KaTeX تفاعلية وتصدير Unicode نظيف إلى Excel.**

---

## عرض التنفيذ الحي ومعاينة النتائج

</div>

![Live Execution Demo](assets/demo.gif)

<div dir="rtl">

### قبل المعالجة ← بعد المعالجة (مخرجات معتمدة)

</div>

![Before and After Preview](assets/preview.png)

<div dir="rtl">

> **ملاحظة الخصوصية (NDA):** تم إخفاء جميع أسماء الشركات والنطاقات والمعرفات التجريبية بالرمز `**`، ولا يحتوي المستودع على أي مفاتيح API أو روابط خاصة.

---

## لمن هذا الحل وما المشكلات التي يعالجها؟

| الفئة المستهدفة | المشكلة اليدوية | النتيجة المؤتمتة |
| :--- | :--- | :--- |
| **منصات التعليم والاختبارات** | رموز Unicode الرياضية مثل `𝒙²` تظهر كمربعات فارغة على بعض الهواتف وملفات PDF | توحيد النطاقات الرياضية تلقائياً إلى أحرف قياسية متوافقة |
| **مطورو الويب وتطبيقات العرض** | دوال `html.escape` تفسد إشارات `<` و `>` داخل معادلات KaTeX | عزل المعادلات بوضع علامات مؤقتة قبل تنسيق Markdown ثم استعادتها بدون تلف |
| **فرق إعداد المحتوى والتقارير** | أكواد LaTeX الخام غير مقروءة داخل جداول Excel العادية | تحويل الكسور والصيغ الكيميائية إلى Unicode مقروء داخل الخلايا |

---

## المزايا ومخطط سير العمل

</div>

```mermaid
flowchart LR
    A["Messy OCR / LLM Math + mhchem Text"] --> B["Unicode Math-Alphanumeric Tofu Repair"]
    B --> C["Token Isolation ($$, $, \ce, IPA)"]
    C --> D["Safe Markdown + HTML Escape Outside Tokens"]
    D --> E["Browser KaTeX Preview + Plain-Unicode .xlsx"]
```

<div dir="rtl">

- **إصلاح الرموز الرياضية المشوهة:** معالجة نطاقات `U+1D400–U+1D7FF` وتحويلها إلى أحرف قياسية.
- **عزل الرموز على 4 مراحل:** حماية المعادلات وصيغ `mhchem` والرموز الصوتية IPA من تلف HTML.
- **ترقية رموز الهندسة تلقائياً:** تحويل `△` و `∠` و `⊥` و `∥` والدرجات `°` إلى صيغ KaTeX صالحة.
- **معاينة ويب حية + تصدير Excel:** صفحة `demo/index.html` وتقارير Unicode جاهزة.

---

## مقتطف من الكود الأساسي

</div>

```python
s = re.sub(r"(\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\])", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\$[^$\n]+?\$|\\\([\s\S]*?\\\))", lambda m: save_token(m.group(0)), s)
s = re.sub(r"(\\ce\{((?:[^{}]|\{[^{}]*\})*)\})", lambda m: save_token(f"${m.group(0)}$"), s)
# Escape outside Markdown prose/tables, then detokenize untouched math payloads
```

<div dir="rtl">

---

## التشغيل السريع والاختبارات الآلية

</div>

```bash
pip install -r requirements.txt
python stem_normalizer.py --output-dir out
python -m unittest discover -s tests -v
```

<div dir="rtl">

---

## هل ترغب في معاينة مجانية على بياناتك؟

أرسل 1–2 عينة عبر [mrhusiling.github.io](https://mrhusiling.github.io#estimator) أو البريد `mr.husiling@gmail.com` للحصول على **معاينة مجانية من 20 صفاً** قبل الطلب.

</div>
