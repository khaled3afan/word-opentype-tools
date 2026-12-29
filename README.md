# Word OpenType Tools · حَرْف

**A planned Microsoft Word add-in for combining OpenType font features.**  
Toggle stylistic sets (SS01–SS20), ligatures, and contextual alternates from a dedicated ribbon without opening the Font dialog each time.

> **Status: in development.** There is no downloadable add-in yet. Compatibility and feature combinations must be tested in desktop Word before the first release.

## What we are building

- A permanent ribbon tab for Microsoft Word on Windows.
- Independent numbered toggles from SS01 to SS20, with multiple sets active together.
- Ligature and contextual alternate controls, plus a clear/reset button.
- Visible selection state and Undo support.
- Works with installed Arabic and Latin OpenType fonts that support the requested features. Unsupported features may have no effect.
- A simple installation and uninstallation experience, without changing global macro security settings.

Initial target: desktop Microsoft Word on Windows, including compatibility testing on Word 2021 and a currently supported Word build. Word for the web, mobile and macOS are not initial targets.

## Development roadmap

- [ ] Verify combined stylistic sets using a macro-free DOCX test specimen and a freely licensed OpenType font.
- [ ] Build and test the RibbonX/VBA prototype with numbered, independent controls.
- [ ] Check save/reopen, Undo, mixed selections, Arabic shaping and Latin fonts.
- [ ] Package a standalone add-in and test installation/uninstallation in a clean Word profile.
- [ ] Publish a verified first release with installation instructions and license.

## العربية

<div dir="rtl">

**حَرْف | أدوات خصائص الخطوط في مايكروسوفت وورد**

مشروع لتطوير إضافة مجانية تسهّل تفعيل خصائص OpenType المتقدمة في الخطوط العربية واللاتينية من شريط أدوات ثابت داخل برنامج وورد، بدل الوصول إليها من نافذة الخط المتقدمة في كل مرة.

### المزايا المخطط لها

- عشرون زرًا مرقّمًا من SS01 إلى SS20 للمجموعات الأسلوبية.
- تفعيل عدة مجموعات في الوقت نفسه وإلغاء أي مجموعة دون إلغاء البقية.
- التحكم بالأحرف المركبة والبدائل السياقية وإعادة ضبط الخصائص.
- إظهار حالة الخيارات المحددة، مع دعم التراجع عن التعديلات.
- تثبيت وإزالة الإضافة بسهولة، دون الحاجة إلى تعطيل حماية وورد.

تعمل الخصائص بحسب ما يدعمه الخط المثبّت ومحرك النص في وورد؛ لا تضيف الإضافة أشكالًا جديدة إلى الخطوط.

**حالة المشروع: قيد التطوير.** لم يُنشر إصدار قابل للتثبيت بعد. نرحب بالملاحظات وتجارب الخطوط في قسم Issues بعد توفر النسخة التجريبية.

</div>

## References

- [Word VBA: Font.StylisticSet](https://learn.microsoft.com/en-us/office/vba/api/word.font.stylisticset)
- [Microsoft Word DOCX specification: multiple stylistic sets](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/4bf1dfaa-74a2-4c3b-a1bb-e3f719c94bf8)
- [Office Fluent Ribbon](https://learn.microsoft.com/en-us/office/vba/library-reference/concepts/overview-of-the-office-fluent-ribbon)
- [OpenType font features](https://learn.microsoft.com/en-us/typography/opentype/spec/featurelist)
