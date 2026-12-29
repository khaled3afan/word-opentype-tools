# Project status

## Completed and verified
- 2026-12-29: Public repository created under `khaled3afan/word-opentype-tools` on `main`, with bilingual description, discovery topics, and a bilingual README. No release yet.

## Not yet verified
- Word VBA numeric bitmask combination, Arabic OpenType rendering, toggling on mixed selections, saving and reopening documents, and Undo.
- No installable template, binary, signed package, or Windows runtime testing yet. License to be finalized before publishing code for reuse.

## Next step
1. Design a compact ribbon with 20 numbered toggles (SS01–SS20); no font-specific translated names. Include ligature and contextual alternate controls and reset.
2. Build a macro-free A4 DOCX comparison using SIL Alkalami (free OFL) specimen: `ج ججج ح ححح خ خخخ اَ اُ اِ باَ باُ باِ`. Four rows: default, SS07, SS08, both. Set complex-script font and RTL; use individual `w14:styleSet` IDs 7 and 8, not VBA bit values. Verify actual Word rendering on user's installed version and a supported desktop version; save/reopen and inspect both IDs.
3. Only after the proof, build a RibbonX/VBA add-in prototype and test installation and removal in clean Word profile. Do not instruct users to disable macro protection.

## Decisions and constraints
- Working name: Word OpenType Tools, part of Harf (حَرْف).
- Desktop Windows Word first; test Word 2021 compatibility and current supported desktop version. No server, database, or commercial font redistribution.
- Controls must be generic; only features supported by the selected font and Word can affect rendering. Retain the document's editable text.
- The [DOCX spec](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/4bf1dfaa-74a2-4c3b-a1bb-e3f719c94bf8) confirms multiple IDs in a run but not runtime behavior. Test font [features](https://software.sil.org/alkalami/features/).
