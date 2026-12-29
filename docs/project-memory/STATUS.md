# Project status

## Completed and verified
- 2026-12-29: Generated a macro-free A4 DOCX fixture with a numbered ribbon sketch, two fonts (installed Qomra and free Alkalami), and four rows per font. Source: `tests/make_fixture.py` (requires `python-docx` and `lxml`). Automated XML assertions passed for feature IDs, complex-script font, OpenType compatibility setting, and no macros/embedded objects. Local HarfBuzz shaping of the Qomra specimen produced distinct default/SS01/SS02/both glyph sequences. This is not a Word runtime test. Fixture delivered to the user for testing in their installed desktop Word.
- 2026-12-29: Public repository created under `khaled3afan/word-opentype-tools` on `main`, with bilingual description, discovery topics, and a bilingual README. No release yet.

## Not yet verified
- Word VBA numeric bitmask combination, Arabic OpenType rendering, toggling on mixed selections, saving and reopening documents, and Undo.
- No installable template, binary, signed package, or Windows runtime testing yet. License to be finalized before publishing code for reuse.

## Next step
1. Obtain the user's screenshot of the four Qomra rows in desktop Word; verify save/reopen and inspect both feature IDs. Use the optional Alkalami comparison if needed (free OFL; SS07 and SS08 are independent). Test a supported Word build too; the cloud computer has no desktop Word runtime.
3. Only after the proof, build a RibbonX/VBA add-in prototype and test installation and removal in clean Word profile. Do not instruct users to disable macro protection.

## Decisions and constraints
- Working name: Word OpenType Tools, part of Harf (حَرْف).
- Desktop Windows Word first; test Word 2021 compatibility and current supported desktop version. No server, database, or commercial font redistribution.
- Controls must be generic; only features supported by the selected font and Word can affect rendering. Retain the document's editable text.
- The [DOCX spec](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/4bf1dfaa-74a2-4c3b-a1bb-e3f719c94bf8) confirms multiple IDs in a run but not runtime behavior. Test font [features](https://software.sil.org/alkalami/features/).
