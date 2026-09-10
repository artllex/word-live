# Native Word visual review — 2026-09-10

Status: PASS for the four-page visual specimen, not a blanket certification
of every Word configuration or a public-marketplace release approval.

## Evidence

- Generated using `New-VisualProof.ps1`, Microsoft Word LTSC native PDF export.
- Local artifact: `artifacts/WordLive-Visual-20260910-025900.pdf` (four A4 pages).
- SHA-256: `6D211AFBE7968656D3EEED976699DE060112A71E974F03EE665588ABBBDC125F`.
- All four pages rendered with Poppler at 1700 px and inspected as images,
  after the final fixture correction. Export success alone was not used as QA.
- Generated DOCX/PDF/PNG files remain local ignored test artifacts.

## Page-by-page inspection

1. Cover and TOC: Polish glyphs, readable entries, correct body page references,
   intentional whitespace and no cover page number.
2. Body/table/code/footnote: native reference after the requested phrase,
   readable table and syntax colours, footnote above footer, body page 1.
3. Two columns: visible gutter/rule, no overlap, clean body background, page 2.
4. Equations/image/chart: three separate squared terms, proper quadratic
   fraction, right-aligned equation numbers, undistorted image and readable
   chart/captions inside margins, page 3.

## Findings and changes

The earlier six-page stage-9 stress PDF was also inspected. It was not a clean
visual specimen: test markers, cover/TOC order and wide objects in a two-column
section are consequences of cumulative test operations. Its export must not
be reported as a visual PASS.

Three production issues exposed by that inspection were fixed:

- Footnote anchoring now uses native Word search positions rather than indexes
  into flattened text, which diverge after fields such as a TOC.
- LaTeX scripts are grouped and separated from adjacent tokens. Native OMath
  XML verifies three distinct superscripts in `E=mc^2+p^2c^2`; parentheses alone
  did not prevent Word from consuming the next base into a superscript.
- Numbered-equation tables respect text-column width, not just page margins.

The dedicated COM fixture explicitly restores Normal formatting, including
the trailing blank paragraph, after code. This removes inherited shading from
later body/object blocks; it is a fixture correction, not a claim that arbitrary
native Word insertion stops inheriting paragraph formatting.

## Limits and follow-up

Static validation passed all 12 checks, including compilation and the 69-tool
contract. Transport authentication, body limits and slow-header recovery passed.
The stage 0-9 fixture `WordLive-QA-20260910-030335.docx` ultimately completed
all automated cases, including save/reopen invariants and PDF export. Stages
0-3 used temporary error-message instrumentation after a bridge restart;
stages 4-9 used the restored release binary (identical functional code).
This is not two uninterrupted clean runs and does not close the public gate.

- One visual-fixture attempt failed header/footer unlink verification; two
  live runs also returned HRESULT 0x800A11FD for page numbering. The failed
  mutations were not replayed automatically. Five independent mixed-section
  numbering fixtures initially passed, but a repeated full fixture reproduced
  the failure at the primary-footer `LinkToPrevious = false` assignment.
  Word had not applied that assignment, and the same idempotent assignment later
  succeeded on the unchanged QA document. The fix paginates before header/footer
  edits, avoids inactive variants and retries only this property after verifying
  its state. It passed 20 focused mixed-section/TOC iterations and two complete
  live QA 0–9 runs.
- This specimen does not visually certify comments/revision balloons, every
  equation syntax, oversized media in narrow columns, or every Word/printer.
- Poppler reported missing display-font fallbacks for Symbol/ArialUnicode;
  no missing glyphs were visible in the inspected pages.
- Clean-machine, signing, antivirus, supported-runtime and marketplace gates
  remain tracked in `PUBLIC-RELEASE-CHECKLIST.md`.
