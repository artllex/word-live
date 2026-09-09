# Pictures, charts and captions

## Existing visuals

`word_list_visuals` returns pictures and native Office charts in document order. Use its `visual` index and `start` position immediately before `word_update_visual`, `word_delete_visual`, `word_get_chart` or `word_update_chart`. Floating pictures are included through their anchor positions.

`word_update_visual` can resize, crop, rotate, align, change wrapping, set title or alternative text, and replace a picture from another local path or public HTTPS URL. Replacing a picture preserves its existing size and metadata unless the request supplies new values. Use `wrap: inline` for stable academic layouts unless the user or template requires floating placement.

## Internet images

`word_insert_image` embeds the downloaded file; it does not leave a live external link. The bridge accepts only public HTTPS URLs, follows at most five validated redirects, rejects credentials in URLs and local/private/reserved IP addresses, limits downloads to 25 MB, and accepts JPEG, PNG, GIF, BMP and TIFF responses.

When choosing an internet image for the user, prefer an authoritative or clearly licensed source. Preserve the source URL and add a `sourceText` caption line when attribution is required. Do not imply that technical ability to download an image grants copyright permission.

## Native charts

Use `word_insert_chart` for charts that should stay editable. Provide the same number of values in every series as there are categories. Supported types are clustered/stacked columns, clustered/stacked bars, lines, lines with markers, pie, doughnut, area and scatter. Series may have explicit `#RRGGBB` colours.

Call `word_get_chart` before changing an existing chart. With `word_update_chart`, pass both `categories` and `series` when replacing data. Type, title, legend, legend position, axis titles and dimensions may be changed independently. Pie and doughnut charts do not expose ordinary category/value axes, so omit axis titles for them.

## Academic captions

Use native captions rather than manually typed numbers:

- pictures default to label `Rysunek`, centred below the object;
- charts default to `Wykres`, centred below;
- tables default to `Tabela`, centred above;
- the default caption font is Times New Roman 10 pt with single spacing;
- `sourceText` creates a separate source line using the same academic block formatting;
- object and caption paragraphs are kept together when Word pagination permits.

These are common Polish defaults, not universal institutional rules. Override label, position, font, size and alignment when the user supplies faculty guidelines.

`includeChapterNumber` requires correctly numbered Word heading styles. Set `chapterHeadingLevel` to the heading level that starts a chapter and choose the requested separator. Word stores these as caption-label settings, so later captions with that label follow the same native convention.

Use `word_list_captions` to inspect native caption fields and `word_list_tables_of_figures` before creating or updating an automatic list. Insert one automatic list per label with `word_insert_table_of_figures`, and call `word_update_tables_of_figures` after caption, layout or pagination changes. Use `word_insert_caption_cross_reference` to insert an updating hyperlink with the entire caption, label and number, caption text, or page number.
