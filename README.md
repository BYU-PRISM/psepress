# PSE Press author tools

**[PSE Press on GitHub Pages](https://byu-prism.github.io/psepress/)** is the preferred site for downloading LaTeX templates and converting manuscripts to Word. Conversion runs in your browser, so your manuscript stays on your device.

If the site is unavailable or conversion fails in your browser, use the **[Streamlit backup](https://psepress.streamlit.app/)**. It uses the same templates and converter, but uploads your project ZIP to the server for processing.

## Authors

1. Select a conference and download the LaTeX ZIP. Edit `main.tex` locally or on Overleaf.
2. Compile with XeLaTeX, Biber, XeLaTeX and XeLaTeX. Review the PDF.
3. Select the same conference and convert the project ZIP. Include all .tex files, the bibliography and figures with their original folders.
4. Review the Word file, including equations, table placement and page breaks.
5. Submit the final .docx file to the conference system.

The converter parses PSE Press LaTeX source directly. It supports projects up to 256 MB after extraction. For EPS figures include a PNG or JPEG with the same base name.

## Maintainers

The public interface uses one selection for the template download and Word conversion. The selected DOCX supplies the first-page header, styles and layout. Do not regenerate approved Word headers by substituting text.

| Conference | Catalog key | Approved Word template |
| --- | --- | --- |
| ESCAPE 37 | `escape-37-2027` | [Full paper](https://psecommunity.org/wp-content/uploads/2026/07/ESCAPE-2027-Full-Paper.docx) stored as `template.docx` |
| PSE 2027 | `pse-2027` | [Peer-reviewed paper](https://psecommunity.org/wp-content/uploads/2026/07/PSE-2027-Peer-Reviewed-Paper.docx) |
| FOCAPO-CPC 2027 | `focapo-cpc-2027` | [Peer-reviewed paper](https://psecommunity.org/wp-content/uploads/2026/02/FOCAPO-CPC-2027-Peer-Reviewed-Paper.docx) |
| 1st EFCE AI for PSE | `efce-ai-pse-2027` | [Full paper](https://psecommunity.org/wp-content/uploads/2026/11/EFCE-AI-PSE-2027-Full-Paper.docx) |

- Edit [conferences.json](conferences.json) to change the list and file mapping. The three additional files are in `Word_templates/`. The ESCAPE file matches the publisher's full-paper template.
- Edit [PSEkeywords.txt](PSEkeywords.txt) once. Downloads are built from this file and the editable sources in `latex_template/`. Keep generated archives out of version control. Rebuild the static site after edits.
- Before adding a different article layout, check the required styles, section properties, sample figure and copyright paragraphs, and floating text box in `DocxTemplateConverter._load_templates`. Abstract-only or journal layouts may need a separate converter.
- Keep the Streamlit entry point at `app.py`. The static site runs locally in the browser and can be hosted on Apache. See the [deployment and testing guide](web/README.md).

## Run Streamlit locally

Use a dedicated virtual environment.

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python -m streamlit run app.py
```

## Offline tools

The default is ESCAPE 37. The offline tools additionally accept `--conference latex` for the source header or `--conference custom` for custom header text. Use `--template` to override the mapped DOCX. The custom generation helpers remain in `conference_templates.py` for maintainers.

## Direct conversion

```powershell
python .\latex_to_word.py --input .\latex_template\main.tex --output .\main-from-latex.docx --conference pse-2027
```

For custom header text:

```powershell
python .\latex_to_word.py --input .\latex_template\main.tex --output .\main-from-latex.docx --conference custom --conference-name "Example Conference 2028" --conference-location "Denver, Colorado, USA, 3-6 May 2028"
```

## Offline batch conversion

Batch tools use the same converter and conference mapping as the web app.

Python entry point:

```powershell
python .\batch_convert_archives.py --input-dir .\submissions\input --output-dir .\submissions\output --conference escape-37-2027
```

Windows PowerShell wrapper:

```powershell
powershell -ExecutionPolicy Bypass -File .\convert_submissions.ps1 -InputDir .\submissions\input -OutputDir .\submissions\output -Conference escape-37-2027
```

Linux bash wrapper:

```bash
./convert_submissions.sh ./submissions/input ./submissions/output --conference escape-37-2027
```

The batch run writes one `.docx` per input archive and a `conversion-report.csv` summary in the output folder.

## Conversion fidelity and wide tables

Use `table` for a column and `table*` for page width. The latter produces an editable 17 cm Word table and a separate 9 pt `PSE_TableCaption` paragraph inside a 17.5 cm floating box anchored to the top left of the margins. The table adds no section breaks. Word keeps the template's title-to-body section change. A floating box must fit on one page. Split tall tables and review the exported PDF for placement, especially when several floats share a page.

Body paragraphs use the Word style ID `PSEText`, displayed as `PSE_Text`. The caption inherits its 9 pt size from this style. `footnotesize` affects only the table cells. Merged cells and `addlinespace` are supported. Column widths are estimated from text. Rotated labels appear horizontally in Word.

Simple preamble `newcommand`/`renewcommand` definitions with zero to nine required
braced arguments are expanded. Optional arguments, TeX conditionals, and general
TeX execution are not supported. The converter preserves inline mathematics and
following prose, numeric `ref` versus typed `autoref`, and common bibliography
metadata including proceedings, eprints, Unicode accents, and `others` author lists.

The bundled Inter family has regular, italic, medium, and bold faces. The LaTeX
style uses a synthetic slant of Inter Bold for bold italic text, avoiding the
previous silent upright substitution. Install the four Inter TTF files from
`latex_template/fonts` in macOS Font Book (My Fonts), then restart Word. Collections
are organizational and do not affect availability in Word.

Run converter regression tests from this directory:

```sh
python -m unittest -v
```

### Bibliography wrapping and pagination

DOI wrapping is deterministic and requires no LLM or network service. The
converter adds discretionary zero-width break opportunities after DOI punctuation.
Word uses these only when a URL reaches the line boundary; DOIs that fit remain
on one line. Full visible URLs and hyperlink destinations are preserved, with no
forced line breaks, abbreviations, or font shrinking. Copied display text may
contain the invisible U+200B characters; the hyperlink target remains the original
URL. Very long identifier components can still require a fallback break by Word.

The copyright notice stays together with its license logo. Final page
counts remain dependent on the word processor and installed fonts; export from
Microsoft Word to verify final pagination..
