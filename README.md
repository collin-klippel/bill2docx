# bill2docx

Turns a New York State bill PDF into a clean, editable Word file.

## Setup

```sh
brew install poppler      # provides pdftotext
npm install               # installs the docx package
```

## Usage

```sh
node bill2docx.mjs pdf/S1169B.pdf -o docx/S1169-B.docx
```

Options:

| Flag | Meaning |
|---|---|
| `-o, --out FILE` | Output path (default: PDF name + `.docx`) |
| `--no-page-markers` | Leave out the gray `[p. N]` markers for official page breaks |
| `--font NAME` | Body font (default Times New Roman) |
| `--dump FILE` | Write the parsed paragraphs as JSON, for debugging |

## What it does

1. **Extract.** Runs `pdftotext -layout`, which keeps LBDC's line numbers and indentation.
2. **Parse.**
   - Drops the line numbers and the `S. 1169--B 2` page headers.
   - Starts a new paragraph wherever the PDF indents a first line.
   - Treats centered lines as headings and table-of-contents lines.
   - Rejoins words that were hyphenated at line ends. To decide between `inter-nal` → `internal` and `non-profit` → `non-profit`, it checks how the same word is spelled elsewhere in the bill.
   - Splits the front matter (title block, sponsors, AN ACT, enacting clause) from the footer (EXPLANATION, LBD number).
3. **Render.** Builds a US Letter .docx:
   - Subdivisions get a first-line indent. Paragraphs (a), (i), (A) and (I) are indented one to four steps.
   - Section numbers are bold, and so are catchlines like "§ 105. Definitions."

## Limits

- **Built and tested on S1169-B.** Other bills from LBDC use the same layout, so they should work, but check the first run on any new bill.
- **Underlining is lost.** `pdftotext` drops formatting, so in bills that amend existing law, the underscored new matter comes through as plain text. Bracketed deletions do survive, because the brackets are actual characters.
- **Very long bills,** such as budget bills with PARTs and long tables, may need more heading rules.
