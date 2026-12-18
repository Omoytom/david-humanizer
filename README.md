# humanizer

Rewrites long-form writing so it sounds like you, not like a model, corrects grammar and
expression errors along the way, and saves the result as a Word document.

- **Reads:** `.docx`, `.pdf`, `.txt`, `.md`
- **Writes:** `.docx` (and optionally `.md`)

## Project layout

```
humanizer/
├── humanizer.py       # the tool
├── run.bat / run.sh   # start it (double-click run.bat on Windows)
├── setup.bat / setup.sh  # one-time setup
├── requirements.txt   # Python dependencies
├── .env.example       # copy to .env and add your API key
├── .gitignore
├── samples/           # YOUR OWN writing, used to learn your voice
├── drafts/            # documents you want humanized
└── output/            # humanized Word files appear here
```

## Setup (once)

Needs Python 3.9+ (python.org; on Windows tick "Add Python to PATH") and an Anthropic API key
from console.anthropic.com.

- **Windows:** double-click `setup.bat`
- **macOS / Linux:** `bash setup.sh`

Then open `.env` (Notepad is fine) and paste in your key.

## Using it

### 1. Add your documents ("uploading")

Everything runs on your computer, so "uploading" just means putting files in the right folder:

- Copy 3,000+ words of **your own writing** into `samples/`. Word, PDF or text, any mix.
- Copy the documents you want humanized into `drafts/`.

### 2. Run it

- **Windows:** double-click `run.bat`
- **macOS / Linux:** `./run.sh`

You get a menu:

```
  1. Humanize a document  ->  Word (.docx)
  2. Correct grammar only, keep my wording  ->  Word (.docx)
  3. Build / rebuild my voice profile from samples/
  4. Check a document for AI tells (free)
  5. Open the output folder
  6. Quit
```

Choose **3** first (once) to learn your voice. Then choose **1**, pick a file by number (or drag
any file from anywhere into the terminal window and press Enter), then choose how much it should
change (see below). Your Word file is saved as `output/<name>_humanized.docx`, and it offers to open
it for you. At the end it tells you roughly what percentage of the wording changed.

### How much it changes

| Depth | What it does |
|---|---|
| **light** | Fixes AI patterns and errors only. Sentences that already read well stay as they are. |
| **medium** (default) | Rewords most sentences, making the same points in the same order. |
| **strong** | Rewrites each paragraph afresh in your voice, keeping every fact, quotation, heading and the order of sections. |

The menu asks each time; press Enter for the default. To change the default, set
`HUMANIZER_STRENGTH=light`, `medium` or `strong` in `.env`. On the command line use `--strength`.

Option **2** doesn't rewrite anything: it fixes grammar, spelling, punctuation and unclear
expressions with the smallest possible changes, and saves `output/<name>_corrected.docx`.

**Shortcut:** on Windows, drag a document straight onto `run.bat` to humanize it in one step.

### Command line, if you prefer

```bash
python humanizer.py profile                      # learn your voice from samples/
python humanizer.py rewrite drafts/essay.docx    # -> output/essay_humanized.docx
python humanizer.py rewrite drafts/essay.docx --strength light   # smallest changes
python humanizer.py drafts/essay.docx --strength strong          # quick form, no command needed
python humanizer.py rewrite essay.pdf --format both -o out/essay   # .docx and .md
python humanizer.py proofread drafts/essay.docx  # grammar only -> output/essay_corrected.docx
python humanizer.py check drafts/essay.docx      # free AI-tell check
```

Options for `rewrite`: `--strength light|medium|strong` (default from `HUMANIZER_STRENGTH`, else
medium), `--format docx|md|both`, `--chunk-words 700`, `--passes 2` (0 = no revise rounds),
`--no-proofread` (skip the final grammar pass).

## Voice, not mistakes

Your samples are used to learn your *voice*, never your errors:

- The style guide only describes deliberate, correct habits. Mistakes it finds are listed separately
  under "Recurring errors to fix (never imitate)".
- The example paragraphs kept from your samples are proofread before they're saved, so the model
  never sees an error presented as "how you write".
- Every rewrite ends with a proofreading pass that fixes grammar, spelling, punctuation, tense,
  agreement, articles, prepositions, wrong words, run-ons and awkward or unclear expressions.
- Deliberate style is kept: contractions, starting with And/But, short fragments for emphasis,
  rhetorical questions, informal tone, humour, and correct regional words and idioms.
- Corrections follow British English by default. Change `HUMANIZER_ENGLISH` in `.env` to use another
  standard (e.g. `American English`). Rebuild your profile after changing it.

## How it works

- Your samples become `profile.json`: measured habits, a style guide written from your samples, and
  some of your real paragraphs (proofread) used as examples. You can edit the style guide in it by hand.
- Long pieces are split at paragraph and heading boundaries. Each chunk sees the outline and the end of
  the previous rewritten chunk, so voice and flow carry through.
- Each chunk is checked for stock AI words and phrases, em-dash overuse, uniform sentence length,
  lists of three and transition-led paragraphs, measured against *your* baseline, then revised.
  A **light** rewrite skips the sentence-length checks, because fixing them means restructuring sentences.
- If your original uses curly quotes and apostrophes (“ ” ‘ ’), straight ones in the output are
  converted to match. Code blocks and inline code are left alone.
- Words from the AI-tell list that you genuinely use in your samples are allowed.
- Headings, bullet and numbered lists, bold and italic carry through from Word input to Word output.
- If a number from your draft is missing from the rewrite, it warns you.

## Notes

- Word files give the best results. PDFs work, but text pulled from a PDF can lose formatting, and
  scanned PDFs (images of pages) have no text to read.
- Old `.doc` files: open in Word and Save As `.docx` first.
- Tables in a Word draft are kept as plain text lines, not rebuilt as tables.
- Read the output once and fix one or two things by hand: that's what makes it yours.
- Add your own pet hates to `TELL_WORDS` / `TELL_PHRASES` near the top of `humanizer.py`.
