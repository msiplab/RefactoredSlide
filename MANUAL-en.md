# RefactoredSlide User Manual

For app version 1.0.0 (2026-12-06). Formerly ReconstructedSlide (up to 0.15.6)

RefactoredSlide is a MATLAB app that turns PDF slides and beamer TeX into **slides you can edit in PowerPoint (.pptx)**. Backgrounds, figures and equations become pictures that look exactly like the original; titles, body text and bullet lists become text you can edit in PowerPoint.

This document explains how to use the app, step by step. The same content is available as a PDF, `refactoredslide-manual-en.pdf` (in the top folder of the distributed forms such as the toolbox; if you got the app from GitHub, build it from `docs/manual/refactoredslide-manual-en.tex` with `latexmk`). The Japanese version is `MANUAL.md` / `refactoredslide-manual.pdf`. A short introduction is in `README.md`, and the change history in `CHANGELOG.md`. RefactoredSlide shares the common component SlideCore with its sister apps VoicedSlide (makes narrated videos) and AnimatedSlide (presents together with a character). It was developed with MATLAB Agentic Toolkit and Claude Code.

**New users — tutorial**: "Introduction to RefactoredSlide" explains how to use the app in 22 slides. It is written in TeX with the same look as our lab's slide template, and the PowerPoint file converted from that TeX with this app is distributed with it (`refactoredslide-tutorial-en.pdf` and `.pptx` in the top folder of the distributed forms such as the toolbox, and the narrated video `Introduction to RefactoredSlide.mp4`; the Japanese version has no `-en`; they are included only when the distributor has built them). The source TeX is in `docs/tutorial/`; choose it in the app to try the conversion (the GitHub repository contains only this TeX).

## Contents

1. [What it does](#1-what-it-does)
2. [Requirements](#2-requirements)
3. [Installation and setup](#3-installation-and-setup)
4. [The window](#4-the-window)
5. [Basic workflow](#5-basic-workflow)
6. [Converting from TeX (beamer)](#6-converting-from-tex-beamer)
7. [Converting from PDF](#7-converting-from-pdf)
8. [Overlays and animations](#8-overlays-and-animations)
9. [Equations](#9-equations)
10. [Fitting against the original PDF](#10-fitting-against-the-original-pdf)
11. [OCR of PDFs without text](#11-ocr-of-pdfs-without-text)
12. [Speaker notes (narration)](#12-speaker-notes-narration)
13. [Available features](#13-available-features)
14. [Converting without the window](#14-converting-without-the-window)
15. [Limitations](#15-limitations)
16. [Troubleshooting](#16-troubleshooting)
17. [Privacy and licenses](#17-privacy-and-licenses)

---

## 1. What it does

| Input | Background | Text | Figures | Bullet lists |
|---|---|---|---|---|
| beamer `.tex` | The theme's design itself (bars, title boxes, title-page boxes, logos, footer bar) | Titles and body as editable text (font, size, color, bold and line spacing are carried over) | TikZ figures and images as movable pictures | PowerPoint bullets (bullet color = beamer item color) |
| PDF | A picture of the page with the text removed (shapes and images stay) | Editable text grouped into lines and paragraphs | Part of the background | Markers at the start of lines (• ▶ - 1. (1) and beamer balls) are detected and turned into PowerPoint bullets |

It also does the following.

- **Overlays become animations**: consecutive pages with the same page number (beamer `\pause` etc.) are merged into one slide with click animations such as "Appear" and "Disappear" ([Chapter 8](#8-overlays-and-animations)).
- **Equations become pictures**: equations are pictures identical to the original, tagged so they can be edited with IguanaTeX (a PowerPoint add-in). They are not converted to PowerPoint equations ([Chapter 9](#9-equations)).
- **Fitting against the original PDF**: the result rendered by PowerPoint is compared with the original PDF, and text positions, letter spacing, line spacing and line breaks are corrected (when PowerPoint on Windows is available; [Chapter 10](#10-fitting-against-the-original-pdf)).
- **OCR**: PDFs whose text cannot be extracted (scans, text converted to outlines) are read and turned into text ([Chapter 11](#11-ocr-of-pdfs-without-text)).
- **Speaker notes**: narration written with `s2vnarration.sty` goes into the speaker notes ([Chapter 12](#12-speaker-notes-narration)).

The slide size is the same as the original page. Your tex file is never modified.

## 2. Requirements

| Item | Used for | Without it |
|---|---|---|
| MATLAB (tested with R2026b) | The app itself | No standalone app is published (Section 3.2) |
| The common component SlideCore (0.19.0 or later) | Typesetting TeX, narration, display language and colors | The app cannot start. Bundled in the toolbox (Section 3.1) |
| Python 3.10 or later | Writing PowerPoint (python-pptx, pdfplumber, pypdf) | Cannot convert. Install with [Set up Python] |
| Poppler (`pdfinfo`, `pdftoppm`, `pdftotext`, `pdfdetach`) | Reading PDFs and rendering them as pictures | Included in TeX Live, so TeX Live is enough |
| TeX Live (`latexmk`, LuaLaTeX) and beamer | Converting from TeX | Only PDF conversion is possible |
| PowerPoint (Windows) | Fitting against the original PDF | Exports without fitting |
| Computer Vision Toolbox | OCR of pages without text | Those pages stay pictures |
| Computer Vision Toolbox Model for Text Detection (add-on) | Finding text regions before OCR | Reads the whole page (white text on colored bars etc. is harder to read) |
| Image Processing Toolbox | Separating text by colored panels | Panels are not used to separate text |
| Python 3.10 to 3.12 (for math OCR) | Reading equation pictures with pix2tex | Equations without known TeX source are pictures only |

You can check what is available on this PC with the [Available features] button ([Chapter 13](#13-available-features)).

## 3. Installation and setup

### 3.1 If you have MATLAB

There are two ways.

**A. Toolbox (the easy way)**

1. Download `RefactoredSlide-<version>.mltbx` from <https://github.com/msiplab/RefactoredSlide/releases>.
2. Double-click it to install. The common component SlideCore is bundled, so there is nothing else to install.
3. Type `RefactoredSlideApp` in the MATLAB Command Window.

To update, double-click the new `.mltbx` (it replaces the previous version). To remove it, use [Add-Ons] → [Manage Add-Ons] in MATLAB.

**B. Get it from GitHub (for developers, or to use the latest main)**

Put the app and SlideCore side by side in the same parent folder.

```bash
git clone https://github.com/msiplab/SlideCore.git
git clone https://github.com/msiplab/RefactoredSlide.git
```

Without git, download both with [Code] → [Download ZIP] on GitHub, extract them, and rename the folders to `SlideCore` and `RefactoredSlide` (remove the trailing `-main`).

Then in MATLAB:

```matlab
cd RefactoredSlide
rcsSetup              % add RefactoredSlide and SlideCore to the path (once per MATLAB session)
RefactoredSlideApp    % open the window
```

`RefactoredSlideApp` calls `rcsSetup` itself, so typing just `RefactoredSlideApp` in this folder also works. `rcsSetup` looks for SlideCore in this order: `SlideCore` inside this folder (bundled in the distributed forms) → the sibling folder `../SlideCore` → the location in the environment variable `SLIDECORE_ROOT`. SlideCore 0.19.0 or later is required (an error tells you if it is older). To update, run `git pull` in both folders.

### 3.2 If you do not have MATLAB

No standalone app (the form that runs on the free MATLAB Runtime) is published. Someone with MATLAB Compiler builds it and hands it to people without MATLAB, for example in the same lab or department. If a distributor has put one in a shared folder, see Section 3.3 as well.

**Building the standalone app yourself**

You need three things.

- MATLAB with MATLAB Compiler (`buildApp` stops with an error without it). To use OCR and similar features in the standalone app, install those toolboxes too ([Chapter 2](#2-requirements)).
- This repository and SlideCore side by side (way B in Section 3.1).
- A PC running the target OS. MATLAB Compiler builds only for the OS it runs on (build the Windows version on Windows and the Linux version on Linux).

```matlab
cd RefactoredSlide
addpath tools
buildApp                         % builds into dist/app-win64/ (Linux: dist/app-glnxa64/); takes several minutes
buildApp("", Installer=false)    % only the executable, in the same place (for trying; faster)
```

| Output | Contents |
|---|---|
| `installer/` | The installer `RefactoredSlideInstaller`. The receiver installs with this (it downloads the free MATLAB Runtime) |
| `app/` | The executable `RefactoredSlide.exe` (on Linux, `RefactoredSlide` and `run_RefactoredSlide.sh`) |
| Files beside them | `はじめに.txt` (read-me), `samples/` (beamer samples), `README.md`, `MANUAL.md`, `MANUAL-en.md`, `docs/` (manual screenshots and the tutorial TeX), `LICENSE` |

- SlideCore and the `LICENSE` files of this app and of SlideCore are bundled inside the app.
- The manual and tutorial PDFs are not in git, so they are placed beside the app only if you typeset them first (run `latexmk` in `docs/manual` and `docs/tutorial`). The tutorial `.pptx` and videos are also included only if you have made them.
- The shared-folder name and link written in `はじめに.txt` come from an add-on's `settings.json` (`toolsFolder`, `shareLink`; see `ADDONS.md` in SlideCore). Without an add-on, the placeholder name `slidetools` and "ask the person who distributed it for the location" are written.
- When you hand the app to others, follow the terms of the MATLAB license used for the build (some licenses, such as academic ones, restrict the purpose or who may receive it). The app itself is under this app's license (MIT; [Chapter 17](#17-privacy-and-licenses)). External tools such as Python and TeX Live are not bundled.

**Using the standalone app (for the receiver)**

1. Get the whole output folder (`app-win64` and so on).
2. Run `RefactoredSlideInstaller` in `installer/`. An internet connection is required. The free MATLAB Runtime (several GB) is downloaded, so the first installation takes a while. On Windows, a warning for an app without a code signature may appear; proceed with [More info] → [Run anyway]. If User Account Control asks "Do you want to allow this app from an unknown publisher to make changes to your device?", press [Yes].
3. On Windows, start RefactoredSlide from the Start menu. Starting takes a little while until the MATLAB Runtime is up (on Windows a splash screen is shown).

- On a PC that already has the MATLAB Runtime of the same release as the build, you can run the executable in `app/` directly. On Linux, use `./run_RefactoredSlide.sh <MATLAB Runtime folder>`.
- Giving a PDF or TeX file, as in `RefactoredSlide.exe lecture.tex`, opens the app with that file selected.
- External tools must be installed on that PC, as with the MATLAB version: Python 3.10 or later (press [Set up Python] the first time), TeX Live to convert from TeX, and PowerPoint (Windows) for fitting.
- What it cannot do: converting from MATLAB commands ([Chapter 14](#14-converting-without-the-window)) is for the MATLAB version only. The Text Detection add-on may not work even when installed (check with [Try OCR now], [Chapter 13](#13-available-features)).
- To update, run the installer of the new version.

### 3.3 If a distributor has prepared a shared folder

A distributor (such as your lab) may have put the following forms in a MATLAB Drive shared folder. There is no public shared folder; ask the person who distributes it where it is.

| Form | For | How to install |
|---|---|---|
| Shared folder `refactoredslide` (MATLAB Drive) | People with MATLAB | Copy it to your own MATLAB Drive, then in that folder run `rcsSetup` → `RefactoredSlideApp` |
| Toolbox `RefactoredSlide-<version>.mltbx` | People with MATLAB | Double-click to install, then run `RefactoredSlideApp` (same as A) |
| Standalone app (Windows / Linux) | People without MATLAB | RefactoredSlideInstaller in `installer/` (the free MATLAB Runtime is downloaded too) |

The toolbox and the standalone apps are in the MATLAB Drive shared folder prepared by whoever distributes the app (called **`slidetools`** in this manual; view only), and the folder form is in the shared folder **`refactoredslide`** (view only). Shared folders are overwritten by the next update, so copy them to your own Drive before use. SlideCore is bundled in every form.

### 3.4 Setting up Python (first time)

Press [Set up Python] to create a Python environment for writing PowerPoint and install python-pptx, pdfplumber and pypdf (needs the internet; about a minute). Python 3.10 or later is required (install it from python.org).

Location of the environment: `%LOCALAPPDATA%\reconstructedslide\python` on Windows, `~/.local/share/reconstructedslide/python` elsewhere. You can also point to a python directly with the environment variable `RECONSTRUCTEDSLIDE_PYTHON`.

### 3.5 Setting up math OCR (only if you use it)

Press [Set up math OCR] to install pix2tex and PyTorch into a separate environment and download the recognition model (weights) (several GB, several minutes). Python 3.10 to 3.12 is required. On Windows ARM PCs (Snapdragon etc.), an x64 Python is chosen because all the packages are available for it.

Location of the environment: `%LOCALAPPDATA%\reconstructedslide\python-math` on Windows, `~/.local/share/reconstructedslide/python-math` elsewhere. You can also point to a python directly with the environment variable `RECONSTRUCTEDSLIDE_MATHPY`.

## 4. The window

![The RefactoredSlide window](docs/manual/figures/app-en.png)

| Control | Description |
|---|---|
| 🌐 日本語 / English (top right) | Display language. The app reopens when you choose. Shared with VoicedSlide and AnimatedSlide |
| ◐ (top right) | Brightness (Match OS / MATLAB / Light / Dark). Remembered for next time |
| Input (PDF / TeX) | The PDF or `.tex` to convert. Choose with [Choose...] |
| Output (.pptx) | Where to write. Choosing an input sets a `.pptx` with the same name in the same folder |
| Python packages | Whether they are ready. If not, [Set up Python] |
| Merge pages with the same page number... | Turn overlays into animations (on by default; [Chapter 8](#8-overlays-and-animations)) |
| Rebuild tables (tabular) as PowerPoint tables | Tables become PowerPoint tables (on by default; TeX input) |
| Rebuild frames around text ... as shapes | Block boxes and colored bands become PowerPoint shapes (on by default; TeX input) |
| Remove pointer marks ... from the notes | Pointer marks in the notes (`[*word]` → word) and `@` lines are removed, leaving plain sentences (for handouts; off by default = notes can be read back into VoicedSlide/AnimatedSlide) |
| Render with PowerPoint, compare with the original PDF... | Fitting (on by default on Windows with PowerPoint; [Chapter 10](#10-fitting-against-the-original-pdf)) |
| Read PDF pages without text... with OCR | OCR (on by default with Computer Vision Toolbox). Choose the language on the right (Japanese (and Latin) / English) |
| Read math pictures without known TeX source with pix2tex... | Math OCR (on by default once set up). If not, [Set up math OCR] |
| ▶ Export to PowerPoint | Starts the conversion |
| Open in PowerPoint | Opens the exported `.pptx` |
| Add-ons… | Add or remove add-ons (folders bundling TeX themes and more; [Chapter 6](#6-converting-from-tex-beamer)) |
| Signature… | The setting for signing exported .pptx files, and the signing key (“Signing the output” in [Chapter 5](#5-basic-workflow)) |
| Available features | List of features available on this PC ([Chapter 13](#13-available-features)) |
| Quit | Closes the window |
| Bottom pane | Progress and messages (log) |

Checkboxes for unavailable features are grayed out; hover over them to see why.

## 5. Basic workflow

1. The first time, press [Set up Python].
2. Choose a PDF or `.tex` with [Choose...].
3. Change the checkboxes if needed (the defaults are usually fine).
4. Press [▶ Export to PowerPoint]. A progress bar appears (see the table below). The AnimatedSlide tutorial tex (28 slides) takes 3 to 4 minutes (including fitting); a PDF without fitting takes about 30 seconds.

   | Message | How it advances |
   |---|---|
   | Typesetting the TeX (3 passes in parallel) | No percentage; a moving bar (the 3 passes finish at about the same time) |
   | Looking for pages without text / Running OCR | Per page |
   | Finding colored panels | Per page |
   | Building slides (page n / m) | Per page |
   | Reading equation images with pix2tex | Once for all |
   | Fitting against the original PDF (round n / 5) | Per round |

   Pressing [Cancel] on the bar stops at the next break (a page or a fitting round). The 3 typesetting passes are always finished first. If you stop during fitting, the `.pptx` is left as of the previous round (if you stop earlier, nothing is written). A PowerPoint that RefactoredSlide started for fitting is closed.
5. Check the messages in the bottom pane (remaining differences after fitting, number of OCR and math OCR results, etc.).
6. Check the result with [Open in PowerPoint] and edit it in PowerPoint.

### Signing the output (against impersonation)

If you sign the files you export, recipients can check that a file was produced by the holder of your key and has not been altered. The setting and the key are shared by VoicedSlide, AnimatedSlide and RefactoredSlide.

1. Press [Signature…] at the bottom of the window.
2. Enter your name in [Name for the new key] and press [Create a key…] (only once). With [Wrap with a passphrase] on, the private key file is encrypted with a passphrase.
3. Publish the **key fingerprint** shown in the window (eight groups, `XXXX-XXXX-…`) at an official place such as your own site.
4. Tick [Sign exported files]. From then on a signature file (`<file name>.slcsig`) is created next to each exported `.pptx`. Distribute the two together.
5. With [Export the public key and the verification page…], take out the verification page (`slc-sign.html`) and distribute it too, or put it on your site.

Recipients open `slc-sign.html` in a browser and drop the file and its `.slcsig`. The files are only read on that computer; nothing is sent anywhere. The page shows whether the file was altered and the fingerprint of the signing key. If that fingerprint equals the one the author publishes at an official place, the file comes from the author.

- Never give the private key (`…_sign_private.json`) to anyone. It is kept in `%LOCALAPPDATA%\slc\keys` on Windows and `~/.local/share/slc/keys` on Linux and macOS. Keep a backup in a safe place.
- The name in a signature is whatever the signer wrote. Identity is established by the key fingerprint, not by the name.
- This cannot stop unsigned fakes from circulating. State at an official place that your material is signed and that unsigned material is not yours.
- Files exported earlier can also be signed with [Sign files…] in the window.

## 6. Converting from TeX (beamer)

When you choose TeX, the same tex is typeset three times (normal, design only, decorations only). `reconstructedslide.sty` is loaded ahead with `latexmk -usepretex`, so your tex is not modified. If the tex folder has a `latexmkrc`, its settings are used; otherwise LuaLaTeX is used.

- **Background**: a picture of the theme design alone (bars, title boxes, logos, footer bar).
- **Text**: titles and body as editable text. Fonts are replaced with PowerPoint fonts by a mapping table (BIZ UDGothic, Arial, Courier New, etc.). Lines wrapped by TeX are joined (PowerPoint rewraps them when you edit); lines ended early by `\\` etc. and monospaced lines (code) keep their line breaks.
- **Bullet lists**: one list is one text box (one paragraph per item, nesting as lower levels, numbering continues).
- **Figures**: TikZ figures and images as movable pictures.
- **Blocks** (`block`, `exampleblock`, `alertblock`): the box becomes a transparent picture under the text so it looks the same.
- **Tables** (`tabular`): rebuilt as PowerPoint tables (characters that start at the same x in many rows mark the column starts; cell text keeps its original position; rules stay in the original image). Tables with fewer than two detected column starts are placed as one text box per column at the original positions, as is every table when [Rebuild tables (tabular) as PowerPoint tables] is off.
- **Frames around text** (block title and body boxes, `\colorbox` bands, outlines): rebuilt as PowerPoint shapes (color and rounded corners are copied; shadows stay as images). Off with [Rebuild frames around text ... as shapes].
- **Equations**: [Chapter 9](#9-equations).

**Add-ons**: put your lab's beamer theme or `.sty` files in an add-on (a folder with `slideaddon.json`), and they are on the TeX search path during typesetting, so you do not need to copy them into the tex folder. Add or remove add-ons with [Add-ons…]; the list is shared with VoicedSlide and AnimatedSlide. See `ADDONS.md` in SlideCore for how to make one.

## 7. Converting from PDF

With a PDF alone (made with PowerPoint, Keynote, Word etc., or a PDF without its TeX source), the background is a picture of the page with the text removed, and the PDF text is grouped into lines and paragraphs as editable text.

- **Bullet lists**: markers at the start of lines (characters such as • ▶ -, shapes such as beamer balls, numbers such as 1. (1)) are detected and turned into PowerPoint bullets. Shape markers are removed from the background (their color is kept).
- **Colored panels**: colored panels on the page (blocks, colored boxes, figures) are detected, and text is never joined into one line, or lines into one paragraph or list, across a panel (Image Processing Toolbox).
- **Invisible text**: invisible text left in the PDF (hidden by `\pause` etc.) is not turned into text.
- **Characters without names**: circled numbers (①②…) and symbols (✓ ★ etc.) from pifont's `\ding` become those characters. Other characters whose names are unknown are not turned into text and stay as pictures.
- **Lines starting with "(a)" or "(1)"**: treated as lines with a label; they start a new paragraph instead of being joined to the previous line.
- **Pages without text**: [Chapter 11](#11-ocr-of-pdfs-without-text).

## 8. Overlays and animations

Consecutive pages with the same page number (beamer `\pause`, `\item<2->`, `[<+->]`, `\only`, `\uncover`, etc.) are merged into one PowerPoint slide. The overlay pages are compared to find the changes, which become animations.

| Change | Animation |
|---|---|
| Text (bullet lists item by item) and figures that appear in a later step | "Appear" on click |
| Things that disappear midway (`\only`) | "Disappear" |
| Text that moves up or down between steps | "Motion path" |
| Text shown faintly (`\setbeamercovered{transparent}`) | Shown faintly with "Transparency", then made solid at its step |

PowerPoint's editing view shows the last step (the finished slide). Uncheck the option to get one slide per page.

## 9. Equations

Equations become **pictures identical to the original**. They are not converted to PowerPoint equations.

### 9.1 Finding equations

- **From TeX**: markers are written at the start and end of each equation during typesetting, so equations, including inline ones, are found precisely and all become pictures (the text before and after an inline equation becomes separate boxes at their original positions).
- **From PDF**: how math-like a line is is decided from the fonts (math fonts or not) and the characters (Greek letters, math symbols and single italic variables are math-like; Japanese text and English words of three or more letters are text-like). Vertically set equations such as matrices, fractions and large brackets, lines that are almost entirely math (display equations), and lines where small characters are stacked (small fractions such as `\tfrac12`) become pictures. Short formulas inside body text stay as text (with superscripts and subscripts).

### 9.2 Editing with IguanaTeX

Equation pictures are tagged for **IguanaTeX** (a PowerPoint add-in) with the TeX of the equation. Select the picture in PowerPoint and press IguanaTeX's [Edit LaTeX display] to edit and re-typeset the equation.

- **From TeX**: the source of each equation is found with SyncTeX and by matching characters. Your own commands (`\newcommand`) are loaded from the `.sty` files in the tex folder.
- **Equations without known TeX source** (PDF only, or when the source could not be found): read with math OCR (pix2tex). A comment saying the equation was read by pix2tex (in Japanese, "pix2tex で読んだ式") is added before it. Recognition errors occur (e.g. `a[n]` read as `a[m]`, matrices read as fractions), so check and fix them with IguanaTeX.

## 10. Fitting against the original PDF

On Windows with PowerPoint, the exported `.pptx` is rendered by PowerPoint and compared with the character positions in the original PDF, and each text box is corrected:

- Box position (left of the first line and its baseline)
- Letter spacing (per paragraph, to make up for differences in font widths in PowerPoint)
- Line spacing and space before paragraphs (line spacing as a multiple, because PowerPoint rounds fixed line spacing to 1 pt)
- Line breaks (paragraphs whose wrap positions or number of lines differ from the original get line breaks at the original line ends)
- Font size too, on pages read by OCR

It renders and corrects five times, and reports the remaining differences (slides with boxes whose number of lines or line breaks differ from the original) in the bottom pane. Equation pictures, figures and the background stay where they are. Fitting adds about a minute for the AnimatedSlide tutorial (28 slides).

During fitting, RefactoredSlide uses PowerPoint (the same PowerPoint for all five passes). A PowerPoint that was already open is not closed (PowerPoint is quit only if the app started it).

## 11. OCR of PDFs without text

When text cannot be extracted from a page, such as scanned material or PDFs exported with text converted to shapes (Keynote, Illustrator "create outlines", etc.), the page is read with OCR and turned into editable text, and the recognized characters are removed from the background picture (filled with the surrounding color).

- Language: Japanese (and Latin) / English (the drop-down on the right).
- With the Text Detection add-on, text regions are found first and read one by one (white text on colored bars etc. can also be read).
- The font is unknown, so the default font is used; the font size is taken from the height of the text region (fitting adjusts it).
- Low-confidence words and line-start markers stay as pictures. Fix recognition errors in PowerPoint. Equations are not recognized.

## 12. Speaker notes (narration)

If the tex (or its PDF) has narration written with `s2vnarration.sty` (shared with VoicedSlide and AnimatedSlide), the narration goes into the **speaker notes**. The notes are written so that the PowerPoint input of VoicedSlide and AnimatedSlide can read them back (`@` lines → Japanese → `@en` → English). Poppler's `pdfdetach` is used to extract the narration from a PDF (without it, the `.s2v` file next to the PDF is read).

## 13. Available features

![Available features](docs/manual/figures/features-en.png)

Press [Available features] to see a list of features available on this PC, and what is needed (and how to install it) for the others. Available rows have a light cool color (✓), unavailable rows a light warm color (✗). "Found" shows the location or version of the program that was found.

[Try OCR now] actually runs OCR and text-region detection on a small picture (a few tens of seconds the first time). In the standalone app, the Text Detection add-on may not work even when installed, so check it with this button.

The same table is available as a MATLAB command ([Chapter 14](#14-converting-without-the-window)).

## 14. Converting without the window

```matlab
rcsSetup                                          % set the path (the app calls it too)
r = rcs.convert("lecture.tex");                   % lecture.pptx next to the tex
r = rcs.convert("slides.pdf", Out="x.pptx");      % choose the output
r = rcs.convert("lecture.tex", Overlays=false);   % one slide per page, no merging
r = rcs.convert("lecture.tex", Fit=false);        % no fitting with PowerPoint
r = rcs.convert("scan.pdf", OcrModel="english");  % read pages without text in English (Ocr=false: do not read)
r = rcs.convert("slides.pdf", MathOcr=false);     % no math OCR
r = rcs.convert("lecture.tex", Progress=@disp);   % show progress
r = rcs.convert("lecture.tex", Bar=@(f, m) fprintf("%3.0f%% %s\n", 100 * f, m));   % overall fraction and current step
T = rcs.features()                                % features available on this PC
T = rcs.features(Try=true)                        % actually try OCR
```

| Argument | Default | Meaning |
|---|---|---|
| `Out` | `.pptx` with the same name as the input | Output file |
| `Overlays` | `true` | Merge overlay pages into one slide with animations |
| `Fit` | `true` if PowerPoint is available | Fit against the original PDF |
| `Ocr` | `true` if Computer Vision Toolbox is available | Read pages without text with OCR |
| `OcrModel` | `"japanese"` | OCR language (`"japanese"` / `"english"`) |
| `MathOcr` | `true` once set up | Read equations without known TeX source with pix2tex |
| `Tables` | `true` | Rebuild tables (`tabular`) as PowerPoint tables (TeX input; `false`: one text box per column) |
| `Shapes` | `true` | Rebuild frames around text as PowerPoint shapes (TeX input; `false`: they stay pictures) |
| `CleanNotes` | `false` | Remove pointer marks and `@` lines from the notes, leaving plain sentences |
| `Dpi` / `FigDpi` | 200 / 300 | Resolution of the background / of figure and equation pictures |
| `Progress` | none | Function `fn(message)` that receives messages (the bottom pane) |
| `Bar` | none | Function `fn(fraction, message)` for the progress bar; fraction is 0 to 1 (NaN while typesetting) |
| `Cancel` | none | Function `fn()` that returns whether to cancel; if true, `rcs:cancelled` is raised at the next break |
| `Keep` | `false` | Keep the working folder (for checking) |

The return value `r` has `out` (the `.pptx` written), `pages` (counts of text, figures and steps per slide), `msgs` (messages), `notes` (number of slides with notes) and `fit` (fitting results).

The table from `rcs.features` has four columns: `Feature`, `Ok` (available or not), `Needs` (requirements / how to install) and `Detail` (what was found).

## 15. Limitations

- Fonts are replaced with PowerPoint fonts, so without fitting the line breaks may shift slightly. Even with fitting, the position of each character within a line (glyph shapes and widths) is not identical to the original.
- Paragraphs where fitting inserted line breaks do not rewrap when you edit the text in PowerPoint. Fitting is only available on Windows with PowerPoint.
- With a PDF alone, formulas inside body text stay as text. Tables are not recognized.
- When converting from TeX, a line with an inline equation is split into separate boxes before and after the equation (editing the text in PowerPoint does not flow across them). Equations that span lines stay as text.
- IguanaTeX tags are added only to equations whose source was found reliably (with math OCR, equations without known source are tagged too, but with recognition errors).
- The 3D look of beamer item balls becomes PowerPoint's "●" (same color).
- Only vertical movement of text between steps is detected. With a PDF alone, shapes that change between steps are shown by overlaying pictures of the changed areas.
- OCR reads only pages without text (text inside images on pages that have text is not read).
- Creating PowerPoint charts from MATLAB `.fig` files is planned.

## 16. Troubleshooting

| Symptom | What to check |
|---|---|
| [▶ Export to PowerPoint] says the Python packages are not installed | Press [Set up Python]. If there is no Python 3.10 or later, install it from python.org |
| Typesetting stops after choosing TeX | Whether `latexmk` is available ("Convert from TeX (beamer)" in [Available features]). Check the typesetting log in the bottom pane. A tex with narration (`s2vnarration.sty`) needs LuaLaTeX |
| The fitting checkbox is grayed out | A PC without PowerPoint (including non-Windows). The slides are exported without fitting |
| After fitting: "boxes whose number of lines still differs from the original" | Look at the reported slides in PowerPoint and fix the line breaks by hand |
| The OCR checkbox is grayed out | Computer Vision Toolbox is missing. Install it with the Add-On Explorer |
| OCR misses text or text regions are off | Check with [Try OCR now] in [Available features] whether text-region detection works. Check that the OCR language matches the document |
| The math OCR checkbox is grayed out | Press [Set up math OCR] (needs Python 3.10 to 3.12) |
| An equation picture has the wrong TeX | Fix it with IguanaTeX's [Edit LaTeX display] (pix2tex recognition error) |
| Text in a block is joined with a caption of a figure beside it | Whether Image Processing Toolbox is available ("Separate text by colored panels" in [Available features]) |
| The window became English (Japanese) | Choose again with 🌐 at the top right (setting shared with VoicedSlide and AnimatedSlide) |
| "\" looks like "¥" in PowerPoint | This is how PowerPoint on Japanese Windows shows it (with any font). The file still contains "\", and copying gives "\" |

## 17. Privacy and licenses

- All conversion runs on this PC. Math OCR (pix2tex) also runs on this PC and never sends equation pictures elsewhere. The internet is used only when installing packages with [Set up Python] and [Set up math OCR].
- The code is MIT licensed (`LICENSE`). The lab logo (`resources/logomsiplab.png`) is not covered by the MIT license.
- Python packages used: python-pptx (MIT), pdfplumber (MIT; includes pdfminer.six (MIT) and pypdfium2 (Apache-2.0 / BSD-3)), pypdf (BSD-3); for math OCR, pix2tex (MIT), PyTorch (BSD-3) and others. None are bundled; they are installed with the setup buttons.
