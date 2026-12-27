# pdf-merge

Turns the Word files and PDFs you select into one PDF, in reading order, from the right-click
menu in Windows.

Select the files, right-click, and choose **Send to > Merge to One PDF**. The cover letter goes
first, the résumé second, and everything else follows by name. The merged file is saved and
opened.

**Credit.** Designed and directed by Jason Miller. Built with Claude Code.

## What it does

| | |
|---|---|
| **Takes** | `.docx` and `.pdf` files. Word converts the `.docx` files |
| **Orders** | Names with "cover letter", then names with "resume", then the rest alphabetically |
| **Names** | `Sample_Alex_Application_Acme Robotics_Line Cook.pdf`, in the first document's folder |
| **All or nothing** | If any file can't be converted or read, it says which and writes nothing |
| **After a Python upgrade** | Installs what it needs for the new version, on the next use |

The company and role come from your file names:

```text
[Your name]_[Type]_[Company]_[Role]
Sample_Alex_Cover_Letter_Acme Robotics_Line Cook.docx
Sample_Alex_Resume_Acme Robotics_Line Cook.docx
```

If no selected file is named that way, it asks you for the company and role. If the files name
different ones, it asks before it uses the first.

## What you need

- Windows 11. It hasn't been tested on Windows 10.
- Python 3.9 or later, with Tcl/Tk (included in the usual installers). Tested with 3.15.3 only.
- The desktop version of Microsoft Word, for `.docx` files. The setup check also expects it.
- Internet the first time, and again after a Python upgrade.

## Set up

**1. Put this folder where it will stay.** The menu entry points to it. If you move the folder
later, do step 3 again.

**2. Set your name.** Open PowerShell in this folder and run these lines. They copy the example
and open your copy. Run the first line only once, because it replaces a `config.ini` you
already have.

```powershell
copy config.example.ini config.ini
notepad config.ini
```

Change `Sample_Alex` to the name that starts your file names.

**3. Add the menu entry.**

```powershell
powershell -ExecutionPolicy Bypass -File install_sendto_shortcut.ps1
```

This makes one shortcut in your Send To folder. It then installs the components below, saves a
small test file in your Documents folder and deletes it, and merges a test document through
Word. That can take a minute or two. The last line starts with `OK:` or with `FAIL:` and the
reason. Use this command and not **Run with PowerShell**, because Windows blocks downloaded
scripts by default.

## Use it

1. Select the files in File Explorer.
2. Right-click, then choose **Show more options > Send to > Merge to One PDF**.
3. The merged PDF opens when it's ready.

If something fails, a window says why and what to do. To check the tool at any time, such as
after a Python upgrade:

```powershell
powershell -ExecutionPolicy Bypass -File check_merge_health.ps1
```

This runs the same checks as setup, including the test file in Documents.

Windows has a ransomware protection called Controlled folder access. If it's on, it can stop
this tool from saving in folders such as Documents. The message then says so and explains how
to allow the tool.

If you have several versions of Python and want a particular one, save the full path of its
`pythonw.exe` as the only line of `%LOCALAPPDATA%\pdf-merge\python_override.txt`.

## What it installs, and from where

The tool downloads these from the Python Package Index (PyPI) into
`%LOCALAPPDATA%\pdf-merge`, one folder for each Python version. It doesn't include them.

| Package | Used for | By | License |
|---|---|---|---|
| [docx2pdf](https://github.com/AlJohri/docx2pdf) | Asking Word to save PDFs | Al Johri | MIT |
| [pypdf](https://github.com/py-pdf/pypdf) | Merging PDFs | Mathieu Fenniak and contributors | BSD-3-Clause |
| [pywin32](https://github.com/mhammond/pywin32) | Talking to Word | Mark Hammond and others | PSF |
| [tqdm](https://github.com/tqdm/tqdm) | Needed by docx2pdf | The tqdm developers | MPL-2.0 and MIT |
| [colorama](https://github.com/tartley/colorama) | Needed by tqdm | Jonathan Hartley | BSD |

It tries versions known to work first, and newer ones only if those can't be made to work on
your Python. A new install goes into place only after it passes a test merge. Components that
work are left alone.

## Safety and privacy

- **Your documents:** it only reads them. `.docx` files are converted from temporary copies.
- **The merged file:** a successful run replaces an earlier one with the same name without
  asking. A failed run leaves the earlier one as it was.
- **Your Documents folder:** setup and the health check save a small test file there, to find
  out whether saving works, and delete it right away.
- **Windows' ransomware protection:** when a save fails, the tool may read whether this is on.
  It never changes it.
- **Word:** your copy of Word converts the `.docx` files. The tool closes a Word it started,
  and leaves open one that has a window or a document of its own. If a conversion fails or
  hangs, it ends the hidden Word processes that started during it. It never ends one that shows
  a window, because a document you open during a merge can land in the tool's own Word. So a
  Word stuck on a prompt, such as one for a password, stays open for you to close. If Windows
  can't list the running programs or their windows, it ends none, so a hidden Word may be left
  in Task Manager. It's still safest to save your work first and not open Word while a merge
  runs.
- **Network:** the only network use in these scripts is downloading the packages above. Word is
  a separate program and might make its own.
- **Logs on your PC:** `pdf-merge.log` in your temporary folder lists the full paths of the
  files you selected.
- **Your name:** `config.ini` holds it. The `.gitignore` file keeps Git from adding it to a
  public copy.

## Limits

- "Résumé" written with accents isn't recognized in a file name. Use "Resume".
- A company or role in a file name can't contain an underscore.
- It can't read a password-protected PDF, or one with AES "restricted" encryption. It names the
  file and tells you how to make a copy it can read.

## What was tested

On December 26, 2026, all 132 automated checks passed from a fresh copy of these files, marked
as downloaded, on Windows 11 with Python 3.15.3, Word 16.0 (build 20625), and Windows
PowerShell 5.1. The checks cover:

- Merging Word files and PDFs in order, under the new file name.
- Names in `config.ini` with spaces, punctuation, and accented letters.
- Stopping on a file it can't use, without writing a merged PDF.
- Finding Python, and installing and repairing the components, including real downloads.
- Leaving open a Word that was already running.
- Which Word processes a failed merge ends, including when one shows a window, or when Windows
  can't list them. These use stand-ins in place of Word.
- Naming Controlled folder access when it blocks a save, and not when something else does. These
  imitate the block.

**Not tested** with this public copy:

- The installer and the real Send To menu.
- Its windows: the company and role prompts, error messages, and the setup notice.
- A real résumé, or a Word window you opened yourself (the checks start their own).
- A real Python upgrade. The checks simulate one.
- A save really blocked by Controlled folder access, or the steps for allowing the tool.
- Windows 10, Python from the Microsoft Store, other versions of Word or Python, or a PC
  without Word.

Run the tests with:

```powershell
python -B tests\test_pdf_merge.py
```

They need Word and internet, and a Python that doesn't already have docx2pdf installed. They
take several minutes and work in a temporary folder. They don't add a menu entry, read your
`config.ini`, or save anything in your Documents folder. Close Word first, or the checks that
convert Word files are skipped.

## Remove it

1. Press **Windows+R**, type `shell:sendto`, and delete **Merge to One PDF**.
2. Delete the folder `%LOCALAPPDATA%\pdf-merge`.
3. Delete this folder.

## License

MIT. See [LICENSE](LICENSE). The downloaded packages keep their own licenses.
