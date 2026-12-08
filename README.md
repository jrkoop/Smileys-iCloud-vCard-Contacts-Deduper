## Smileys iCloud vCard Contacts Deduper
A Python utility to help anyone who has lived through the iCloud/Exchange sync hell and has tens of thousand of duplicate contacts on their iPhone 🤬.
* Renamed to 'vcard-tool' for command line ease 🖥️.
* De-duplicate and clean up bloated iCloud / Outlook contacts 🪪.

Years of iCloud and Exchange/Outlook syncing can turn a clean address book into **tens of thousands of contacts**: the same person repeated dozens of times, each copy holding slightly different details, buried in sync debris. If your iPhone suddenly has 40,000 contacts and no app in the App Store fixes it, this tool is for you.

`vcard_tool.py` reads a vCard (`.vcf`) export, **merges duplicates into one contact per person while keeping every distinct phone, email, address and note**, strips the junk, and writes a clean vCard to re-import (or a CSV).

![Screenshot](docs/screenshot.png)

## What it fixes
- **Duplicate contacts.** Copies that share an email, a phone number or the   same full name are merged into one. All their details are combined, not   discarded.
- **Runaway backslashes.** Outlook re-escapes text on every sync, so `Main St\, Suite 4` grows into hundreds of `\\\\\\\\`. Repaired in every field.
- **Outlook boilerplate.** "This contact is read-only. To make changes, tap the link above to edit in Outlook", including versions Outlook cut off mid-word.
- **`ms-outlook://` links** and their orphaned labels.
- **Directory-sync audit notes.** SailPoint stamps, ticket numbers, "Updated by script ….ps1", inactive-account sweeps, bare timestamps and divider lines.
- **Repeated values** inside one contact, such as the same number written two different ways.

## Safety first
- **It never modifies your original file.** It writes a new file and never overwrites the input.
- **It won't merge people with different names** just because they share a phone or email (a spouse, a shared office line, or "Bill" vs. "William"). Those pairs are listed under **Needs review** for you to decide.
- **Conflicting details are kept.** If copies disagree on, say, a job title, one is used and the others are kept in the note under "Merged alternate values".
- **Analyze first.** It shows exactly what will be merged and removed before you export anything.

## Requirements
- Python 3 (tested on 3.11-3.13). No third-party packages needed.
- The GUI uses Tkinter, which is included with the python.org installers.
  With Homebrew Python: `brew install python-tk`.
- Optional: `pip install vobject` to independently verify exported files.

## Quick start
1. **Back up first.** Export *all* your contacts to a `.vcf` and keep that file somewhere safe. On a Mac: Contacts → select all → File → Export → Export vCard. Or use iCloud.com → Contacts.
2. **Run the GUI:**
   ```
   python3 vcard_tool.py
   ```
3. **Browse** to your export and click **Analyze**. Review the merges and the *Needs review* list.
4. Click **Export clean vCard…** (or **Convert to CSV…**).
5. **Test-import a handful of contacts first** before importing the whole file.

Try it safely with the included made-up sample: `examples/sample.vcf`.

### Before re-importing: stop the duplicates at the source
Importing a vCard **adds** contacts; it doesn't replace them. If both iCloud and an Exchange/Outlook account sync contacts to your phone, the duplicates will come back. Decide which account should own your contacts, clear or turn off contact sync for the other, and import the cleaned file into the one you keep.

## Command line
```
python3 vcard_tool.py analyze contacts.vcf [--report report.txt]
python3 vcard_tool.py convert contacts.vcf -o cleaned.vcf
python3 vcard_tool.py convert contacts.vcf -o contacts.csv
python3 vcard_tool.py convert --help        # all options
```

The output format follows the `-o` extension (`.vcf` = vCard, anything else = CSV).
Useful flags: `--no-merge`, `--no-name-merge` (merge only on a shared email/phone), `--normalize-phones`, `--no-photos`, `--include-extras`, `--dup-column`.

## Customizing the junk rules
Every sync system leaves different debris. The rules are plain lists near the top of the script:

| List | What it does |
|---|---|
| `JUNK_NOTE_PATTERNS` | Regexes removed from notes. Use `^…$` for whole-line junk. |
| `truncatable("full sentence", keep=N)` | Also matches cut-off versions of boilerplate. |
| `FILLER_LINE_PATTERNS` | Dividers and bare timestamps; a note made only of these is dropped. |
| `JUNK_VALUE_PATTERNS` | Any field matching these is dropped (e.g. `ms-outlook:` links). |
| `DEPARTED_NOTE_PATTERNS` | Notes that mark someone as having left get the category `Former Employee`. |

Found a pattern worth sharing? Please open an issue or pull request with an **anonymized** example.

## Notes and limitations
- Apple Contacts ignores the vCard `CATEGORIES` field, so the `Former Employee` tag shows up in the CSV, Outlook and Google Contacts, but not as an Apple group. On a Mac, a Smart Group with "Note contains Terminated by" does the
  same job.
- Two different people with identical full names will be merged when name-only merging is on. Turn it off (`--no-name-merge`) if that's a risk for you.
- vCard 3.0 is the main target; 2.1 and 4.0 input are tolerated. Output is 3.0.

## Credits
Written by Claude (Anthropic's AI model) in collaboration with Rodger Koopman at Smiley's Basement Software, who defined the requirements, tested it against a real ~40,000-contact iCloud/Outlook export, and identified the junk patterns and design decisions it handles.

## License
MIT. See [LICENSE](LICENSE). Provided as is, with no warranty: back up your contacts first. Contributions welcome.

![sbs_logo](assets/sbs_logo.png)
