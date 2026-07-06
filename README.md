# MicrosoftSuite-AccessibilityScripts
This is a grouping of different VBA scripts that can be run within Microsoft Suite software to aid in the process of remediating documents for accessibility. 

# Accessibility Audit Panel — Setup Guide

This is a one-time setup for a reusable results panel (`frmAuditPanel`) that every audit macro in this toolkit uses to display findings. Once it's built, you never touch it again — new audit scripts just plug into it.

**What it does:** shows a floating, non-blocking window listing issues found in a document. Double-click any row to jump straight to that spot in the document.

---

## Prerequisites

- Word desktop (Windows). The Developer tab must be visible: `File > Options > Customize Ribbon` → check **Developer** in the right-hand list.
- Macros must be allowed to run: `File > Options > Trust Center > Trust Center Settings > Macro Settings`. "Disable all macros with notification" is fine — you'll just click **Enable Content** when opening a file that has macros.
- Decide where these macros should live:
  - **Normal.dotm** (the global template) → available in every document, recommended for personal use.
  - **A specific document/template** → only available there, better if you're distributing a single macro-enabled template to the team.

---

## Step 1: Build the panel (one time only)

1. `Alt+F11` to open the VBA editor.
2. In the Project pane (left side), right-click the project you want this in (e.g. `Normal` or your document) → `Insert > UserForm`.
3. With the new form selected, open the **Properties** window (`F4` if it's not visible):
   - Set `(Name)` to `frmAuditPanel`
   - Set `ShowModal` to `False`
4. From the Toolbox (if not visible: `View > Toolbox`), drag these three controls onto the form:

   | Control | Rename to | Notes |
   |---|---|---|
   | Label | `lblTitle` | Place near the top — shows the summary counts |
   | ListBox | `lstFindings` | Make it large — most of the form. In Properties, set `ColumnCount` to `3` and `ColumnWidths` to `50pt;40pt;220pt` |
   | CommandButton | `btnClose` | Caption it "Close", place at the bottom |

5. Resize the form itself to something like 320pt wide × 400pt tall (you can adjust later — the audit scripts also resize it when they run).
6. Double-click the ListBox — this opens the form's code window automatically.
7. Delete anything already in that code window and paste in the contents of **`frmAuditPanel_CodeBehind.txt`**.
8. Save (`Ctrl+S`). If prompted about file format, keep it macro-enabled (`.dotm` or `.docm`).

The panel is now built. You won't need to touch the form design again — new scripts just call it.

---

## Step 2: Add an audit script

1. In the VBA editor, right-click the project → `Insert > Module`.
2. Paste in one of the audit script files (e.g. `AuditHeadingStructure_Panel.bas`).
3. Close the VBA editor.
4. In Word: `Alt+F8`, select the macro (e.g. `AuditHeadingStructure`), click **Run**.

Every audit script follows the same pattern internally — clear the panel, loop through findings and add rows, set the title, then show the panel. That means adding a new script to the toolkit later is just: paste a new module, done. The panel doesn't need to change.

---

## Troubleshooting

| Problem | Likely cause |
|---|---|
| `Compile error: User-defined type not defined` mentioning `frmAuditPanel` | The form wasn't renamed to exactly `frmAuditPanel`, or the module was pasted into a project that doesn't contain the form |
| Panel opens but is always on top / blocks clicking the document | `ShowModal` wasn't set to `False` on the form |
| Double-click does nothing | Code wasn't pasted into the **form's** code window (Step 1.7) — it must be behind the form itself, not a separate module |
| Macros won't run at all | Check Trust Center settings above, and click **Enable Content** on the yellow security bar when opening the file |
| `frmAuditPanel.AddFinding` gives an error about missing member | The ListBox, Label, or Button wasn't named exactly as specified — VBA is case-insensitive but the spelling must match |

---

## File manifest

- `frmAuditPanel_CodeBehind.txt` — paste into the UserForm's code window (Step 1.7)
- `AuditHeadingStructure_Panel.bas` — first audit script (heading structure)
- More `.bas` files will follow the same drop-in pattern as the toolkit grows
