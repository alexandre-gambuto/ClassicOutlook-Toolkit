# VBA edition or add-in edition?

ClassicOutlook-Toolkit exists in two editions. They offer the same commands, at the same
place in the ribbon, and work with the same Excel workbooks.

- **VBA edition**: macros pasted into Outlook's own VBA project.
  Repository: [ClassicOutlook-Toolkit](https://github.com/alexandre-gambuto/ClassicOutlook-Toolkit).
- **Add-in edition**: a COM add-in written in C#, loaded by Outlook at startup.
  Repository: [ClassicOutlook-Toolkit-CSharp](https://github.com/alexandre-gambuto/ClassicOutlook-Toolkit-CSharp).

State on 1 January 2027: the VBA edition is the one in daily use; the add-in is a preview (0.9).

## Choose in one minute

| Take the VBA edition if | Take the add-in if |
|---|---|
| you need something proven for daily work | you accept a preview and report what goes wrong |
| your company allows macros | your company blocks macros but lets you install an add-in for your own account |
| you do not want to install Visual Studio | you can build a Visual Studio project |
| you like to read and change the code inside Outlook | you prefer a modern editor, a debugger and automatic checks |

## Side by side

| | VBA edition | Add-in edition |
|---|---|---|
| **What it is** | 61 modules, 5 classes and 2 forms in the Outlook VBA project, about 76,000 lines | one add-in, 118 C# files, about 28,000 lines; VSTO, .NET Framework 4.8 |
| **Maturity** | version 3, in daily use | preview 0.9, tested on one computer with one personal mailbox |
| **Installation** | each module pasted by hand, four ribbon files imported: one to two hours | built once with Visual Studio; no installer yet |
| **Administrator rights** | none | none to run it for your own account (Visual Studio itself needs them) |
| **What a company may block** | macros | add-ins, or publishers it does not trust |
| **Update** | paste the changed modules again | replace the add-in in one go |
| **Settings** | `config.ini`, edited in Notepad | a settings window with an explanation for each value; imports `config.ini` |
| **Ribbon** | files to import, which replace your own customization | comes with the add-in and leaves your own customization alone; groups fold on a narrow window |
| **Questions asked** | message boxes, often "type a number" | windows with lists, search, buttons and dates |
| **Right after installation** | automations run according to `config.ini` | every automation is off until you turn it on |
| **Automations act on** | the mailboxes set for each one | your default mailbox only, until you allow others |
| **Long tasks** | some make Outlook wait | run in slices: Outlook stays usable, with a Stop button |
| **Reply tracking** | in the Excel workbook | in an Outlook window, kept in step with the workbook when it is open |
| **Contacts to create from mail** | chosen in an Excel workbook, not published yet | chosen in an Outlook window |
| **Sending a campaign** | asks you to type SEND | the same, behind a lock that is closed by default |
| **OneNote** | two archived modules | not included |
| **Checks on the code** | `validate.py`, then the VBA compiler | compiler, 563 automatic checks, ribbon compared with the VBA one |
| **Your data** | on your computer, no network access | on your computer, no network access |

Both open your browser, on a click, when you send a text to a writing assistant.

The Excel workbooks do not change: they keep their own macros, and their buttons are answered
by whichever edition is awake.

## Both on the same computer: one works, the other sleeps

Never let both work at the same time: they would do the same job twice. One line in the
`config.ini` of the VBA edition decides:

| Line | At the next start of Outlook |
|---|---|
| `Moteur=VBA`, or no line | the VBA works. With `Moteur=VBA`, the add-in sleeps: no ribbon, no event, no timer |
| `Moteur=COM` | the add-in works. The VBA stays in place but sleeps: nothing to remove, nothing to paste again the day you go back |

(`Moteur` means engine.) The VBA edition knows this line since `modConfig` v3.19,
`ThisOutlookSession` v10.25, `modDefer` v1.22 and `modDevTools` v8.2: paste these four
together **before** writing `Moteur=COM`. *Maintenance > Add-in version* tells which one is
awake.

Two limits. The old VBA buttons stay visible until you remove them (*File > Options >
Customize Ribbon*). And the line has been tested on each side, but not yet with both editions
in the same Outlook.

## What follows you from one to the other

| Kept | Not kept |
|---|---|
| project tags, meeting colours, snoozed mail, birthdays | settings: *Import config.ini* reads them, except the automation switches |
| campaigns: everything is written in the sheet | the list of contacts to create |
| tracked mail, through the tracking workbook (a copy is made first) | the history of the mail statistics: the first update is a full analysis |

## How long will classic Outlook last?

Both editions need Outlook Classic. The new Outlook runs
[neither VBA macros nor COM add-ins](https://support.microsoft.com/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook).

On 16 December 2026 Microsoft moved the end of support of classic Outlook
[from 2029 to at least 2035](https://www.pcworld.com/article/3316348/microsoft-backs-down-classic-outlook-will-remain-in-use-until-2035.html)
and gave up the automatic switch planned for March 2027. According to
[Office Watch](https://office-watch.com/2026/classic-outlook-support-2035/), the promise covers the
Microsoft 365 business plans; one-time purchases keep their own date (October 2029 for
Outlook 2024), and nothing is said about the home plans.
