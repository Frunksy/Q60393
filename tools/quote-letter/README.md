# Quote submission letter macro

One click on **Quote Details** builds the client submission letter from the
workbook and saves it as Word and PDF in the same folder as the quote:

    EWS Quote Letter - Q60393 - ORE - C5340 J72033 Vibrating Feeder.docx
    EWS Quote Letter - Q60393 - ORE - C5340 J72033 Vibrating Feeder.pdf

The Word copy is left open so you can check, tweak or print it.

## Files

| File | What it is |
|---|---|
| `QuoteLetter.bas` | VBA module: `GenerateQuoteLetter` (the button) and `AddQuoteLetterButton` (run once) |
| `EWS Quote Letter Template.dotx` | Your Q60393 letter with the job details swapped for `{{TAGS}}`. Letterhead, footer, inclusions, exclusions, lead time and T&Cs are unchanged |
| `sample_letter.pdf` | What the macro produces for Q60393 today (client details from your sample letter) |

## Install (once per workbook / master template)

1. Put `EWS Quote Letter Template.dotx` somewhere fixed, e.g. your Templates folder
   or the Quotes library. Open `QuoteLetter.bas` in Notepad and set
   `TEMPLATE_FOLDER` to that folder (or leave it blank and keep a copy of the
   template beside each quote; if neither is found the macro asks you to pick it).
2. In the quote workbook press **Alt+F11**, then **File > Import File...** and pick
   `QuoteLetter.bas`. A module called `QuoteLetter` appears.
3. Back in Excel press **Alt+F8**, run **AddQuoteLetterButton**. It copies your
   "Update Job Ref" button style and puts **Generate Quote Letter** just below it.
4. Save the workbook (.xlsm). Do it in your master template so every new quote has it.

No VBA references are needed; Word is driven by late binding.

## Where each part of the letter comes from

| Letter | Source |
|---|---|
| Date | Today, `d mmmm yyyy` (17 December 2026) |
| Reference No | Quote Details > EWS Reference # (falls back to the first part of the file name, `Q60393`) |
| Addressee: name, company, position, phone | Client Job Owner, Company, Job Owner Position, Job Owner Phone. A blank position or phone drops that line |
| Subject | Job Name (falls back to the file name after `Q60393 - ORE - `) |
| "our Fixed Price Quotation" | Price type: Fixed Lump Sum -> Fixed Price Quotation, Estimate, Budget Estimate, Rates -> Schedule of Rates, Cost+ -> Cost Plus Quotation |
| "your email titled ... received on ..." | Asked when you click (title defaults to the job name in capitals). Leave the date blank to drop "received on ...". To stop the prompts, add rows labelled **Client Email Title** and **Drawings Received** in column B of Quote Details (rows 1-14) with the values in column C |
| Pricing table | Quote Details rows 15-72: every row with a description and a non-zero cost. Qty from column C (blank = 1), unit cost = cost / qty, total = sum of the rows shown |
| Signature block | EWS Job Owner, EWS Role, EWS Phone, EWS Email (from the Data sheet via your lookups) |
| Inclusions, exclusions, lead time, T&Cs, force majeure | Fixed text in the template. Edit the .dotx to change the standard wording |

## Notes

* If the quote was opened from SharePoint/OneDrive, Excel reports a web path. The
  macro maps it back to your synced folder; if it can't, it asks where to save.
* If a letter for the job already exists it asks to replace it; **No** saves a new
  copy with the time in the name.
* Close the old letter in Word before regenerating, or the save will fail.
* To change the wording of a tag line, edit the template in Word and keep the
  `{{TAG}}` text exactly as is.
