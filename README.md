# Tally Receipt Sorter (Excel Macro)

An Excel VBA macro that sorts receipt PDFs exported from Tally into one folder per member (or party).

It reads each PDF, finds the member name written after **"Account :"**, creates a folder with that name, removes the common prefix (such as `All receipts-`) from the file name, and moves the receipt into that member's folder.

## What it does

- Reads every PDF in the receipts folder
- Takes the member name from the text after `Account :`
- Creates one sub-folder per member in the same folder
- Renames each file by removing the `All receipts-` prefix
- Moves each receipt into its member's folder
- Shows a preview list in a new Excel sheet and **asks before moving anything**
- Puts receipts with no readable name into an `Unmatched` folder
- Never overwrites: if a file with the same name exists, it adds `(2)`, `(3)`, and so on

## Example

Before:

```
All receipts.pdf\
    All receipts-101.pdf     (Account : Ramesh Patil)
    All receipts-102.pdf     (Account : Sunita Joshi)
    All receipts-103.pdf     (Account : Ramesh Patil)
```

After:

```
All receipts.pdf\
    Ramesh Patil\
        101.pdf
        103.pdf
    Sunita Joshi\
        102.pdf
```

## Requirements

- Microsoft Excel for Windows
- Microsoft Word 2013 or later. The macro uses Word in the background to read the text in each PDF.
- Receipts exported from Tally as **separate PDF files**, one receipt per file

## How to use

1. Download `SortReceiptsByMember.bas` from this repository.
2. Open the macro and change the folder path on this line to the folder that holds your receipts:
   ```vba
   Private Const RECEIPTS_FOLDER As String = "C:\Receipts\"
   ```
   You can also make this change after importing, in step 4. If the folder isn't found, the macro asks you to pick one.
3. Open any Excel workbook and press **Alt + F11** to open the VBA editor.
4. Click **File → Import File** and select `SortReceiptsByMember.bas`.
5. Close the editor, press **Alt + F8**, choose **SortReceiptsByMember**, and click **Run**.
6. Click **OK** when it shows how many PDFs it found. Progress appears in Excel's status bar, at the bottom left.
7. Review the preview sheet, then click **Yes** to move the files.

## Notes

- **It can be slow.** Word opens each PDF one at a time, so a few hundred receipts can take several minutes. Let it finish.
- **Check names before moving.** Different spellings of the same member in Tally (for example `R. Shah` and `R Shah`) become separate folders.
- **Macros must be enabled.** If nothing happens, check **File → Options → Trust Center → Trust Center Settings → Macro Settings**.
- **If Excel seems stuck**, open Task Manager and end any **Microsoft Word** processes, then run the macro again.
- The macro turns off Word's "Word will now convert your PDF" prompt. It does this through a Word setting in the Windows registry, under your own user account only.

## License

Free to use and modify.
