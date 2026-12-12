# MMU Word Count for Microsoft Word

A small VBA macro for checking an assignment's word count while excluding **tables**, **captions**, and the **reference list**.

> **Important:** This implements the exclusions specified by the project author for their assignment. Check your own module or university guidance before relying on the result. This is an unofficial tool, not affiliated with Manchester Metropolitan University or Microsoft.

## What it counts

The macro counts text in the main document body and reports:

- Total words in the main document
- Words in tables before the reference list
- Words in paragraphs using Word's built-in **Caption** style, outside tables
- Words from a standalone **References**, **Reference List**, or **Bibliography** heading to the end of the document
- Adjusted word count after exclusions

Headers, footers and other non-main-text stories are not included. The macro does **not** automatically detect manually formatted captions, footnotes, text boxes or appendices. It counts the whole document, not individual assignment sections.

## Installation: make it available in every document (Word for Windows)

1. Download [`MMU_Word_Count.bas`](MMU_Word_Count.bas) from this repository.
2. Open **desktop Microsoft Word** and press **Alt + F11** to open the Visual Basic Editor.
3. If the Project Explorer is hidden, press **Ctrl + R**.
4. Under **Normal** (Word's global `Normal.dotm` template), right-click the project and choose **Import File...**.
5. Select `MMU_Word_Count.bas`.
6. Press **Ctrl + S** in the Visual Basic Editor, then close it. If prompted when exiting Word, save changes to the Normal template.
7. In Word, press **Alt + F8**, select **MMU_Word_Count**, and click **Run**.

The macro is now available to documents opened in this Word installation. Your assignment files can stay `.docx` files. If macros are blocked by your organisation's security policy, ask IT; do not disable security protections globally.

### Optional: add a ribbon button

1. In Word, open **File > Options > Customize Ribbon**.
2. Select **Macros** from **Choose commands from**.
3. On the right, select a tab such as **Home**, then click **New Group** and rename it **Word Count Tools**.
4. Select `Normal...MMU_Word_Count` from the macro list and click **Add >>**.
5. Rename the button **MMU Word Count**, then click **OK**.

## Prepare your document

- Apply Word's built-in **Caption** style to each figure/table caption you want excluded.
- Put your references under a standalone heading reading **References**, **Reference List**, or **Bibliography**. Everything after that heading is excluded, so put it after all text you want counted.
- Run the macro and review the breakdown. Compare it with a manually checked sample before using it for a submission.

## Limitations

- The macro uses Word's own `ComputeStatistics(wdStatisticWords)` method; its definition of a word may differ from other counters.
- It assumes the reference heading is unique and appears at the end of the assessed text. A matching standalone paragraph earlier in the document will cause premature exclusion.
- Nested or unusual table structures and captions using custom styles may require manual checking.
- This version is designed for **desktop Word for Windows**. It does not run in Word for the web.
- This tool has not been formally validated against university submission systems.

## Attribution

The original VBA macro and this README were **generated with assistance from Microsoft Copilot** in December 2026, based on requirements supplied by the project author. Review, testing, and responsibility for use remain with the repository maintainer and users.

## License

No license has been selected. If you want peers to reuse and modify the code freely, consider adding an MIT `LICENSE` file before publishing.
