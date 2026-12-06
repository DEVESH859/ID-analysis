# Neo ID Lookup for Gmail

A Chrome extension for looking up student details by Neo ID. It compares IDs found in Gmail messages, Excel attachments, or an uploaded Neo ID list with a student master workbook stored locally in your Chrome profile.

## Install in Chrome

1. Download this repository with **Code → Download ZIP**, then extract it. You can also clone it with Git.
2. Open `chrome://extensions` in Chrome and turn on **Developer mode**.
3. Click **Load unpacked** and select the extracted `ID-analysis` folder containing `manifest.json`.
4. Open Gmail and click the **Neo ID Lookup for Gmail** extension icon to open its side panel. You can pin the icon from Chrome's Extensions menu.
5. In **Upload student Excel sheet**, choose your `.xlsx` master workbook. It must contain a `Neo ID` column and student details. The VIT student list used to develop this extension has 14 fields, including name, email, registration number, marks, and resume URL.

The workbook is **not included** in this public repository. Do not commit student records, downloaded attachments, or exported results.

## Use it

- **IDs in a Gmail message:** Open the email. Neo IDs that match the master workbook are highlighted in the original message. Click an ID to open that student's full record in the side panel.
- **Excel attachment in Gmail:** Open a message with an `.xlsx` attachment. The extension scans it locally. A badge beside the attachment shows the number of matching IDs; click **View** to see their records in the side panel.
- **Another Excel list:** In the side panel, open **Analyse an uploaded Neo ID list** and choose an `.xlsx` file. Matching IDs are highlighted in the results list; unmatched IDs are also shown. Click a match to see all available student details. This list does not replace the master workbook.
- **Manual lookup:** Open **Search the sheet manually** in the side panel to search by Neo ID, name, email, or registration number.

If Gmail cannot scan an attachment automatically, download it and upload it through **Analyse an uploaded Neo ID list**.

## Update the extension

After replacing the files in your local `ID-analysis` folder, go to `chrome://extensions` and click **Reload** on this extension. Refresh the Gmail tab. Your master workbook remains saved in that Chrome profile.

## Data and limits

- The master workbook is stored with `chrome.storage.local` in your Chrome profile. **Remove data** in the side panel deletes it.
- Matching and Excel parsing happen in your browser. The extension does not send student records to a separate server or send Gmail messages.
- The extension uses Gmail's page and attachment links; Gmail layout changes can affect automatic detection.
- Supports `.xlsx` files with eight-character Neo IDs. Older `.xls` and password-protected workbooks are not supported.
- Requires Chrome 116 or newer.

No build step or external JavaScript package is required. The extension uses Manifest V3 and the Chrome Side Panel API.
