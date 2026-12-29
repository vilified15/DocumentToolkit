# Install Document Toolkit V8.4 in Open WebUI

You need permission to create Workspace tools and a model that supports tool calls. The toolkit uses the server's Python environment. It needs no separate provider key or general code execution setting. Existing installations of Pillow, pypdf and PyMuPDF enable optional features. The toolkit does not install packages.

Choose one method below. The JSON file lets you install V8.4 separately without pasting code into the editor. Keep the earlier version disabled in the test chat. Start a new chat for testing because older outputs lack V8.4 verification metadata.

## Import the JSON file

1. Open [DocumentToolkit-V8.4.json](DocumentToolkit-V8.4.json) and select **Download raw file**.
2. In Open WebUI, go to **Workspace → Tools** and choose **Import Tools** from the tools menu.
3. Select the downloaded JSON file. Review the code before confirming the import. Workspace tools run Python on the server.
4. Confirm that **Document Toolkit V8.4** appears and that access is private. If the ID already exists, check the installed version before making changes.

## Install by copying the source

1. Open [DocumentToolkit.txt](DocumentToolkit.txt) and select **Copy raw file**. Include the opening version block.
2. In **Workspace → Tools**, select **+ Create**. Name the tool **Document Toolkit V8.4**.
3. Replace all starter code with the copied text. Review it, keep access private and save. If creation is unavailable, ask your administrator to check Workspace permissions.

## Verify the installation

Start a new private, saved chat. Use **+** beside the message box to enable **Document Toolkit V8.4**. Leave earlier versions disabled. If available, select **Native** under **Model controls → Controls → Advanced Params → Function Calling**.

Before attaching files, send this prompt.

> Call check_capabilities. Show me the version, signed-in context, optional features and output extension policy. Do not open files or create anything.

Expand the tool call and check for version **8.4.0** and a signed-in context. A text reply alone does not verify installation. If the call fails or the signed-in context is missing, record the error and check permissions before continuing.

## Test reopening a saved PDF after another upload

Use the fictional examples in the local test package or your own synthetic files. Extract the package first. Keep everything below in one new private saved chat with V8.4 enabled.

1. Attach 02.png and 03.png together and send the first prompt.

> Use Document Toolkit only. Call list_files, then images_to_pdf to create First.pdf in filename order. Copy the download link exactly.

2. Download First.pdf and check both pages. In a second message attach 04.png and send the next prompt.

> Call list_files. Show the upload groups and previous_outputs. Reopen First.pdf using reuse_ids=["First.pdf"] in list_files and reorder_pages. Use the new batch_key and appended position. Reverse its two pages into Reverse.pdf. Exclude 04.png. Stop and show any exact error. Do not rebuild from images.

3. Confirm the inventory has two upload groups and three uploads. Check that Reverse.pdf has exactly two pages in reverse order. First.pdf should still open unchanged.

## Test a workbook revision

Start another saved chat with V8.4 enabled. Attach the fictional Independent.xlsx from the test package.

> Use Document Toolkit to inspect this workbook and edit a copy. Set C2 on its first sheet to 151 and return Draft.xlsx.

After downloading the file, send a follow-up without attachments.

> Reopen Draft.xlsx by name with list_files and read_table. Confirm C2 is 151 before continuing. Edit this generated copy with edit_excel to highlight C2, preserve its value, and save Reviewed.xlsx. Stop on any error and never rebuild from the original.

Open both in Excel and compare C2. The revised copy should preserve the value and add the highlight.

## How file selection works

- Use one private saved chat per project. The toolkit reads and validates all direct uploads along the active conversation branch, oldest first. Use list_files again after uploading. Check the numbered inventory before combining files.
- Standalone PDF, XLSX and ZIP outputs up to 12 MiB receive a reuse ID. V8.4 stores a scope fingerprint, originating message ID and content digest in the output's Open WebUI metadata. No separate document store is created.
- Name lookup checks up to 24 distinct file links in saved assistant messages, newest messages first. Keep the original download links in the chat. When names collide, choose a specific reuse ID. Reuse requires the original upload history, an unchanged file and continued owner access. Reopen the ZIP by name or reuse ID and select members by their current numbered positions.
- Hosts that discard output metadata may only support explicit IDs on the same worker for up to an hour. If needed, attach the downloaded version as a new original. Never silently substitute a rebuild. The specialized roll_forward operation intentionally rebuilds from the original pair. Use edit_excel for incremental workbook revisions.
- The active inventory allows up to 24 files including selected outputs, 12 MiB per input and 60 MiB combined. A missing or unsupported upload can block the inventory. Start a separate chat with only the needed copies if necessary.

See the [Open WebUI tools guide](https://docs.openwebui.com/features/tools/) for more information.

## Test a ZIP upload and revision

Extract the outer distribution package locally. Upload only Fictional-Input.zip in a new private saved chat. Send this prompt.

> Call list_files and show the numbered archive members with their paths. Read Tables/Bills.csv using read_table and report its first invoice number. Combine the two PNGs in filename order into Combined.pdf. Create Selected.zip containing the CSV and 03.png with their existing folders. Return both download links.

Expect invoice 0012, a two-page PDF, and two ZIP members under Tables and Images. In the same chat send this follow-up.

> Reopen Selected.zip with list_files using reuse_ids=["Selected.zip"]. Use the appended CSV from that output and the original 02.png. Call create_zip with those two positions, the same reuse_ids and archive_paths=["A/Bills.csv","B/Image.png"]. Return Revised.zip.

Check that the revised ZIP contains only those two paths and that Selected.zip is unchanged.

### ZIP behavior and limits

- The tool expands archives in memory. It uses existing Open WebUI storage for downloads. There is no new package dependency. ZIP upload availability depends on your server. The toolkit checks configured extension restrictions on members.
- Ordinary stored or Deflate ZIPs may contain supported PDF, XLSX, CSV, PNG, JPEG and WebP files. A disallowed, encrypted, nested, malformed or unsafe entry stops the entire inventory. Remove hidden system files before uploading. No password handling or executable support is provided.
- Keep each archive and each member within 12 MiB. Up to 128 entries including directories and 12 path components are allowed. Extremely high compression ratios are rejected. The combined expanded inventory limit is 24 documents and 60 MiB, including originals and any reopened copies. Large output archives may need to be downloaded and uploaded separately in a fresh chat.
- Member paths are preserved by default when repacking. Empty directories are omitted. For duplicate paths choose unique relative paths using archive_paths. A revised ZIP is always a new download. ZIP result lists appear under report with a reuse_id for eligible archives.
- Numbered positions let the toolkit read tables and process documents. A model may not see images or scans inside ZIP files. For visual interpretation, attach the relevant images or PDFs directly in a separate chat if needed. Never infer amounts from filenames.
