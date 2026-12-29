# Install Document Toolkit V8.3 in Open WebUI

You need permission to create Workspace tools and a model that supports tool calls. The toolkit uses the server's Python environment. It needs no separate provider key or general code execution setting. Existing installations of Pillow, pypdf and PyMuPDF enable optional features. The toolkit does not install packages.

Sign in to GitHub to access the private repository. Choose one method below. Open WebUI's standard URL importer cannot use your browser's GitHub login. Keep credentials out of URLs and tool code.

## Import the JSON file

1. Open [DocumentToolkit-V8.3.json](DocumentToolkit-V8.3.json) and select **Download raw file**.
2. In Open WebUI, go to **Workspace → Tools** and choose **Import Tools** from the tools menu.
3. Select the downloaded JSON file. Review the code before confirming the import. Workspace tools run Python on the server.
4. Confirm that **Document Toolkit V8.3** appears and that access is private. If the ID already exists, check the installed version before making changes.

## Install by copying the source

1. Open [DocumentToolkit.txt](DocumentToolkit.txt) and select **Copy raw file**. Include the opening version block.
2. In **Workspace → Tools**, select **+ Create**. Name the tool **Document Toolkit V8.3**.
3. Replace all starter code with the copied text. Review it, keep access private and save. If creation is unavailable, ask your administrator to check Workspace permissions.

## Verify the installation

Start a new private, saved chat. Use **+** beside the message box to enable **Document Toolkit V8.3**. Leave earlier versions disabled. If available, select **Native** under **Model controls → Controls → Advanced Params → Function Calling**.

Before attaching files, send this prompt.

> Call check_capabilities. Show me the version, signed-in context, optional features and output extension policy. Do not open files or create anything.

Expand the tool call and check for version **8.3.0** and a signed-in context. A text reply alone does not verify installation. If the call fails or the signed-in context is missing, record the error and check permissions before continuing.

## Test a download

If PDF output is allowed, start another private saved chat, enable V8.3 and attach two small fictional PNG images labeled A and B in one message.

> Call list_files. Use images_to_pdf to combine the two images in A then B order. Return a download link for Test.pdf.

Download the PDF and confirm it has two pages in the requested order. If the images are missing from the inventory or the server blocks PDF downloads, record the tool response and check with your administrator. Keep access controls enabled.

See the [Open WebUI tools guide](https://docs.openwebui.com/features/tools/) for more information.
