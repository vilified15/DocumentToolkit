# Document Toolkit

Version 8.3.0 for Open WebUI.

## Installation

[Detailed installation guide](../Install-V8.3.md) · [JSON import file](../DocumentToolkit-V8.3.json)

For manual installation, follow these steps.

1. Open DocumentToolkit.txt and copy its entire contents.
2. In Workspace → Tools, create a private tool and replace the starter code with the copied text.
3. Save the tool and enable it from the + menu in a new private saved chat.
4. Ask the model to call `check_capabilities` before attaching files.

Use native function calling when available. The diagnostic reports detected features and extension policy. Verify downloads separately using synthetic files.

## Files

DocumentToolkit.py and DocumentToolkit.txt are identical. Keep both copies in sync. Only one copy is needed in Open WebUI.

The tool uses the host's Python environment. Existing installations of Pillow, pypdf and PyMuPDF enable optional features. No provider credentials belong in these files.
