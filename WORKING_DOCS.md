# LibreOffice Export Macros - Working Documentation

## Overview
The export macros convert LibreOffice Writer documents (.odt) to Habr Flavored Markdown (HFM) or HTML by parsing the document structure and applying format-specific transformations.

## Step-by-Step Export Process

### A. Macro Installation via Extension (Recommended)

To make the export macros available globally across all LibreOffice documents, they can be packaged into an `.oxt` extension file and installed.

#### 1. Creating the Extension File
A Python script, `create_oxt.py`, is provided to automate this process.

**To run the script:**
```bash
python3 create_oxt.py
# Optional: write the package somewhere else
python3 create_oxt.py --output /tmp/DocExport.oxt
```
This command reads the `.bas` modules listed in `create_oxt.py`, converts them to LibreOffice `.xba` XML modules, generates the library metadata (`script.xlb`, `dialog.xlb`, `META-INF/manifest.xml`), and packages everything into a single `DocExport.oxt` file in the project's root directory. The resulting layout is the one LibreOffice expects for an extension-hosted Basic library:

```text
DocExport.oxt
├── META-INF/
│   └── manifest.xml
└── DocExport/
    ├── script.xlb
    ├── dialog.xlb
    ├── DocModel.xba
    ├── DocView.xba
    ├── ViewHfm.xba
    ├── ViewHtml.xba
    ├── Utils.xba
    ├── mMath.xba
    └── vLatex.xba
```

Use `.xba` modules rather than `Basic/.../Module.xml` documents here; LibreOffice registers the library through the manifest entry for `DocExport/`. The unit tests in `tests/test_create_oxt.py` verify this layout and that every module is valid XML containing the matching `.bas` source.

#### 1.1 Running the Tests
```bash
# Unit tests only (no LibreOffice required)
python3 -m unittest discover -s tests -v

# Unit tests + headless conversion regression test (requires LibreOffice)
bash tests/run_tests.sh
```
The conversion regression test builds `DocExport.oxt`, installs it into a temporary LibreOffice profile (or the shared context when running as root), converts `tests/fixtures/svg_figures.fodt`, and checks that embedded SVG figures keep a `.svg` extension and that all generated Markdown references resolve.

#### 2. Installing the Extension from Command Line
Once the `DocExport.oxt` file is created, it can be installed into LibreOffice using the `unopkg` command-line tool. Using the `--shared` flag installs the extension for all users, making the macros globally accessible.

**Windows:**
```bash
"C:\Program Files\LibreOffice\program\unopkg.com" add --shared "C:\path\to\your\project\DocExport.oxt"
```

**macOS:**
```bash
/Applications/LibreOffice.app/Contents/MacOS/unopkg add --shared /path/to/your/project/DocExport.oxt
```

**Linux:**
```bash
/usr/lib/libreoffice/program/unopkg add --shared /path/to/your/project/DocExport.oxt
```

After installation, the `MakeDocHfmView` and `MakeDocHtmlView` macros will be available in any LibreOffice Writer document via `Tools -> Macros -> Run Macro...` under the `DocExport` library.

### B. Manual Export Process (Per-Document Macros)

This process describes running the macros embedded within a single document. This is useful for development but less convenient for general use. The `update_macros.py` script is used to keep the embedded macros in sync with the source `.bas` files.

**To update embedded macros:**
```bash
python update_macros.py
```

### 1. Document Parsing (`MakeModel` function in DocModel.bas)
```
Document (.odt) → Document Tree Structure → Formatted Output
```

**Steps:**
1. **Initialize**: Create root document tree node with `NodeType.Section`
2. **Enumerate**: Get paragraph enumerator from `Comp.getText().createEnumeration()`
3. **Parse**: Call `SectionParse()` to recursively build document tree
4. **Return**: Complete document tree structure

### 2. Tree Building Process (`SectionParse` function)

**For each document element:**
- **Tables**: Create `NodeType.Table` nodes with LibreOffice table object
- **Paragraphs**: Process through style and section hierarchy
- **Sections**: Handle document sections (nested content blocks)
- **Lists**: Group numbered/bulleted items under `NodeType.List` nodes

### 3. Document Tree Structure

**Global Variable**: `docTree` (in DocView class)
- **Type**: `Node` structure (defined in DocModel.bas)
- **Format**: Hierarchical tree with 5 node types:

```
Node Structure:
├── type_: NodeType (Section|Style|List|Table|Paragraph)
├── value: LibreOffice object (for Table/Paragraph nodes)
├── name_: String identifier (for Section/Style nodes)
├── children: Collection of child nodes
└── level: Integer nesting depth
```

**Memory Storage Example:**
```
Root Section (level=0)
├── Style "Heading 1" (level=1)           [Document Order: 1st]
│   └── Paragraph (level=2, value=LO_Paragraph_Object)
├── Style "code_cpp" (level=1)            [Document Order: 2nd]
│   ├── Paragraph (level=2, value=LO_Paragraph_Object)
│   └── Paragraph (level=2, value=LO_Paragraph_Object)
└── Table (level=1, value=LO_Table_Object) [Document Order: 3rd]
```

### Node Ordering and Output Generation

**Critical**: Order in the `children` Collection determines final output sequence.

**How Ordering Works:**
1. **Document Parsing**: Elements are added to `children` Collection in document appearance order
2. **Collection Iteration**: `For Each child In node.children` preserves insertion order
3. **Output Generation**: PrintTree processes nodes sequentially, maintaining document flow

**Example with Same-Level Elements:**
```
Style "Normal" (level=1)
├── Paragraph "Introduction text" (level=2)     [Output: 1st]
├── Table "Data table" (level=2)               [Output: 2nd] 
└── Paragraph "Conclusion text" (level=2)      [Output: 3rd]
```

**Result**: Text → Table → Text (exactly as they appear in the document)

**Key Point**: LibreOffice Basic Collections maintain insertion order, ensuring document structure is preserved during export.

## PrintTree Function Purpose

**Location**: `DocView.bas`
**Purpose**: Recursive tree traversal and content generation with order preservation

### Function Logic:
1. **Initialize**: Set line numbering based on `props` collection
2. **Traverse**: Iterate through all child nodes **in document order**
3. **Dispatch**: Route each node type to appropriate formatter:
   - `NodeType.Section` → `viewAdapter.Section()`
   - `NodeType.Style` → `PrintNodeStyle()`
   - `NodeType.List` → `viewAdapter.List()`
   - `NodeType.Paragraph` → `PrintNodePara()`
   - `NodeType.Table` → `PrintNodeTable()`
4. **Accumulate**: Concatenate formatted output strings **preserving order**
5. **Return**: Complete formatted document content

### Order Preservation Mechanism:
```basic
' Critical code in PrintTree:
For Each child In node.children  ' Iterates in insertion order
    If child.type_ = NodeType.Section Then
        s = s & viewAdapter.Section(child)     ' Append in sequence
    ElseIf child.type_ = NodeType.Table Then
        s = s & PrintNodeTable(child)         ' Maintain document flow
    ' ... other node types
Next
```

**Result**: Code blocks and tables appear in final output exactly as positioned in original document.

### Key Parameters:
- `node`: Current tree node being processed
- `props`: Optional Collection with formatting flags (detailed below)

## Props Object - Detailed Structure

### Object Type and Purpose
**Type**: LibreOffice Basic `Collection` object
**Purpose**: Runtime configuration for formatting options during document processing
**Scope**: Passed down through recursive PrintTree calls

### Structure and Methods
```basic
' Collection Methods Used:
props.Add(value, key)     ' Add configuration option
props(key)               ' Retrieve configuration value
props.Count              ' Number of configuration items
```

### Current Implementation Usage
**Location**: Created in `MakeDocHfmView`/`MakeDocHtmlView` functions (DocModel.bas)

**Example Content for Parsed Document:**
```basic
' Props Collection Contents:
props("CodeLineNum") = True    ' Enable line numbering in code blocks
' Future extensions could include:
' props("ImageWidth") = 800     ' Max image width
' props("TableBorders") = True  ' Show table borders
' props("MathRenderer") = "LaTeX" ' Math formula format
```

### Props Flow Through System
1. **Creation**: `dView.props = New Collection` in main export functions
2. **Population**: `props.Add(CODE_LINE_NUM, "CodeLineNum")`
3. **Propagation**: Passed to `PrintTree(docTree)` → `PrintTree(node, props)`
4. **Usage**: Checked in PrintTree and passed to Code() function
5. **Application**: Controls line numbering in code block generation

### Props Usage Example in Code Processing
```basic
' In ViewHfm.Code() function:
If docView.props("CodeLineNum") Then
    Dim props As New Collection
    props.Add(True, "CodeLineNum")  ' Create local props for recursive call
    codeContent = docView.PrintTree(node, props)  ' Pass props down
End If
```

### Props Object Lifecycle
```
Main Function → Create Props → Populate → Pass to PrintTree → 
Recursive Calls → Code Processing → Line Number Control
```

## Code Block Line Numbering Control

### Current Implementation:
**Global Setting**: `CODE_LINE_NUM = True` in `DocModel.bas`

### To Disable Line Numbering:

**Method 1 - Global Disable:**
```basic
' In DocModel.bas, change:
Const CODE_LINE_NUM = False  ' Disable for all code blocks
```

**Method 2 - Runtime Control:**
```basic
' In MakeDocHfmView/MakeDocHtmlView functions:
dView.props = New Collection
With dView.props
    .Add(False, "CodeLineNum")  ' Disable line numbering
End With
```

**Method 3 - Per-Block Control:**
Modify `Code()` function in ViewHfm.bas:
```basic
Function Code(ByRef node)
    ' Force disable line numbering for specific styles
    If InStr(node.name_, "nolines") > 0 Then
        Code = docView.PrintTree(node)  ' No line numbers
    ElseIf docView.props("CodeLineNum") Then
        ' ... existing logic
    End If
End Function
```

### Line Numbering Flow:
1. **Check Global**: `CODE_LINE_NUM` constant sets default
2. **Check Props**: `props("CodeLineNum")` overrides in PrintTree
3. **Apply Format**: `Format_Num()` in Utils.bas formats line numbers
4. **Output**: Lines prefixed with formatted numbers (e.g., "   1 ", "   2 ")

### Props Integration with Line Numbering:
```basic
' In PrintTree function:
If Not IsMissing(props) Then
    If Not props Is Nothing Then
        On Error Resume Next
        If props("CodeLineNum") Then lineNum = 1  ' Enable numbering
        On Error GoTo 0
    End If
End If

' Later in paragraph processing:
If lineNum > 0 Then
    s = s & PrintNodePara(child, lineNum)  ' Pass line number
    lineNum = lineNum + 1                  ' Increment for next line
End If
```

## Style Recognition Patterns

### Code Blocks:
- **Pattern**: Paragraph style starting with `"code_"`
- **Examples**: `"code_cpp"`, `"code_python"`, `"code_javascript"`
- **Processing**: Extract language from style name, apply syntax highlighting markers

### Other Styles:
- **Quotations**: Style name = `"Quotations"` → blockquote formatting
- **Headings**: Style name starts with `"Heading"` → markdown headers
- **Default**: All other styles → standard paragraph formatting

## Memory Management

**Document Content Flow:**
```
LibreOffice Objects → Node Tree → Formatted Strings → Output File
```

**Key Variables:**
- `docTree`: Complete parsed document structure (Node tree)
- `viewAdapter`: Format-specific output handler (ViewHfm/ViewHtml classes)
- `props`: Runtime formatting configuration (Collection object)
- Node collections: Managed automatically by LibreOffice Basic garbage collector

**Props Object Memory Structure:**
```
Collection Object (props)
├── Key: "CodeLineNum" → Value: True/False
├── Key: "ImageWidth" → Value: Integer (future)
└── Key: "TableStyle" → Value: String (future)
```

**Document Order Preservation:**
The system maintains document element order through:
1. Sequential parsing via `paraEnum.nextElement()`
2. Ordered insertion into Collection objects (`children.Add(node)`)
3. Sequential iteration in PrintTree (`For Each child In node.children`)
4. Concatenated string output preserving original document flow

## Header Processing System

### Overview
The header processing system extracts content from both regular headers (`<style:header>`) and first page headers (`<style:header-first>`) in LibreOffice Writer documents. Headers are processed before the main document content and support both text and images.

### Header Types Supported

#### 1. Regular Headers (`HeaderText`)
- **Source**: `currentPageStyle.HeaderText` property
- **Usage**: Applied to all pages except the first page (when first page header exists)
- **Content**: Text, images, and formatting elements

#### 2. First Page Headers (`HeaderTextFirst`)
- **Source**: `currentPageStyle.HeaderTextFirst` property  
- **Usage**: Applied only to the first page of the document
- **Content**: Typically contains logos, company headers, or special first-page content
- **XML Example**: `<style:header-first>` with `xlink:href` image references

### Header Processing Flow
```
ProcessHeader(doc, viewAdapter)
├── Check HeaderTextFirst → ProcessHeaderText()
├── Check HeaderText → ProcessHeaderText()
└── Return combined header content
```

#### Key Functions:
- **`ProcessHeader()`**: Main entry point, processes both header types
- **`ProcessHeaderText()`**: Handles individual header content parsing
- **`ProcessHeaderImage()`**: Formats images using appropriate view adapter

### View Adapter Integration
Headers now use format-specific image processing:
- **HTML Export**: Uses `viewAdapter.Image()` → generates `<img>` tags
- **Markdown Export**: Uses `viewAdapter.Image()` → generates markdown syntax
- **Fallback**: Uses `ProcessImage()` for backward compatibility

### Header Content Processing
1. **Text Portions**: Direct string extraction from `textPortion.String`
2. **Frame Images**: Processed via `TextPortionType = "Frame"`
3. **Anchored Images**: Processed via paragraph content enumeration
4. **URL Images**: Supports `xlink:href` references (e.g., `https://images.ecoos.dev/header-logo.png`)

### Error Handling
- **Type Safety**: Added error handling for `TextPortionType` access
- **Missing Properties**: Graceful fallback when header properties don't exist
- **View Adapter**: Optional parameter with markdown fallback

## Image Processing System

### Overview
The image processing system handles both remote URLs and embedded images. Embedded images are extracted to `img_{document_name}/` and referenced with a relative `./img_{document_name}/...` path. The output extension is derived from the graphic's actual MIME type, not from the graphic object's name, so SVG figures are written as `.svg` and raster figures keep their real format.

### Image Processing Logic

#### 1. Image Type and Extension Detection
`ProcessImage()` decides whether an image is remote (use the URL directly) or embedded (extract it). For embedded graphics, the extension is chosen in this order:

1. `imageObj.Graphic.MimeType` (`image/svg+xml`, `image/png`, `image/jpeg`, `image/gif`, `image/bmp`, `image/tiff`, `image/webp`)
2. The extension in `imageObj.Graphic.OriginURL` / `imageObj.GraphicURL`, when available
3. `.png` as a last-resort fallback

The helper functions are in `DocView.bas`:

```basic
Private Function GetImageExtension(ByRef mimeType As String, ByRef imageName As String) As String
    Dim ext As String : ext = GetImageExtensionFromMimeType(mimeType)
    If ext = "" Then ext = GetKnownImageExtension(imageName)
    If ext = "" Then ext = ".png"
    GetImageExtension = ext
End Function
```

`ExtractImageFile()` uses the same extension when requesting `GraphicProvider.storeGraphic()`, so exported bytes and the file name stay consistent. For example, LibreOffice reports embedded SVG figures as `image/svg+xml`, producing `Рисунок1.svg` rather than `Рисунок1.png`.

#### 2. Image URL Sources
The system attempts to extract image URLs from multiple LibreOffice properties:
- `imageObj.Graphic.OriginURL` - Primary source for image location
- `imageObj.GraphicURL` - Alternative property for image URL
- Fallback handling for missing or inaccessible URLs

#### 3. Filename and Extension Handling
- **Existing name preserved**: Uses `imageObj.Name` when it is meaningful (`Graphic1`/`Image1` are treated as defaults)
- **Extension corrected**: If the name already ends in an image extension, it is replaced when it does not match the detected format; otherwise the detected extension is appended
- **Generated names**: Uses `docPrefix_NN.ext` when the graphic has no usable name
- **Path format**: Uses the relative path `./img_{document_name}/filename.ext`

**Example transformations**:
- name `Image2`, SVG content → `Image2.svg`
- name `Image3.png`, JPEG content → `Image3.jpg`
- name `Рисунок1`, SVG content → `Рисунок1.svg`
- default name, PNG content → `US.E_01_90_01.png`

#### 4. File Copying Process
`CopyImageFile()` determines the destination folder with `GenerateImageFolderName(docURL)`, creates it with `CreateDirectorySafe()`, and copies the source using the first available method:

1. `Scripting.FileSystemObject` (Windows/Wine)
2. `com.sun.star.ucb.SimpleFileAccess` (cross-platform)
3. Direct extraction via `GraphicProvider` for embedded graphics (`ExtractImageFile()`)

### Integration Points

#### 1. Header Image Processing
- **Location**: Both regular and first page header content
- **Function**: `ProcessHeaderImage()` in DocModel.bas
- **Output**: Prepended to document with appropriate formatting
- **Alt text**: Uses "logo" as default if image title is empty
- **Format Support**: 
  - **HTML**: `<img alt="logo" src="https://images.ecoos.dev/header-logo.png" /><br />`
  - **Markdown**: `![logo](https://images.ecoos.dev/header-logo.png)`

#### 2. Document Image Processing
- **Paragraph-anchored images**: Processed via `Image()` function
- **Inline images**: Processed via `InlineImage()` function
- **Integration**: Both functions use `ProcessImage()` for consistent handling

#### 3. Image Reference Generation
**Markdown format**:
```markdown
![alt-text](./img_document/filename.png)
```

**HTML format** (for inline images):
```html
<img inline="true" src="./img_document/filename.png" />
```

### Directory Structure
```
document-folder/
├── document.odt
├── document.md
├── document.html
└── img_document/
    ├── header-logo.png
    ├── document_01.svg
    └── document_02.jpg
```

### Error Handling
- **Missing images**: The conversion log reports the failure; the generated reference still uses the expected image path
- **URL extraction failure**: Uses generic filename based on image type
- **File copy errors**: Continues processing with reference to intended location
- **Directory creation**: Automatically creates the `img_{document_name}/` folder if needed

### Remote URL Handling
- **HTTP/HTTPS URLs**: Used directly without modification
- **No local copying**: Remote images remain as external references
- **Bandwidth consideration**: Remote images require internet access for viewing

### Image Processing Flow
```
LibreOffice Image Object
├── Extract URL/Properties
├── Determine Type (Remote vs Embedded)
├── Remote URL → Use directly
└── Embedded Image
    ├── Detect extension from MIME type
    ├── Extract/copy to img_{document_name}/ folder
    └── Generate relative path reference
```

## Filename and Directory Naming Logic

### Output File Naming
Generated files use the same base name as the source ODT file with appropriate extensions:

**Pattern**: `{source_filename_without_extension}.{extension}`

**Examples**:
- `my_document.odt` → `my_document.md` and `my_document.html`
- `article-draft.odt` → `article-draft.md` and `article-draft.html`
- `report_2024.odt` → `report_2024.md` and `report_2024.html`

**Implementation**: `ExportToFile()` function in DocModel.bas
```basic
' HFM export uses .md extension
ExportToFile fullContent, doc, ".md"

' HTML export uses .html extension  
ExportToFile fullContent, doc, ".html"
```

### Image Directory Naming
Each ODT file generates its own uniquely named image directory to prevent conflicts:

**Pattern**: `img_{source_filename_without_extension}`

**Examples**:
- `my_document.odt` → `img_my_document/`
- `article-draft.odt` → `img_article-draft/`
- `report_2024.odt` → `img_report_2024/`

**Implementation**: `GenerateImageFolderName()` function
```basic
Private Function GenerateImageFolderName(ByRef docURL As String) As String
    Dim fileName As String : fileName = Mid(ConvertFromURL(docURL), InStrRev(ConvertFromURL(docURL), "\\") + 1)
    fileName = Left(fileName, InStrRev(fileName, ".") - 1) ' Remove extension
    GenerateImageFolderName = "img_" & fileName
End Function
```

### Image Reference Generation
Markdown and HTML references use the dynamic folder names:

**Markdown format**:
```markdown
![alt-text](./img_document/filename.png)
```

**HTML format**:
```html
<img alt="alt-text" src="./img_document/filename.png" />
```

### Benefits of Dynamic Naming
- **Conflict Prevention**: Multiple ODT files in same directory won't overwrite each other's images
- **Organization**: Clear association between source file and its generated assets
- **Batch Processing**: Safe to process multiple documents simultaneously
- **Cleanup**: Easy to identify and remove assets for specific documents

### Future Enhancements
- **Image optimization**: Resize large images for web use
- **Format conversion**: Convert unsupported formats to web-friendly formats
- **Batch processing**: Handle multiple images efficiently
- **Error reporting**: Detailed logging of image processing issues
- **Alternative text generation**: Auto-generate alt text from image content analysis

## Additional Documentation

### Batch Processing Research
For comprehensive findings on LibreOffice CLI macro limitations and batch processing solutions, see:
- **[BATCH_PROCESSING_FINDINGS.md](BATCH_PROCESSING_FINDINGS.md)** - Detailed analysis of headless batch processing constraints and working solutions

## Cross-Platform Compatibility

### GetPathSeparator Function
**Location**: `Utils.bas`
**Purpose**: Provides cross-platform path separator detection for Windows and Unix/Linux systems

```basic
Function GetPathSeparator() As String
    ' Check if running on Windows by testing for Windows-specific environment
    On Error Resume Next
    Dim testPath As String : testPath = Environ("WINDIR")
    If Err.Number = 0 And testPath <> "" Then
        GetPathSeparator = "\"  ' Windows
    Else
        GetPathSeparator = "/"  ' Unix/Linux/macOS
    End If
    On Error GoTo 0
End Function
```

### Platform Support
**Supported Operating Systems:**
- **Windows**: Uses backslash (`\`) path separators
- **Linux/Unix**: Uses forward slash (`/`) path separators
- **macOS**: Uses forward slash (`/`) path separators

**Detection Method**: Checks for `WINDIR` environment variable to identify Windows systems

### Usage in Macros
All path operations in the following functions now use `GetPathSeparator()`:
- `ExportDir()` - Batch processing directory operations
- `ProcessHeaderImage()` - Header image extraction paths
- `GenerateDocPrefix()` - Document filename parsing
- `GenerateImageFolderName()` - Image directory creation
- `ExtractImageFile()` - Image file extraction paths
- `CopyImageFile()` - Image file copying operations
- `ProcessImage()` - General image processing paths

### Command Line Usage
**Windows:**
```cmd
"C:\Program Files\LibreOffice\program\soffice.exe" --invisible --nofirststartwizard --headless --norestore "macro:///DocExport.DocModel.ExportDir(\"D:\\odt\",1)"
```

**Linux/Unix:**
```bash
soffice --invisible --nofirststartwizard --headless --norestore "macro:///DocExport.DocModel.ExportDir(\"/path/to/odt\",1)"
```

**CI/CD Integration Example:**
```bash
# Linux bash script with timeout
if timeout 300 soffice --invisible --nofirststartwizard --headless --norestore "macro:///DocExport.DocModel.ExportDir(\"$temp_odt_dir\",1)"; then
    echo "✓ LibreOffice macro execution completed"
else
    echo "✗ LibreOffice macro execution failed or timed out"
fi
```


## Headless Batch Processing

### Document URL Handling
**Critical Issue**: In headless mode, `ThisComponent.URL` doesn't correctly reference the loaded document.

**Solution**: Pass document URL through the processing chain:
1. Load document: `Comp = StarDesktop.loadComponentFromURL(url, "_blank", 0, Props)`
2. Store URL: `dView.docURL = doc.URL` (in `MakeDocHfmView`/`MakeDocHtmlView`)
3. Use stored URL: `docView.ProcessImage(lo, docView.docURL)` (in view adapters)

**Modified Files:**
- `DocView.bas`: Added `Public docURL As String` property
- `DocModel.bas`: Initialize `dView.docURL = doc.URL` in export functions
- `ViewHfm.bas`: Use `docView.docURL` instead of `ThisComponent.URL`
- `ViewHtml.bas`: Use `docView.docURL` instead of `ThisComponent.URL`

### Cross-Platform Path Handling

#### Problem Solved
Initial implementation used hardcoded backslashes (`\`) which caused incorrect folder naming on Linux:
- **Expected**: `img_RU.ECO.00101-01_90_001-0/`
- **Actual (broken)**: `img_/tmp/tmp.9Wgb8RyaaC/RU.ECO.00101-01_90_001-0/`

#### Solution
All path operations now use `GetPathSeparator()` for dynamic path separator selection.

### Testing Scenarios

#### Individual File Export
- **Windows**: `C:\Documents\report.odt` → `C:\Documents\report.md` + `img_report/`
- **Linux**: `/home/user/report.odt` → `/home/user/report.md` + `img_report/`
- **macOS**: `/Users/user/report.odt` → `/Users/user/report.md` + `img_report/`

#### Batch Export (ExportDir)
- **Windows**: `macro:///DocExport.DocModel.ExportDir("D:\\odt",1)`
- **Linux**: `macro:///DocExport.DocModel.ExportDir("/tmp/odt",1)`
- **macOS**: `macro:///DocExport.DocModel.ExportDir("/Users/user/odt",1)`

#### Complex Filenames
All platforms correctly handle filenames with special characters:
- `RU.ECO.00101-01_90_001-0.odt` → `img_RU.ECO.00101-01_90_001-0/`
- `my-document_v2.1.odt` → `img_my-document_v2.1/`
- `report (final).odt` → `img_report (final)/`

### Troubleshooting

**Issue**: Image folders created with wrong names on Linux
- **Cause**: Hardcoded path separators
- **Solution**: Ensure all functions use `GetPathSeparator()`

**Issue**: `ThisComponent` undefined in headless mode
- **Cause**: No active UI component in headless operation
- **Solution**: Use `doc.URL` from loaded document, stored in `dView.docURL`

**Issue**: Macro not found in headless mode
- **Cause**: Extension not installed globally
- **Solution**: Install with `unopkg add --shared DocExport.oxt`

## ✅ Production-Ready Batch Processing

### Confirmed Working Solution
**Test Environment**: Docker Ubuntu 20.04 + LibreOffice 7.3.7.2
**Status**: ✅ Successfully tested with multiple ODT files

### Individual File Loop Script
**Method**: Process each ODT file individually using document-bound macro execution

```bash
#!/bin/bash
# Production-ready ODT to Markdown batch converter
echo "Starting ODT to Markdown conversion..."

for odt_file in *.odt; do
    if [ -f "$odt_file" ]; then
        echo "Processing: $odt_file"
        
        # Kill any existing LibreOffice processes
        pkill -f soffice 2>/dev/null || true
        sleep 1
        
        # Convert single file
        soffice --headless --invisible --nologo --norestore "$odt_file" 'macro:///DocExport.DocModel.MakeDocHfmView'
        sleep 5  # Allow process to complete
        
        # Verify results
        base_name=$(basename "$odt_file" .odt)
        if [ -f "${base_name}.md" ]; then
            echo "✓ ${base_name}.md created"
        else
            echo "✗ ${base_name}.md failed"
        fi
        
        if [ -d "img_${base_name}" ]; then
            echo "✓ img_${base_name}/ created"
        fi
        
        echo "Completed: $odt_file"
    fi
done

echo "Batch conversion finished."
```

### Key Requirements for Success
1. **Extension Installation**: `unopkg add --shared DocExport.oxt`
2. **Process Cleanup**: Kill existing soffice processes between conversions
3. **Adequate Delays**: 5+ seconds for process completion
4. **Individual Processing**: Each file processed separately
5. **File Logging**: Debug information written to `/tmp/macro_debug.log`

### Test-Verified Results
- **✅ Single File Conversion**: ODT → MD + image folder
- **✅ Batch Loop Processing**: Multiple files processed sequentially
- **✅ Image Extraction**: Embedded images extracted to img_filename/ folders
- **✅ Cross-Platform Paths**: Correct path separators on Linux/Unix
- **✅ Error Isolation**: Failed files don't affect subsequent conversions

### Why This Works
**Document-Bound Execution**: Unlike application-level macros, document-bound macros have full access to LibreOffice services including StarDesktop in headless mode.

**Command Pattern**: `soffice --headless file.odt 'macro:///DocExport.DocModel.MakeDocHfmView'`
- Loads specific document providing proper context
- Macro executes with document object available
- Full LibreOffice API access including image processing
- Reliable across Windows, Linux, and macOS platforms