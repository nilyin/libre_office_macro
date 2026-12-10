REM Author: Dmitry A. Borisov, ddaabb@mail.ru (CC BY 4.0)
REM: Further development: Nikolay O. ILYIN, ni@peef.me
Option Explicit
Option Compatible
Option ClassModule

' Constants for document style recognition
Const STYLE_QUOT = "Quotations"  ' Style name for quotation blocks
Const STYLE_CODE = "code_"       ' Prefix for code block styles
Const STYLE_HEAD = "Heading"     ' Prefix for heading styles

' Public variables for document processing
Public docTree                   ' Document tree structure containing parsed content
Public viewAdapter              ' Output format adapter (HFM, HTML, etc.)
Public props                    ' Properties collection for formatting options
Public imageCounter As Long      ' Counter for image naming
Public docPrefix As String       ' Document name prefix for image naming
Public docURL As String          ' Document URL for image processing

' Process document node based on its style type
' @param node: Document node with style information
' @return: Formatted content based on style type
Function PrintNodeStyle(ByRef node)
    Dim s As String : s = ""  ' Result string
    ' Handle different style types
    If node.name_ = STYLE_QUOT Then
        s = viewAdapter.Quote(node)  ' Format as blockquote
    ElseIf Len(node.name_) >= 5 And Left(node.name_, 5) = STYLE_CODE Then
        s = viewAdapter.Code(node)   ' Format as code block
    ElseIf Len(node.name_) >= 7 And Left(node.name_, 7) = STYLE_HEAD Then
        ' Process heading with potential bookmarks
        If node.children.Count > 0 Then
            Dim textPortion, enumPortion
            On Error Resume Next
            enumPortion = node.children(1).value.createEnumeration()
            If Err.Number = 0 Then
                Do While enumPortion.hasMoreElements()
                    textPortion = enumPortion.nextElement()
                    If textPortion.TextPortionType = "Text" Then
                        s = s & viewAdapter.Head(node)     ' Add heading text
                    ElseIf textPortion.TextPortionType = "Bookmark" Then
                        s = s & viewAdapter.Anchor(textPortion)  ' Add bookmark anchor
                    End If
                Loop
            Else
                s = s & viewAdapter.Head(node)  ' Fallback to simple heading
            End If
            On Error GoTo 0
        Else
            s = s & viewAdapter.Head(node)  ' Fallback to simple heading
        End If
    Else
        s = viewAdapter.ParaStyle(node)  ' Default paragraph style
    End If
    PrintNodeStyle = s
End Function

' Process LibreOffice paragraph object and extract all content
' @param oPara: LibreOffice paragraph object
' @param level: Nesting level for formatting
' @param lineNum: Optional line number for code blocks
' @return: Formatted paragraph content
Function PrintNodeParaLO(ByRef oPara, level As Long, Optional lineNum As Variant)
    ' LibreOffice service type constants
    Dim textGraphObj$ : textGraphObj$ = "com.sun.star.text.TextGraphicObject"
    Dim drawShape$ : drawShape$ = "com.sun.star.drawing.Shape"
    Dim textEmbObj$ : textEmbObj$ = "com.sun.star.text.TextEmbeddedObject"
    
    ' Process graphics anchored to paragraph (enumerate as TextContent)
    Dim contEnum : contEnum = _
        oPara.createContentEnumeration("com.sun.star.text.TextContent")
    Dim curContent, s As String : s = ""  ' Current content and result string
    
    ' Add line number prefix for code blocks - fix for newer LibreOffice versions
    If Not IsMissing(lineNum) Then
        If IsNumeric(lineNum) And lineNum > 0 Then
            s = s & Format_Num(CInt(lineNum)) & " "
        End If
    End If
    
    ' Process paragraph-anchored content
    Do While contEnum.hasMoreElements()
        curContent = contEnum.nextElement()           
        If curContent.supportsService(textGraphObj$) Then
            s = s & viewAdapter.Image(curContent)  ' Process paragraph-anchored images
        ElseIf curContent.supportsService(drawShape$) Then
            ' Drawing shapes anchored to paragraph (currently not processed)
        End If
    Loop
    
    ' Process character-anchored graphics and inline content
    ' These are enumerated as TextPortionType within the paragraph
    Dim textPortion, enumPortion : enumPortion = oPara.createEnumeration()
    ' Process each text portion in the paragraph
    Do While enumPortion.hasMoreElements()
        textPortion = enumPortion.nextElement()
        On Error Resume Next
        Dim portionType As String : portionType = CStr(textPortion.TextPortionType)
        On Error GoTo 0
        
        If portionType = "Text" Then
            ' Process text with formatting and hyperlinks
            If Not IsEmpty(textPortion.HyperLinkURL) And _
                textPortion.HyperLinkURL <> "" Then
			    s = s & viewAdapter.Link(textPortion)  ' Format as hyperlink
      	    ElseIf textPortion.CharWeight = com.sun.star.awt.FontWeight.BOLD Then
			    s = s & viewAdapter.FontDecorate(textPortion, "Bold")  ' Bold formatting
      	    ElseIf textPortion.CharPosture = com.sun.star.awt.FontSlant.ITALIC Then
			    s = s & viewAdapter.FontDecorate(textPortion, "Italic")  ' Italic formatting
      	    ElseIf textPortion.CharUnderline = com.sun.star.awt.FontUnderline.SINGLE Then
			    s = s & viewAdapter.FontDecorate(textPortion, "Underline")  ' Underline formatting
      	    ElseIf textPortion.CharStrikeout = com.sun.star.awt.FontStrikeout.SINGLE Then
			    s = s & viewAdapter.FontDecorate(textPortion, "Strikeout")  ' Strikethrough formatting
            Else
			    s = s & textPortion.String  ' Plain text
			End If
        ElseIf portionType = "Frame" Then
            ' Process inline frames (images, shapes, formulas)
            Dim framePortion, enumFrame
            enumFrame = textPortion.createContentEnumeration(textGraphObj$)
            Do While enumFrame.hasMoreElements()
                framePortion = enumFrame.nextElement()
                If framePortion.supportsService(textGraphObj$) Then
                    s = s & viewAdapter.InlineImage(framePortion)  ' Inline images
                ElseIf framePortion.supportsService(drawShape$) Then
                    ' Inline drawing shapes (currently not processed)
                ElseIf framePortion.supportsService(textEmbObj$) And _
                    framePortion.FrameStyleName = "Formula" Then
                    s = s & viewAdapter.Formula(framePortion.Component.Formula)  ' Math formulas
                End If
            Loop
        ElseIf portionType = "Bookmark" Then
            s = s & viewAdapter.Anchor(textPortion)  ' Process bookmarks as anchors
        End If
    Loop
    ' Apply final formatting based on paragraph type
    If oPara.NumberingIsNumber Then
        PrintNodeParaLO = viewAdapter.FormatList(oPara, s, level)  ' Format as list item
    ElseIf Not IsMissing(lineNum) Then
        If IsNumeric(lineNum) Then
            If CInt(lineNum) = 0 Then
                PrintNodeParaLO = viewAdapter.FormatPara(s, level, 0)  ' Code block without extra line break
            ElseIf CInt(lineNum) > 0 Then
                PrintNodeParaLO = s & "  " & CHR$(10)  ' Code line with line break
            Else
                PrintNodeParaLO = viewAdapter.FormatPara(s, level, 1)  ' Regular paragraph with line break
            End If
        Else
            PrintNodeParaLO = viewAdapter.FormatPara(s, level, 1)  ' Regular paragraph with line break
        End If
    Else
        PrintNodeParaLO = viewAdapter.FormatPara(s, level, 1)  ' Regular paragraph with line break
    End If
End Function

' Process paragraph node wrapper
' @param nodePara: Document paragraph node
' @param lineNum: Optional line number for code blocks
' @return: Formatted paragraph content
Function PrintNodePara(ByRef nodePara, Optional lineNum As Variant)
    If IsMissing(lineNum) Then
        PrintNodePara = PrintNodeParaLO(nodePara.value, nodePara.level)
        Exit Function
    End If
    PrintNodePara = PrintNodeParaLO(nodePara.value, nodePara.level, lineNum)
End Function

' Process table node and format as markdown table
' @param nodeTable: Document table node
' @return: Formatted markdown table
Function PrintNodeTable(ByRef nodeTable)
    ' Variables for table processing
    Dim oTable, oCell, oText, oEnum, oPar, t, r, c
    Dim nRow As Long, nCol As Long, Rows As Long, Colls As Long
    
    oTable = nodeTable.value : t = ""  ' Get LibreOffice table object
    Rows = oTable.getRows().getCount() - 1     ' Get row count (0-based)
    Colls = oTable.getColumns().getCount() - 1 ' Get column count (0-based)
    
    ' Process each row
    For nRow = 0 To Rows
        r = ""  ' Row content string
        ' Process each cell in the row
        For nCol = 0 To Colls
            On Error Resume Next
            oCell = oTable.getCellByPosition(nCol, nRow)  ' Get cell object
            If Err.Number = 0 Then
                On Error GoTo 0
                oText = oCell.getText()  ' Get cell text object
                c = ""  ' Cell content string
            Else
                On Error GoTo 0
                c = ""  ' Skip merged/invalid cells
                GoTo NextCell
            End If
            
            ' Process all paragraphs in the cell
            oEnum = oText.createEnumeration()
            Do While oEnum.hasMoreElements()
                oPar = oEnum.nextElement()
                If oPar.supportsService("com.sun.star.text.Paragraph") Then
                    c = c & PrintNodeParaLO(oPar, nodeTable.level + 3, 0)  ' Process cell paragraph
                End If
            Loop
NextCell:
            r = r & viewAdapter.FormatCell(c, nodeTable.level + 2, nCol, nRow)  ' Format cell
        Next
        t = t & viewAdapter.FormatRow(r, nodeTable.level + 1, nRow, Colls)  ' Format row
    Next
    PrintNodeTable = viewAdapter.FormatTable(t, nodeTable.level)  ' Format complete table
End Function

Function PrintTree(ByRef node, Optional ByRef props As Collection)
    Dim child, lineNum : lineNum = 0
    Dim s : s = ""
    ' Fix for newer LibreOffice versions - safe Collection parameter checking
    On Error Resume Next
    If Not IsMissing(props) Then
        If TypeName(props) = "Collection" Then
            If props("CodeLineNum") Then lineNum = 1
        End If
    End If
    On Error GoTo 0
    For Each child In node.children
        If child.type_ = NodeType.Section Then
            s = s & viewAdapter.Section(child)
        ElseIf child.type_ = NodeType.Style Then
            s = s & PrintNodeStyle(child)
        ElseIf child.type_ = NodeType.List Then
            s = s & viewAdapter.List(child)
        ElseIf child.type_ = NodeType.Paragraph Then
            If lineNum > 0 Then
                s = s & PrintNodePara(child, lineNum)
                lineNum = lineNum + 1
            Else
                s = s & PrintNodePara(child)
            End If
        ElseIf child.type_ = NodeType.Table Then
            s = s & PrintNodeTable(child)
        End If
    Next
    PrintTree = s
End Function

' Format number with leading zeros (minimum 2 digits)
' @param num: Number to format
' @return: Formatted number string
Private Function Format_Num(ByVal num As Long) As String
    If num < 10 Then
        Format_Num = "0" & CStr(num)
    Else
        Format_Num = CStr(num)
    End If
End Function

' Return a canonical image extension (including the leading dot) for a
' file name. Returns an empty string when the extension is not recognised.
' @param fileName: Image file name or URL
' @return: Canonical extension such as ".png" or ".svg"
Private Function GetKnownImageExtension(ByRef fileName As String) As String
    Dim lowerName As String : lowerName = LCase(fileName)
    Dim extensions As Variant : extensions = Array(".jpeg", ".jpg", ".png", ".gif", ".bmp", ".svg", ".tiff", ".tif", ".webp")
    Dim current As String
    Dim i As Long
    For i = 0 To UBound(extensions)
        current = extensions(i)
        If Len(lowerName) > Len(current) Then
            If Right(lowerName, Len(current)) = current Then
                If current = ".jpeg" Then
                    GetKnownImageExtension = ".jpg"
                ElseIf current = ".tiff" Then
                    GetKnownImageExtension = ".tif"
                Else
                    GetKnownImageExtension = current
                End If
                Exit Function
            End If
        End If
    Next i
    GetKnownImageExtension = ""
End Function

' Return the canonical extension for a MIME type, or an empty string when
' the MIME type is not a supported image format.
' @param mimeType: MIME type reported by the graphic object
' @return: Canonical extension including the leading dot, or ""
Private Function GetImageExtensionFromMimeType(ByRef mimeType As String) As String
    Select Case LCase(Trim(mimeType))
        Case "image/svg+xml"
            GetImageExtensionFromMimeType = ".svg"
        Case "image/png"
            GetImageExtensionFromMimeType = ".png"
        Case "image/jpeg", "image/jpg", "image/pjpeg"
            GetImageExtensionFromMimeType = ".jpg"
        Case "image/gif"
            GetImageExtensionFromMimeType = ".gif"
        Case "image/bmp", "image/x-ms-bmp"
            GetImageExtensionFromMimeType = ".bmp"
        Case "image/tiff"
            GetImageExtensionFromMimeType = ".tif"
        Case "image/webp"
            GetImageExtensionFromMimeType = ".webp"
        Case Else
            GetImageExtensionFromMimeType = ""
    End Select
End Function

' Return the image file extension that matches the supplied MIME type.
' Falls back to the original file name and then to ".png".
' @param mimeType: MIME type reported by the graphic object (may be empty)
' @param imageName: Original image URL or name used as a fallback
' @return: Canonical extension including the leading dot
Private Function GetImageExtension(ByRef mimeType As String, ByRef imageName As String) As String
    Dim ext As String : ext = GetImageExtensionFromMimeType(mimeType)
    If ext = "" Then ext = GetKnownImageExtension(imageName)
    If ext = "" Then ext = ".png"
    GetImageExtension = ext
End Function

' Generate document prefix from filename for image naming
' @param docURL: Document URL
' @return: Prefix string for image names
Private Function GenerateDocPrefix(ByRef docURL As String) As String
    Dim fileName As String : fileName = Mid(ConvertFromURL(docURL), InStrRev(ConvertFromURL(docURL), GetPathSeparator()) + 1)
    Dim dotPos As Long : dotPos = InStrRev(fileName, ".")
    If dotPos > 1 Then
        fileName = Left(fileName, dotPos - 1) ' Remove extension
    End If
    
    ' Split by separators and take first 4 chars from each word
    Dim words : words = Split(Replace(Replace(fileName, "_", " "), "-", " "), " ")
    Dim prefix As String : prefix = ""
    Dim i As Long
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then
            If Len(words(i)) >= 4 Then
                prefix = prefix & Left(words(i), 4) & "_"
            Else
                prefix = prefix & words(i) & "_"
            End If
        End If
    Next
    If Len(prefix) > 1 Then prefix = Left(prefix, Len(prefix) - 1) ' Remove trailing underscore
    GenerateDocPrefix = prefix
End Function

' Generate image folder name from document URL with robust extraction
' @param docURL: Document URL
' @return: Image folder name with pattern "img_" + source filename
Private Function GenerateImageFolderName(ByRef docURL As String) As String
    On Error Resume Next
    
    ' Enhanced filename extraction with multiple fallback methods
    Dim fileName As String
    
    ' Method 1: Standard ConvertFromURL
    fileName = ConvertFromURL(docURL)
    If fileName <> "" Then
        fileName = Mid(fileName, InStrRev(fileName, GetPathSeparator()) + 1)
    End If
    
    ' Method 2: Direct URL parsing if ConvertFromURL fails
    If fileName = "" Then
        fileName = docURL
        If InStr(fileName, "/") > 0 Then
            fileName = Mid(fileName, InStrRev(fileName, "/") + 1)
        End If
        If InStr(fileName, "\") > 0 Then
            fileName = Mid(fileName, InStrRev(fileName, "\") + 1)
        End If
    End If
    
    ' Method 3: Extract from file:// URL format
    If fileName = "" And Left(docURL, 7) = "file://" Then
        fileName = Mid(docURL, 8)
        fileName = Replace(fileName, "/", GetPathSeparator())
        fileName = Mid(fileName, InStrRev(fileName, GetPathSeparator()) + 1)
    End If
    
    ' Remove extension and create folder name
    Dim dotPos As Long : dotPos = InStrRev(fileName, ".")
    If dotPos > 1 Then
        fileName = Left(fileName, dotPos - 1)
    End If
    
    ' Fallback to generic name if all methods fail
    If fileName = "" Then fileName = "document"
    
    GenerateImageFolderName = "img_" & fileName
    On Error GoTo 0
End Function

' Extract and save image from LibreOffice graphic object
' @param imageObj: LibreOffice image object
' @param targetDir: Target directory path
' @param fileName: Target filename
' @return: True if extraction successful
Private Function ExtractImageFile(ByRef imageObj, ByRef targetDir As String, ByRef fileName As String, ByRef docURL As String) As Boolean
    On Error Resume Next
    Dim imgFolderName As String : imgFolderName = GenerateImageFolderName(docURL)
    Dim imgDir As String : imgDir = targetDir & imgFolderName
    Dim targetPath As String : targetPath = imgDir & GetPathSeparator() & fileName
    
    LogDebug "ExtractImageFile: imgDir=" & imgDir & ", targetPath=" & targetPath
    
    ' Create img directory using enhanced method
    If Not CreateDirectorySafe(imgDir) Then
        LogDebug "ERROR: Failed to create directory: " & imgDir
        ExtractImageFile = False
        Exit Function
    End If
    
    ' Method 1: Try GraphicProvider with proper MIME type detection
    Dim graphic : graphic = imageObj.Graphic
    If Not IsEmpty(graphic) Then
        ' Start from the extension already chosen for the target file so
        ' the exported bytes and the file name always agree.
        Dim mimeType As String : mimeType = ""
        Select Case GetKnownImageExtension(fileName)
            Case ".svg" : mimeType = "image/svg+xml"
            Case ".png" : mimeType = "image/png"
            Case ".jpg" : mimeType = "image/jpeg"
            Case ".gif" : mimeType = "image/gif"
            Case ".bmp" : mimeType = "image/bmp"
            Case ".tif" : mimeType = "image/tiff"
            Case ".webp" : mimeType = "image/webp"
        End Select
        If mimeType = "" Then mimeType = "image/png"

        Dim graphicType As String : graphicType = ""
        ' Prefer the MIME type reported by the graphic object
        On Error Resume Next
        graphicType = graphic.MimeType
        If graphicType <> "" Then
            ' Only trust formats that map to a known extension. For an
            ' unknown format request the MIME type implied by the target
            ' file name so the exported bytes keep the promised type.
            If GetImageExtensionFromMimeType(graphicType) <> "" Then
                mimeType = graphicType
            End If
        ElseIf imageObj.GraphicURL <> "" Then
            ' Determine MIME type from file extension
            Dim urlLower As String : urlLower = LCase(imageObj.GraphicURL)
            If InStr(urlLower, ".svg") > 0 Then
                mimeType = "image/svg+xml"
            ElseIf InStr(urlLower, ".jpg") > 0 Or InStr(urlLower, ".jpeg") > 0 Then
                mimeType = "image/jpeg"
            ElseIf InStr(urlLower, ".gif") > 0 Then
                mimeType = "image/gif"
            ElseIf InStr(urlLower, ".bmp") > 0 Then
                mimeType = "image/bmp"
            End If
        End If
        On Error GoTo 0
        
        ' Create GraphicProvider service
        Dim graphicProvider : graphicProvider = CreateUnoService("com.sun.star.graphic.GraphicProvider")
        
        If Not IsEmpty(graphicProvider) Then
            ' Set up export properties to preserve original format
            Dim exportProps(2) As New com.sun.star.beans.PropertyValue
            exportProps(0).Name = "URL"
            exportProps(0).Value = ConvertToURL(targetPath)
            exportProps(1).Name = "MimeType"
            exportProps(1).Value = mimeType
            
            ' Add quality setting for JPEG to prevent conversion
            If mimeType = "image/jpeg" Then
                exportProps(2).Name = "Quality"
                exportProps(2).Value = 95  ' High quality JPEG
            Else
                exportProps(2).Name = "Compression"
                exportProps(2).Value = 6   ' PNG compression
            End If
            
            On Error Resume Next
            ' Export the graphic
            graphicProvider.storeGraphic(graphic, exportProps())
            ExtractImageFile = (Err.Number = 0)
            LogDebug "ExtractImageFile GraphicProvider result: " & ExtractImageFile & ", MimeType: " & mimeType & ", Error: " & Err.Description
            On Error GoTo 0
            
            If ExtractImageFile Then Exit Function
        End If
    End If
    
    ' Method 2: Try alternative export using GraphicExportFilter with correct format
    On Error Resume Next
    Dim exportFilter : exportFilter = CreateUnoService("com.sun.star.drawing.GraphicExportFilter")
    If Not IsEmpty(exportFilter) And Not IsEmpty(graphic) Then
        Dim filterName As String
        Dim mediaType As String
        
        ' Set correct filter based on detected MIME type
        If mimeType = "image/jpeg" Then
            filterName = "JPEG"
            mediaType = "image/jpeg"
        ElseIf mimeType = "image/gif" Then
            filterName = "GIF"
            mediaType = "image/gif"
        ElseIf mimeType = "image/svg+xml" Then
            filterName = "SVG"
            mediaType = "image/svg+xml"
        Else
            filterName = "PNG"
            mediaType = "image/png"
        End If
        
        Dim filterProps(2) As New com.sun.star.beans.PropertyValue
        filterProps(0).Name = "URL"
        filterProps(0).Value = ConvertToURL(targetPath)
        filterProps(1).Name = "MediaType"
        filterProps(1).Value = mediaType
        filterProps(2).Name = "FilterName"
        filterProps(2).Value = filterName
        
        exportFilter.setSourceDocument(imageObj)
        exportFilter.filter(filterProps())
        ExtractImageFile = (Err.Number = 0)
        LogDebug "ExtractImageFile GraphicExportFilter result: " & ExtractImageFile & ", Filter: " & filterName & ", Error: " & Err.Description
        
        If ExtractImageFile Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    On Error GoTo 0
    
    ' Method 3: Try direct bitmap export for embedded images
    On Error Resume Next
    If Not IsEmpty(graphic) Then
        Dim bitmap : bitmap = graphic
        If Not IsEmpty(bitmap) Then
            ' Try to save as bitmap using different approach
            Dim graphicProvider2 : graphicProvider2 = CreateUnoService("com.sun.star.graphic.GraphicProvider")
            If Not IsEmpty(graphicProvider2) Then
                Dim bitmapProps(2) As New com.sun.star.beans.PropertyValue
                bitmapProps(0).Name = "URL"
                bitmapProps(0).Value = ConvertToURL(targetPath)
                bitmapProps(1).Name = "MimeType"
                ' Keep the exported bytes consistent with the file extension
                bitmapProps(1).Value = mimeType
                bitmapProps(2).Name = "Quality"
                bitmapProps(2).Value = 100
                
                graphicProvider2.storeGraphic(bitmap, bitmapProps())
                ExtractImageFile = (Err.Number = 0)
                LogDebug "ExtractImageFile Bitmap method result: " & ExtractImageFile & ", Error: " & Err.Description
            End If
        End If
    End If
    
    If Not ExtractImageFile Then
        LogDebug "ERROR: All extraction methods failed for embedded image"
    End If
    On Error GoTo 0
End Function

' Copy image file from external source to img folder
' @param sourceURL: Source image URL
' @param targetDir: Target directory path
' @param fileName: Target filename
' @return: True if copy successful
Private Function CopyImageFile(ByRef sourceURL As String, ByRef targetDir As String, ByRef fileName As String, ByRef docURL As String) As Boolean
    On Error Resume Next
    Dim imgFolderName As String : imgFolderName = GenerateImageFolderName(docURL)
    Dim imgDir As String : imgDir = targetDir & imgFolderName
    Dim targetPath As String : targetPath = imgDir & GetPathSeparator() & fileName
    
    LogDebug "CopyImageFile: sourceURL=" & sourceURL & ", imgDir=" & imgDir
    
    ' Create img directory using enhanced method
    If Not CreateDirectorySafe(imgDir) Then
        LogDebug "ERROR: Failed to create directory: " & imgDir
        CopyImageFile = False
        Exit Function
    End If
    
    ' Try multiple copy methods
    Dim sourcePath As String : sourcePath = ConvertFromURL(sourceURL)
    
    ' Method 1: Try FileSystemObject
    Dim fso : fso = CreateObject("Scripting.FileSystemObject")
    If Not IsEmpty(fso) And fso.FileExists(sourcePath) Then
        fso.CopyFile sourcePath, targetPath, True
        CopyImageFile = (Err.Number = 0)
        LogDebug "CopyImageFile FSO result: " & CopyImageFile
        If CopyImageFile Then Exit Function
    End If
    
    ' Method 2: Try LibreOffice SimpleFileAccess
    Dim fileAccess : fileAccess = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
    If Not IsEmpty(fileAccess) Then
        If fileAccess.exists(sourceURL) Then
            fileAccess.copy(sourceURL, ConvertToURL(targetPath))
            CopyImageFile = (Err.Number = 0)
            LogDebug "CopyImageFile SimpleFileAccess result: " & CopyImageFile
        End If
    End If
    
    On Error GoTo 0
End Function

' Process image with copying logic for embedded images
' @param imageObj: LibreOffice image object
' @param docURL: Document URL for determining target directory
' @return: Formatted markdown image string
Public Function ProcessImage(ByRef imageObj, ByRef docURL As String) As String
    ' Initialize document prefix if not set
    If docPrefix = "" Then docPrefix = GenerateDocPrefix(docURL)
    
    Dim altText As String : altText = IIf(imageObj.Title = "", "image", imageObj.Title)
    Dim imageName As String
    On Error Resume Next
    imageName = imageObj.Graphic.OriginURL
    If imageName = "" Then imageName = imageObj.GraphicURL
    On Error GoTo 0
    
    ' Check if image has a hyperlink URL (external link)
    Dim hasExternalLink As Boolean : hasExternalLink = False
    On Error Resume Next
    If imageObj.HyperLinkURL <> "" Then
        If Left(LCase(imageObj.HyperLinkURL), 4) = "http" Then
            hasExternalLink = True
            ProcessImage = "![" & altText & "](" & imageObj.HyperLinkURL & ")"
        End If
    End If
    On Error GoTo 0
    
    If hasExternalLink Then
        Exit Function
    End If
    
    ' Check if it's a remote URL in the image source itself
    If imageName <> "" And Left(LCase(imageName), 4) = "http" Then
        ProcessImage = "![" & altText & "](" & imageName & ")"
        Exit Function
    End If
    
    ' This is an embedded/local image - extract it
    imageCounter = imageCounter + 1
    
    ' Detect image format for proper filename extension
    Dim origMimeType As String : origMimeType = ""
    On Error Resume Next
    origMimeType = imageObj.Graphic.MimeType
    On Error GoTo 0
    Dim fileExt As String : fileExt = GetImageExtension(origMimeType, imageName)
    
    ' Generate filename based on requirements
    Dim fileName As String
    If imageObj.Name <> "" And imageObj.Name <> "Graphic1" And imageObj.Name <> "Image1" Then
        ' Use existing name if available and not default
        fileName = imageObj.Name
        ' Replace an existing image extension when it does not match the
        ' actual graphic format, otherwise append the detected extension
        Dim nameExt As String : nameExt = GetKnownImageExtension(fileName)
        If nameExt = "" Then
            fileName = fileName & fileExt
        ElseIf nameExt <> fileExt Then
            fileName = Left(fileName, Len(fileName) - Len(nameExt)) & fileExt
        End If
    Else
        ' Generate name with correct extension
        fileName = docPrefix & "_" & Format_Num(imageCounter) & fileExt
    End If
    
    Dim docDir As String : docDir = Left(ConvertFromURL(docURL), InStrRev(ConvertFromURL(docURL), GetPathSeparator()))
    
    ' Try to extract embedded image first, then try copying external file
    Dim success As Boolean : success = False
    If Not IsEmpty(imageObj.Graphic) Then
        success = ExtractImageFile(imageObj, docDir, fileName, docURL)
    End If
    
    If Not success And imageName <> "" Then
        success = CopyImageFile(imageName, docDir, fileName, docURL)
    End If
    
    ' Generate dynamic folder name for markdown reference
    Dim imgFolderName As String : imgFolderName = GenerateImageFolderName(docURL)
    Dim pathSep As String : pathSep = GetPathSeparator()
    ' Always return the markdown reference with relative path prefix
    ProcessImage = "![" & altText & "](" & "." & pathSep & imgFolderName & pathSep & fileName & ")"
End Function

' Create directory safely with multiple fallback methods
' @param dirPath: Directory path to create
' @return: True if directory exists or was created successfully
Private Function CreateDirectorySafe(ByRef dirPath As String) As Boolean
    On Error Resume Next
    
    ' Method 1: Check if directory already exists
    Dim fso : fso = CreateObject("Scripting.FileSystemObject")
    If Not IsEmpty(fso) Then
        If fso.FolderExists(dirPath) Then
            CreateDirectorySafe = True
            Exit Function
        End If
        
        ' Try to create using FSO
        fso.CreateFolder(dirPath)
        CreateDirectorySafe = (Err.Number = 0)
        If CreateDirectorySafe Then Exit Function
    End If
    
    ' Method 2: Try LibreOffice SimpleFileAccess
    Dim fileAccess : fileAccess = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
    If Not IsEmpty(fileAccess) Then
        Dim urlPath As String : urlPath = ConvertToURL(dirPath)
        If Not fileAccess.exists(urlPath) Then
            fileAccess.createFolder(urlPath)
            CreateDirectorySafe = (Err.Number = 0)
        Else
            CreateDirectorySafe = True
        End If
    End If
    
    On Error GoTo 0
End Function

' Debug logging function
' @param message: Message to log
' @param logFile: Optional log file path
Private Sub LogDebug(ByRef message As String, Optional ByRef logFile As String)
    ' In production, you might want to disable this or redirect to a file
    ' For now, we'll use a simple approach
    On Error Resume Next
    If logFile <> "" Then
        Dim fileNum As Integer : fileNum = FreeFile
        Open logFile For Append As #fileNum
        Print #fileNum, Now() & " - " & message
        Close #fileNum
    End If
    On Error GoTo 0
End Sub

' Generate the complete formatted output from document tree
' @return: Complete formatted document content
Public Function MakeView() As String
    MakeView = PrintTree(docTree)
End Function

