Option Explicit

' Usage:
'   cscript //nologo CopySharePointCli.vbs <localFilePath> <sharePointWebDavFolder>
'   cscript //nologo CopySharePointCli.vbs <localFilePath> <siteUrl> <libraryRelativePath>

Dim argCount
argCount = WScript.Arguments.Count

If argCount <> 2 And argCount <> 3 Then
    ShowUsage
    WScript.Quit 1
End If

Dim localFilePath
localFilePath = WScript.Arguments(0)

Dim destinationFolder
If argCount = 2 Then
    destinationFolder = WScript.Arguments(1)
Else
    destinationFolder = SharePointUrlToWebDavFolder(WScript.Arguments(1), WScript.Arguments(2))
End If

On Error Resume Next
CopyLocalFileToSharePoint localFilePath, destinationFolder
If Err.Number <> 0 Then
    WScript.Echo "ERROR: " & Err.Description
    WScript.Quit 2
End If
On Error GoTo 0

WScript.Echo "SUCCESS: copied to " & destinationFolder
WScript.Quit 0

Sub CopyLocalFileToSharePoint(ByVal localPath, ByVal sharePointFolderWebDavPath)
    Dim fso
    Dim fileName
    Dim destinationPath

    ValidateInputs localPath, sharePointFolderWebDavPath

    Set fso = CreateObject("Scripting.FileSystemObject")
    fileName = fso.GetFileName(localPath)
    destinationPath = BuildDestinationPath(sharePointFolderWebDavPath, fileName)

    If Not fso.FolderExists(sharePointFolderWebDavPath) Then
        Err.Raise vbObjectError + 1002, "CopyLocalFileToSharePoint", _
                  "SharePoint folder is not accessible: " & sharePointFolderWebDavPath & vbCrLf & _
                  "Open SharePoint in Explorer first and ensure sign-in is completed."
    End If

    fso.CopyFile localPath, destinationPath, True
End Sub

Sub ValidateInputs(ByVal localPath, ByVal sharePointFolderWebDavPath)
    Dim fso

    If Len(Trim(localPath)) = 0 Then
        Err.Raise vbObjectError + 1000, "CopyLocalFileToSharePoint", "localFilePath is empty."
    End If

    If Len(Trim(sharePointFolderWebDavPath)) = 0 Then
        Err.Raise vbObjectError + 1001, "CopyLocalFileToSharePoint", "sharePointFolderWebDavPath is empty."
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(localPath) Then
        Err.Raise vbObjectError + 1003, "CopyLocalFileToSharePoint", "Local file not found: " & localPath
    End If
End Sub

Function BuildDestinationPath(ByVal folderPath, ByVal fileName)
    If Right(folderPath, 1) = "\\" Then
        BuildDestinationPath = folderPath & fileName
    Else
        BuildDestinationPath = folderPath & "\\" & fileName
    End If
End Function

Function SharePointUrlToWebDavFolder(ByVal siteUrl, ByVal libraryRelativePath)
    Dim normalizedUrl
    Dim urlWithoutProtocol
    Dim host
    Dim sitePath
    Dim normalizedSitePath
    Dim slashPos
    Dim normalizedLibraryPath

    normalizedUrl = Trim(siteUrl)
    If LCase(Left(normalizedUrl, 8)) = "https://" Then
        urlWithoutProtocol = Mid(normalizedUrl, 9)
    ElseIf LCase(Left(normalizedUrl, 7)) = "http://" Then
        urlWithoutProtocol = Mid(normalizedUrl, 8)
    Else
        Err.Raise vbObjectError + 1004, "SharePointUrlToWebDavFolder", "siteUrl must be an http(s) URL."
    End If

    slashPos = InStr(1, urlWithoutProtocol, "/")
    If slashPos = 0 Then
        host = urlWithoutProtocol
        sitePath = ""
    Else
        host = Left(urlWithoutProtocol, slashPos - 1)
        sitePath = Mid(urlWithoutProtocol, slashPos)
    End If

    normalizedSitePath = Replace(sitePath, "/", "\\")

    normalizedLibraryPath = UrlDecodeUtf8(Trim(libraryRelativePath))
    normalizedLibraryPath = Replace(normalizedLibraryPath, "/", "\\")
    If Left(normalizedLibraryPath, 1) = "\\" Then
        normalizedLibraryPath = Mid(normalizedLibraryPath, 2)
    End If

    SharePointUrlToWebDavFolder = "\\\\" & host & "@SSL\\DavWWWRoot" & normalizedSitePath & "\\" & normalizedLibraryPath
End Function

Function UrlDecodeUtf8(ByVal encodedText)
    Dim i
    Dim c
    Dim hexPair
    Dim hexText

    hexText = ""

    i = 1
    Do While i <= Len(encodedText)
        c = Mid(encodedText, i, 1)

        If c = "%" And i + 2 <= Len(encodedText) Then
            hexPair = Mid(encodedText, i + 1, 2)
            If IsHexPair(hexPair) Then
                hexText = hexText & UCase(hexPair)
                i = i + 3
            Else
                hexText = hexText & ToHexByte(AscW(c) And &HFF)
                i = i + 1
            End If
        ElseIf c = "+" Then
            hexText = hexText & "20"
            i = i + 1
        Else
            hexText = hexText & ToHexByte(AscW(c) And &HFF)
            i = i + 1
        End If
    Loop

    If Len(hexText) = 0 Then
        UrlDecodeUtf8 = ""
        Exit Function
    End If

    UrlDecodeUtf8 = Utf8HexToString(hexText)
End Function

Function ToHexByte(ByVal value)
    Dim h
    h = Hex(value And &HFF)
    If Len(h) = 1 Then
        h = "0" & h
    End If
    ToHexByte = h
End Function

Function IsHexPair(ByVal text)
    If Len(text) <> 2 Then
        IsHexPair = False
        Exit Function
    End If

    IsHexPair = IsHexChar(Mid(text, 1, 1)) And IsHexChar(Mid(text, 2, 1))
End Function

Function IsHexChar(ByVal c)
    Dim code
    code = AscW(UCase(c))
    IsHexChar = (code >= 48 And code <= 57) Or (code >= 65 And code <= 70)
End Function

Function Utf8HexToString(ByVal hexText)
    Dim dom
    Dim node
    Dim bytes
    Dim stream

    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    Set node = dom.createElement("bytes")
    node.DataType = "bin.hex"
    node.Text = hexText
    bytes = node.nodeTypedValue

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2
    stream.Charset = "utf-8"
    Utf8HexToString = stream.ReadText
    stream.Close
End Function

Sub ShowUsage()
    WScript.Echo "Usage:"
    WScript.Echo "  cscript //nologo CopySharePointCli.vbs <localFilePath> <sharePointWebDavFolder>"
    WScript.Echo "  cscript //nologo CopySharePointCli.vbs <localFilePath> <siteUrl> <libraryRelativePath>"
End Sub
