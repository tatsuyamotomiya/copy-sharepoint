Attribute VB_Name = "CopySharePoint"
Option Explicit

' ローカルファイルをSharePoint(WebDAV)へコピーする
' 例:
'   Call CopyLocalFileToSharePoint(
'       "C:\\Temp\\sample.pdf", _
'       "\\\\contoso.sharepoint.com@SSL\\DavWWWRoot\\sites\\Sales\\Shared Documents\\Reports"
'   )
Public Sub CopyLocalFileToSharePoint(ByVal localFilePath As String, ByVal sharePointFolderWebDavPath As String)
    Dim fso As Object
    Dim fileName As String
    Dim destinationPath As String

    ValidateInputs localFilePath, sharePointFolderWebDavPath

    Set fso = CreateObject("Scripting.FileSystemObject")
    fileName = fso.GetFileName(localFilePath)
    destinationPath = BuildDestinationPath(sharePointFolderWebDavPath, fileName)

    If Not fso.FolderExists(sharePointFolderWebDavPath) Then
        Err.Raise vbObjectError + 1002, "CopyLocalFileToSharePoint", _
                  "SharePointフォルダにアクセスできません: " & sharePointFolderWebDavPath & vbCrLf & _
                  "事前にエクスプローラーでSharePointを開いてサインイン状態を確認してください。"
    End If

    ' 上書きコピー (True = overwrite)
    fso.CopyFile localFilePath, destinationPath, True

    MsgBox "コピー完了: " & destinationPath, vbInformation
End Sub

' SharePoint URLからWebDAVパスを作ってコピーするヘルパー
' 例:
'   siteUrl: https://contoso.sharepoint.com/sites/Sales
'   libraryRelativePath: Shared Documents/Reports
Public Sub CopyLocalFileToSharePointByUrl( _
    ByVal localFilePath As String, _
    ByVal siteUrl As String, _
    ByVal libraryRelativePath As String)

    Dim webDavFolder As String
    webDavFolder = SharePointUrlToWebDavFolder(siteUrl, libraryRelativePath)

    CopyLocalFileToSharePoint localFilePath, webDavFolder
End Sub

Private Sub ValidateInputs(ByVal localFilePath As String, ByVal sharePointFolderWebDavPath As String)
    Dim fso As Object

    If Len(Trim$(localFilePath)) = 0 Then
        Err.Raise vbObjectError + 1000, "CopyLocalFileToSharePoint", "localFilePathが空です。"
    End If

    If Len(Trim$(sharePointFolderWebDavPath)) = 0 Then
        Err.Raise vbObjectError + 1001, "CopyLocalFileToSharePoint", "sharePointFolderWebDavPathが空です。"
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(localFilePath) Then
        Err.Raise vbObjectError + 1003, "CopyLocalFileToSharePoint", "ローカルファイルが見つかりません: " & localFilePath
    End If
End Sub

Private Function BuildDestinationPath(ByVal folderPath As String, ByVal fileName As String) As String
    If Right$(folderPath, 1) = "\\" Then
        BuildDestinationPath = folderPath & fileName
    Else
        BuildDestinationPath = folderPath & "\\" & fileName
    End If
End Function

Private Function SharePointUrlToWebDavFolder(ByVal siteUrl As String, ByVal libraryRelativePath As String) As String
    Dim normalizedUrl As String
    Dim urlWithoutProtocol As String
    Dim host As String
    Dim sitePath As String
    Dim slashPos As Long
    Dim normalizedLibraryPath As String

    normalizedUrl = Trim$(siteUrl)
    If LCase$(Left$(normalizedUrl, 8)) = "https://" Then
        urlWithoutProtocol = Mid$(normalizedUrl, 9)
    ElseIf LCase$(Left$(normalizedUrl, 7)) = "http://" Then
        urlWithoutProtocol = Mid$(normalizedUrl, 8)
    Else
        Err.Raise vbObjectError + 1004, "SharePointUrlToWebDavFolder", "siteUrlはhttp(s) URLを指定してください。"
    End If

    slashPos = InStr(1, urlWithoutProtocol, "/")
    If slashPos = 0 Then
        host = urlWithoutProtocol
        sitePath = ""
    Else
        host = Left$(urlWithoutProtocol, slashPos - 1)
        sitePath = Mid$(urlWithoutProtocol, slashPos)
    End If

    normalizedLibraryPath = Replace(Trim$(libraryRelativePath), "/", "\\")
    If Left$(normalizedLibraryPath, 1) = "\\" Then
        normalizedLibraryPath = Mid$(normalizedLibraryPath, 2)
    End If

    SharePointUrlToWebDavFolder = "\\\\" & host & "@SSL\\DavWWWRoot" & sitePath & "\\" & normalizedLibraryPath
End Function
