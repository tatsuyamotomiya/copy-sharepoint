# copy-sharepoint

ローカルファイルをSharePointにコピーするVBAサンプルです。

## 追加ファイル

- `CopySharePoint.bas`
- `CopySharePointCli.vbs`
- `run-copy-sharepoint.bat`

## 使い方

1. Excel/AccessなどのVBAエディタで `CopySharePoint.bas` をインポート
2. SharePointサイトへブラウザまたはエクスプローラーで一度アクセスして、認証済み状態にする
3. マクロを実行

```vb
Sub Example()
	Call CopyLocalFileToSharePoint( _
		"C:\\Temp\\sample.pdf", _
		"\\\\contoso.sharepoint.com@SSL\\DavWWWRoot\\sites\\Sales\\Shared Documents\\Reports" _
	)
End Sub
```

URL指定のヘルパーも使えます。

```vb
Sub ExampleByUrl()
	Call CopyLocalFileToSharePointByUrl( _
		"C:\\Temp\\sample.pdf", _
		"https://contoso.sharepoint.com/sites/Sales", _
		"Shared Documents/Reports" _
	)
End Sub
```

## 注意点

- この実装はWebDAVパス経由でコピーします。
- 組織のポリシーでWebDAVが無効な場合は動作しません。
- 上書きコピー（overwrite=true相当）です。

## バッチファイルから実行

`run-copy-sharepoint.bat` の先頭変数を環境に合わせて編集して実行してください。

```bat
run-copy-sharepoint.bat
```

直接実行する場合は以下です。

```bat
cscript //nologo CopySharePointCli.vbs "C:\\Temp\\sample.pdf" "https://contoso.sharepoint.com/sites/Sales" "Shared Documents/Reports"
```

またはWebDAVパスを直接渡すこともできます。

```bat
cscript //nologo CopySharePointCli.vbs "C:\\Temp\\sample.pdf" "\\\\contoso.sharepoint.com@SSL\\DavWWWRoot\\sites\\Sales\\Shared Documents\\Reports"
```