<!-- #include file="adovbs.inc" -->

<%

' 機能：ログを書き出す
' パラメタ：アプリケーションID
'			エラーファイル名（オプション）
'			エラー番号（オプション）
'			出力メッセージ（オプション）
' 戻り値：なし
Sub WriteLog(AppID,ErrFileName,ErrNo,Msg)
	Dim objErr
	Dim ErrMsg
	Dim objFS
	Dim objFile

	Set objErr = Server.CreateObject("BizCommon.Errors")
	If ErrFileName = "" Then
		'エラーファイル名がなければ省略時のファイルを使用
		objErr.FileName = Application("strErrFileName")
	Else
		objErr.FileName = ErrFileName
	End If
	If ErrNo <> "" Then
		'エラー番号があれば、対応するメッセージを取得
		ErrMsg = objErr.GetErrMsg(CStr(ErrNo))
	End If

	Set objFS = Server.CreateObject("Scripting.FileSystemObject")
	Set objFile = objFS.OpenTextFile(Application(AppID & "-LogFile"),8)
	'アプリケーションごとのログファイルに書き出す
	objFile.WriteLine(date & " " & time)
	If ErrNo <> "" Then
		objFile.WriteLine("エラー番号：" & ErrNo)
		objFile.WriteLine("エラー内容：" & Trim(ErrMsg))
	End If
	objFile.WriteLine(Msg)
	objFile.WriteLine("")
	objFile.Close
	Set objErr = Nothing
	Set objFS = Nothing
	Set objFile = Nothing
End Sub

' 機能：コネクションを取得する
' パラメタ：データベースサーバ名
'			データベース名
'			有効なコネクションを返すための変数
' 戻り値：コネクションのインデックス
Function GetDBConn(ServerName,DbName,UserID,DBConn)
	Dim i
	Dim Conn
	Dim cnt
	Dim ConnWK
	Dim ConnWKFlg
	Dim bFound
	Dim InuseConnIdx

	On Error Resume Next

	bFound = False
	ConnWK = Application(ServerName & "_" & DbName & "_" & UserID & "_Conn")
	ConnWKFlg = Application(ServerName & "_" & DbName & "_" & UserID & "_Conn_flg")
	If IsNull(ConnWK) Then
		Session("ErrorID") = "E00002"
		Session("ErrorMsg") = Application(ServerName & "_" & DbName & "_" & UserID & "_ConnStr")
		Exit Function
	End If
	cnt = UBound(ConnWK)
	For i = LBound(ConnWKFlg) to UBound(ConnWKFlg)
		If ConnWKFlg(i) = false then
			Set Conn = ConnWK(i)
			ConnWKFlg(i) = True
			bFound = True
			Exit for
		End If
	Next

	If Not bFound Then
		'空きがなかったら新たに作る
		ReDim Preserve ConnWK(cnt + 1)
		If Err.Number <> 0 Then
			Session("ErrorID") = "E00005"
			Exit Function
		End If
		ReDim Preserve ConnWKFlg(cnt + 1)
		Set ConnWK(cnt+1) = Server.CreateObject("adodb.connection")
		If IsObject(ConnWK(cnt+1)) = False Or IsNull(ConnWK(cnt+1)) Then
			Session("ErrorID") = "E00001"
			Exit Function
		End If
		ConnWK(cnt+1).Open Application(ServerName & "_" & DbName & "_" & UserID & "_ConnStr")
		If Err.Number <> 0 Then
			Session("ErrorID") = "E00002"
			Session("ErrorMsg") = Err.Description
			Exit Function
		End If
		Set Conn = ConnWK(cnt+1)
		ConnWKFlg(cnt+1) = True
		i = cnt+1
	End If

	If IsNull(Conn) Then
		Session("ErrorID") = "E00002"
		Exit Function
	End If

	Application(ServerName & "_" & DbName & "_" & UserID & "_Conn") = ConnWK
		If Err.Number <> 0 Then
			Session("ErrorID") = "E00002"
			Session("ErrorMsg") = Err.Description
			Exit Function
		End If
	Application(ServerName & "_" & DbName & "_" & UserID & "_Conn_flg") = ConnWKFlg

	'使用中のコネクションインデックスに追加
	Set InuseConnIdx = Session("InuseConnIdx")
	InuseConnIdx.Add i,ServerName & "_" & DbName & "_" & UserID & "_Conn_flg"
	Set Session("InuseConnIdx") = InuseConnIdx
	Set InuseConnIdx = Nothing

	Set DBConn = Conn
	GetDBConn = i
End Function

' 機能：コネクションを解放する
' パラメタ：データベースサーバ名
'			データベース名
'			コネクションのインデックス
' 戻り値：なし
Sub ResetDBConn(ServerName,DbName,UserID,i)
	Dim ConnWK
	Dim ConnWKFlg
	Dim InuseConnIdx

	ConnWK = Application(ServerName & "_" & DbName & "_" & UserID & "_Conn")
	ConnWKFlg = Application(ServerName & "_" & DbName & "_" & UserID & "_Conn_flg")

	ConnWKFlg(CInt(i)) = false
	Application(ServerName & "_" & DbName & "_" & UserID & "_Conn_flg") = ConnWKFlg

	'使用中のコネクションインデックスから削除
	Set InuseConnIdx = Session("InuseConnIdx")
	If InuseConnIdx.Exists(i) Then
		InuseConnIdx.Remove(i)
	End If
	Set Session("InuseConnIdx") = InuseConnIdx
	Set InuseConnIdx = Nothing

End Sub

' 機能：データベースサーバ名を取得する
' パラメタ：アプリケーションID
' 戻り値：データベースサーバ名
Function GetDBServerName(AppID)
	GetDBServerName = Application("objCBzXML").GetXValuebyDom("db",0,"dbServer",0,"",0,CStr(AppID))
End Function

' 機能：データベース名を取得する
' パラメタ：アプリケーションID
' 戻り値：データベース名
Function GetDBName(AppID)
	GetDBName = Application("objCBzXML").GetXValuebyDom("db",0,"dbName",0,"",0,CStr(AppID))
End Function

' 機能：データベースアカウントを取得する
' パラメタ：アプリケーションID
' 戻り値：アカウント
Function GetDBUser(AppID)
	GetDBUser = Application("objCBzXML").GetXValuebyDom("db",0,"dbUserID",0,"",0,CStr(AppID))
End Function
%>