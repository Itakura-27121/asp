<%

Private Sub DealWithAppAccess(Folder)

  Dim ErrorID
  Dim ErrorMsg
  Dim strNext

  If Not CheckAppAccess(Session("EmployeeID"),MyAppName) Then
  ' GetAppName に各アプリケーションのアプリケーションIDを設定してください

	'アクセス権がない場合
	ErrorID = Session("ErrorID")
	ErrorMsg = Session("ErrorMsg")
	Session("ErrorID") = ""
	Session("ErrorMsg") = ""

	Session("ReturnURL") = Application(MyAppID & "StartURL")
	if Application("portal") = "" then
		' ***** ポータルがない場合各APのログオン画面のURLを指定 下記は基本テンプレートの場
		strNext = Folder & Application(MyAppID & "NinshoURL") & "?errMsg=" & ErrorMsg
	else
		'ポータルがある場合ポータルのログオン画面のURLを表示する"
		Response.Write "<HTML><HEAD>" & vbCrLf
		Response.Write "<meta http-equiv=""Content-Type"" content=""text/html; charset=shift_jis"">" & vbCrLf
		Response.Write "<TITLE>アクセスエラー</TITLE>" & vbCrLf
		Response.Write "</HEAD>" & vbCrLf
		Response.Write "<BODY>" & vbCrLf
		Response.Write "<b>「" & MyAppName & "」</b><br><br>" &  vbCrLf
		Response.Write "このアプリケーションに対するアクセスが許可されていません<br><br>" &  vbCrLf
		Response.Write "<a href = """ & Application("portal") & """>メニューに戻る</a></br>" & vbCrLf
		Response.Write "</BODY></HTML>" & vbCrLf
		Response.End

	end if
	
	Response.Write "<HTML><HEAD>" & vbCrLf
	Response.Write "<meta http-equiv=""Content-Type"" content=""text/html; charset=shift_jis"">" & vbCrLf
	Response.Write "<TITLE></TITLE>" & vbCrLf
	Response.Write "<SCRIPT Language=""JavaScript"">" & vbCrLf
	Response.Write "<!--" & vbCrLf
	Response.Write "function redirect(){" & vbCrLf
	Response.Write "	parent.location.href=""" & strNext & """" & vbCrLf
	Response.Write "}" & vbCrLF
	Response.Write "// -->" & vbCrLf
	Response.Write "</SCRIPT>" & vbCrLf
	Response.Write "</HEAD><BODY onLoad=""redirect();"">" & vbCrLf
	Response.Write "</BODY></HTML>"
	Response.End
	
  End If
End Sub

%>
