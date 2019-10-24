<!-- ChangePassWordControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: ChangePassWordControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：ChangePassWordからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'************************************************************************

Sub afChangePassWordControl()
'************************************************************************
'*  関数名　　　: Sub afChangePassWordControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim xPostPassWord	'変換前パスワード

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostPassWord = CStr(Trim(Cstr(Request("PassWord"))))

		'XMLの書き出し
		Call asCreateChangePassWordXml(xPostPassWord)
		
	End Select
	
End Sub
%>

<%
Sub asCreateChangePassWordXml(ByVal vPassWord)
'************************************************************************
'*  関数名　　: Sub asCreateChangePassWordXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vPassWord : 変換前パスワード
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim xPassWordString
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(0, "SUCCESSFUL")
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<ChangePassWord>")
		
		'変換前パスワード
		Response.Write("<BeforePassWord>")
		If vPassWord <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText vPassWord
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</BeforePassWord>")
		'変換後パスワード
		xPassWordString = cfMakeKobetsuJoho(vPassWord)
		Response.Write("<AfterPassWord>")
		If xPassWordString <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText xPassWordString
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</AfterPassWord>")

		Response.Write("</ChangePassWord>")
		
		Stream.Close
		Set Stream = Nothing

	Response.Write("</Result>")
	
End Sub
%>
