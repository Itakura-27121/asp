<!-- SaveMShainPassWordControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: SaveMShainPassWordControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：SaveMShainPassWordからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub afSaveMShainPassWordControl()
'************************************************************************
'*  関数名　　　: Sub afSaveMShainPassWordControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode		'企業CD
Dim xPostJugyouinCode	'従業員CD
Dim xPostPassWord		'パスワード
Dim xPostUserID			'ユーザID

Dim xDataTbl()
Dim xDataCnt

Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode    = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostJugyouinCode = CLng(Trim(CStr(Request("JugyouinCode"))))
		xPostPassWord     = CStr(Trim(CStr(Request("PassWord"))))
		xPostUserID       = CStr(Trim(CStr(Request("UserID"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "afSaveMShainPassWordControl(SaveMShainPassWordControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'パスワードの登録処理
		If Not(cfUpdateJugyouinPassWord(xPostKigyoCode, xPostJugyouinCode, xPostPassWord, xPostUserID)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectSaveMShainPassWord(SaveMShainPassWordControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの書き出し
		Call asCreateSaveMShainPassWordXml()
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Sub asCreateSaveMShainPassWordXml()
'************************************************************************
'*  関数名　　: Sub asCreateSaveMShainPassWordXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(0, "SUCCESSFUL")
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<SaveMShainPassWord>")
		
		'結果フラグ
		Response.Write("<ResultFlag>" & Cstr(1) & "</ResultFlag>")

		Response.Write("</SaveMShainPassWord>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
