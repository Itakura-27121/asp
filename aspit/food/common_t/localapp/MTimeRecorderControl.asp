<!-- MTimeRecorderControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: MTimeRecorderControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：MTimeRecorderからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub cfMTimeRecorderControl()
'************************************************************************
'*  関数名　　　: Sub cfMTimeRecorderControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode	'企業CD
Dim xPostTenpoCode	'店舗CD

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
		xPostKigyoCode = CLng(Trim(Cstr(Request("KigyoCode"))))
		xPostTenpoCode = CLng(Trim(CStr(Request("TenpoCode"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfMTimeRecorderControl(MTimeRecorderControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMTimeRecorder(xPostKigyoCode, xPostTenpoCode, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMTimeRecorder(MTimeRecorderControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		If xDataCnt <> 0 Then
			'XML作成
			Call csCreateMTimeRecorderXml(0, "SUCCESSFUL", xDataTbl)
		Else
			'マスタデータの取得失敗
			Call csCreateResultXml(1, Replace(MSG_ERR025,"{0}","M_ﾀｲﾑﾚｺｰﾀﾞｰ"))
			Exit Sub
		End If
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function cfSelectMTimeRecorder(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function cfSelectMTimeRecorder()
'*  機能概要　: M_ﾀｲﾑﾚｺｰﾀﾞｰのデータ取得
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTempoCd   : 店舗CD
'*  　　　　　: rListTbl() : リストデータ
'*  　　　　　: rListCnt   : 検索結果レコード数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
	
	cfSelectMTimeRecorder = False
	
	'データ取得
	Select Case cfGetTimeRecorderMaster(vKigyoCd, vTenpoCd, rListCnt, rListTbl)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfSelectMTimeRecorder = True
	
End Function
%>

<%
Sub csCreateMTimeRecorderXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl())
'************************************************************************
'*  関数名　　: Sub csCreateMTimeRecorderXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd  : 結果コード
'*  　　　　　: vDetail    : 結果詳細
'*  　　　　　: vListTbl() : 出勤者情報テーブル
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<MTimeRecorder>")
		
		'従業員表示区分
		Response.Write("<JugyouinHyoujiKubun>" & Cstr(vListTbl(0, 0)) & "</JugyouinHyoujiKubun>")
		'個人認証方式フラグ
		Response.Write("<PersonalMethodFlag>" & Cstr(vListTbl(1, 0)) & "</PersonalMethodFlag>")
		'入店ﾎﾞﾀﾝ名称
		Response.Write("<NyutenButtonName>")
		If vListTbl(2, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(2, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</NyutenButtonName>")
		'退店ﾎﾞﾀﾝ名称
		Response.Write("<TaitenButtonName>")
		If vListTbl(2, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(3, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</TaitenButtonName>")
		'入店ﾎﾞﾀﾝ表示区分
		Response.Write("<NyutenButtonDisplayKubun>" & Cstr(vListTbl(4, 0)) & "</NyutenButtonDisplayKubun>")
		'退店ﾎﾞﾀﾝ表示区分
		Response.Write("<TaitenButtonDisplayKubun>" & Cstr(vListTbl(5, 0)) & "</TaitenButtonDisplayKubun>")
		'ｶｳﾝﾄ1表示区分
		Response.Write("<Count1ButtonDisplayKubun>" & Cstr(vListTbl(6, 0)) & "</Count1ButtonDisplayKubun>")
		'ｶｳﾝﾄ2表示区分
		Response.Write("<Count2ButtonDisplayKubun>" & Cstr(vListTbl(7, 0)) & "</Count2ButtonDisplayKubun>")
		'ｶｳﾝﾄ3表示区分
		Response.Write("<Count3ButtonDisplayKubun>" & Cstr(vListTbl(8, 0)) & "</Count3ButtonDisplayKubun>")
		'WEB画面ｻｲｽﾞ区分
		Response.Write("<WebDisplaySizeKubun>" & Cstr(vListTbl(9, 0)) & "</WebDisplaySizeKubun>")

		Response.Write("</MTimeRecorder>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
