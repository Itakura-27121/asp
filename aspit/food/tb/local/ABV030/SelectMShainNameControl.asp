<!-- SelectMShainNameControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: SelectMShainNameControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：SelectMShainNameからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub afSelectMShainNameControl()
'************************************************************************
'*  関数名　　　: Sub afSelectMShainNameControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
'POST値
Dim xPostKigyoCode		'企業CD
Dim xPostJugyouinCode	'従業員CD
'データ取得用
Dim xDataTbl()
Dim xDataCnt
'エラーログ用
Dim xErrorMessage
Dim xErrorDetail
Dim xLogName
	xLogName = P_CON_LOG_NAME_LOCALAPP
	

	Select Case CInt(Trim(Cstr(Request("RequestCode"))))
	Case 0
		'データ要求処理
		
		'POSTされた値を取得
		xPostKigyoCode    = CLng(Trim(CStr(Request("KigyoCode"))))
		xPostJugyouinCode = CLng(Trim(CStr(Request("JugyouinCode"))))

		'DB接続
		If Not(cfConnectDatabase) Then
			'エラーログ
			xErrorDetail = "afSelectMShainNameControl(SelectMShainNameControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			'エラーメッセージXML
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If

		'データの取得
		If Not(afSearchJugyouinNameData(xPostKigyoCode, xPostJugyouinCode, xDataTbl, xDataCnt)) Then
			'エラーログ
			xErrorDetail = "afSearchJugyouinNameData(SelectMShainNameControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			'エラーメッセージXML
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの作成
		Call asCreateSelectMShainNameXml(0, "SUCCESSFUL", xDataTbl, xDataCnt)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function afSearchJugyouinNameData(ByVal vKigyoCd, ByVal vJugyouinCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function afSearchJugyouinNameData()
'*  機能概要　: 検索社員の社員・静紋データ取得
'*  引数　　　: vKigyoCd    : 企業CD
'*  　　　　　: vJugyouinCd : 従業員CD
'*  　　　　　: rListTbl()  : 社員情報テーブル
'*  　　　　　: rListCnt    : 社員情報数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xToday

	afSearchJugyouinNameData = False

	xSql = ""
	xSql = xSql & " SELECT M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE M_社員.企業CD = " & vKigyoCd
	xSql = xSql & "    AND M_社員.社員CD = " & vJugyouinCd
	Select Case cfMkArraySearchData(xSql, rListCnt, rListTbl, False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Erase rListTbl
			rListCnt = 0
		Case Else
			'SQL_SUCCESS
	End Select
	
	afSearchJugyouinNameData = True
	
End Function
%>

<%
Sub asCreateSelectMShainNameXml(ByVal vResultCd, ByVal vDetail, _
                           ByVal vListTbl(), ByVal vListCnt)
'************************************************************************
'*  関数名　　: Sub asCreateSelectMShainNameXml()
'*  機能概要　: 検索社員の社員・静紋データ取得 返却XML作成処理
'*  引数　　　: vResultCd  : 結果コード
'*  　　　　　: vDetail    : 結果詳細
'*  　　　　　: vListTbl() : 社員情報テーブル
'*  　　　　　: vListCnt   : 社員情報総数
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim Stream
Dim xIdx
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)

		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open

		Response.Write("<SelectMShainName>")

		'社員CD
		Response.Write("<ShainCode>" & Cstr(vListTbl(0, 0)) & "</ShainCode>")
		'氏名
		Response.Write("<ShainName>")
		If vListTbl(1, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(1, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</ShainName>")

		Response.Write("</SelectMShainName>")

		Stream.Close
		Set Stream = Nothing

	Response.Write("</Result>")
	
End Sub
%>