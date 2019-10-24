<!-- MTempoControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: MTempoControl.asp
'*	機能概要		: ローカルアプリケーション通信用：MTempoからの要求を処理
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub cfMTempoControl()
'************************************************************************
'*	関数名			: Sub cfMTempoControl
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode			'企業CD
Dim xPostTenpoCode			'店舗CD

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
		xPostTenpoCode = CLng(Trim(Cstr(Request("TenpoCode"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "cfMTempoControl(MTempoControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMTempoByKey(xPostKigyoCode, xPostTenpoCode, xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMTempoByKey(MTempoControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		If xDataCnt = 1 Then
			Call csCreateMTempoXml(0, "SUCCESSFUL", xDataTbl)
		Else
			'マスタデータの取得失敗
			Call csCreateResultXml(1, Replace(MSG_ERR025,"{0}","M_店舗"))
			Exit Sub
		End If
		
		Call cfCloseDatabase
		
	End Select
	
End Sub

Function cfSelectMTempoByKey(ByVal vKigyoCd, ByVal vTempoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function cfSelectMTempoByKey
'*	機能概要		: M_店舗データの取得
'*	引数			: ByVal vKigyoCd:企業CD(IN)
'*					: ByVal vTempoCd:店舗CD(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
	
	cfSelectMTempoByKey = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[店舗ｶﾅ名称]"
	xStr = xStr & ",[組織上位CD]"
	xStr = xStr & ",[組織下位CD]"
	xStr = xStr & ",[業態CD]"
	xStr = xStr & ",[地区CD]"
	xStr = xStr & ",[店長名]"
	xStr = xStr & ",[所在地郵便番号]"
	xStr = xStr & ",[所在地1]"
	xStr = xStr & ",[所在地2]"
	xStr = xStr & ",[電話番号]"
	xStr = xStr & ",[FAX番号]"
	xStr = xStr & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[坪数]"
	xStr = xStr & ",[席数]"
	xStr = xStr & ",[賃貸料]"
	xStr = xStr & ",[店舗区分]"
	xStr = xStr & ",[FC区分]"
	xStr = xStr & ",[ﾒﾆｭｰ発注区分]"
	xStr = xStr & ",[自動発注区分]"
	xStr = xStr & ",[FCｵｰﾅｰ企業CD]"
	xStr = xStr & ",[FCｻﾞｰ企業CD]"
	xStr = xStr & ",[真FC区分]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM [M_店舗]"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	xStr = xStr & " AND 店舗CD = " & vTempoCd
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	cfSelectMTempoByKey = True
	
End Function

Sub csCreateMTempoXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl())
'************************************************************************
'*	関数名			: Sub csCreateMTempoXml
'*	機能概要		: 返却XML作成処理
'*	引数			: ByVal vResultCd:結果コード(IN)
'*					: ByVal vDetail:結果詳細(IN)
'*					: ByVal vListTbl():データリスト(IN)
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<MTempo>")
		Response.Write("<KigyoCode>" & Cstr(vListTbl(0, 0)) & "</KigyoCode>")
		Response.Write("<TenpoCode>" & Cstr(vListTbl(1, 0)) & "</TenpoCode>")
		Response.Write("<TenpoName>")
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
		Response.Write("</TenpoName>")
		Response.Write("</MTempo>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
