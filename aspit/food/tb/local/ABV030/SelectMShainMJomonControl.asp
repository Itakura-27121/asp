<!-- SelectMShainMJomonControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: SelectMShainMJomonControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：SelectMShainMJomonからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************

Sub afSelectMShainMJomonControl()
'************************************************************************
'*  関数名　　　: Sub afSelectMShainMJomonControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.3.27 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
'POST値
Dim xPostKigyoCode		'企業CD
Dim xPostTenpoCode		'店舗CD
Dim xPostJugyouinCode	'従業員CD
Dim xPostFcKigyoCd		'勤怠基本マスタ用企業CD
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
		xPostTenpoCode    = CLng(Trim(CStr(Request("TenpoCode"))))
		xPostJugyouinCode = CLng(Trim(CStr(Request("JugyouinCode"))))
		xPostFcKigyoCd    = CLng(Trim(CStr(Request("FcKigyoCode"))))

		'DB接続
		If Not(cfConnectDatabase) Then
			'エラーログ
			xErrorDetail = "afSelectMShainMJomonControl(SelectMShainMJomonControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			'エラーメッセージXML
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If

		'データの取得
		If Not(afSearchJugyouinJomonData(xPostKigyoCode, xPostTenpoCode, xPostFcKigyoCd, xPostJugyouinCode, _
		                                 xDataTbl, xDataCnt)) Then
			'エラーログ
			xErrorDetail = "afSearchJugyouinJomonData(SelectMShainMJomonControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			'エラーメッセージXML
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの作成
		Call asCreateSelectMShainMJomonXml(0, "SUCCESSFUL", xDataTbl, xDataCnt)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function afSearchJugyouinJomonData(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vFcKigyoCd, ByVal vJugyouinCd, _
                                   ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function afSearchJugyouinJomonData()
'*  機能概要　: 検索社員の社員・静紋データ取得
'*  引数　　　: vKigyoCd    : 企業CD
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vFcKigyoCd  : 勤怠基本マスタ取得用企業CD
'*  　　　　　: vJugyouinCd : 従業員CD
'*  　　　　　: rListTbl()  : 社員情報テーブル
'*  　　　　　: rListCnt    : 社員情報数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.3.27 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xToday

	afSearchJugyouinJomonData = False

	'本日日付を取得
	Select Case cfGetKintaiToday(vFcKigyoCd, xToday)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Exit Function
	End Select

	xSql = ""
	xSql = xSql & " SELECT M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , ISNULL(M_静紋.KeyCD, 0) AS KeyCD "
	xSql = xSql & "      , M_静紋.静紋CD "
	xSql = xSql & "   FROM ( "
	xSql = xSql & "        SELECT DISTINCT M_社員.* "
	xSql = xSql & "          FROM M_社員 "
	xSql = xSql & "          LEFT JOIN M_従業員別応援先店舗 "
	xSql = xSql & "            ON M_社員.企業CD = M_従業員別応援先店舗.企業CD "
	xSql = xSql & "           AND M_社員.社員CD = M_従業員別応援先店舗.社員CD "
	xSql = xSql & "         WHERE M_社員.企業CD = " & vKigyoCd
	xSql = xSql & "           AND M_社員.入社年月日 <= '" & DateAdd("d", 7, xToday) & "'"
	xSql = xSql & "           AND (  M_社員.退社年月日 >= '" & DateAdd("d", -7, xToday) & "'"
	xSql = xSql & "               OR M_社員.退社年月日 = '' ) "
	xSql = xSql & "           AND (  CASE WHEN M_社員.新店舗開始日 > '" & xToday & "'"
	xSql = xSql & "                       THEN M_社員.店舗CD "
	xSql = xSql & "                       ELSE M_社員.新店舗CD "
	xSql = xSql & "                  END = " & vTenpoCd
	xSql = xSql & "               OR (    M_社員.応援区分 = 1 "
	xSql = xSql & "                   AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xSql = xSql & "                            THEN M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & "                            ELSE " & vTenpoCd
	xSql = xSql & "                       END "
	xSql = xSql & "                       IN (" & vTenpoCd & ")"
	xSql = xSql & "                  )"
	xSql = xSql & "               ) "
	xSql = xSql & "        ) M_社員 "
	xSql = xSql & "   LEFT JOIN M_静紋 "
	xSql = xSql & "     ON M_社員.企業CD = M_静紋.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = M_静紋.社員CD "
	xSql = xSql & "  WHERE M_社員.企業CD = " & vKigyoCd
	xSql = xSql & "    AND M_社員.社員CD = " & vJugyouinCd
	xSql = xSql & "  ORDER BY M_静紋.KeyCD "
	Select Case cfMkArraySearchData(xSql, rListCnt, rListTbl, False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Erase rListTbl
			rListCnt = 0
		Case Else
			'SQL_SUCCESS
	End Select
	
	afSearchJugyouinJomonData = True
	
End Function
%>

<%
Sub asCreateSelectMShainMJomonXml(ByVal vResultCd, ByVal vDetail, _
                           ByVal vListTbl(), ByVal vListCnt)
'************************************************************************
'*  関数名　　: Sub asCreateSelectMShainMJomonXml()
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
	Response.Write("<List>")

		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open

		For xIdx = 0 To vListCnt - 1

			Response.Write("<SelectMShainMJomon>")

			'社員CD
			Response.Write("<ShainCode>" & Cstr(vListTbl(0, xIdx)) & "</ShainCode>")
			'氏名
			Response.Write("<ShainName>")
			If vListTbl(1, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText cfMakeStringForXml(vListTbl(1, xIdx))
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShainName>")
			'KeyCD
			Response.Write("<KeyCode>" & Cstr(vListTbl(2, xIdx)) & "</KeyCode>")
			'静紋CD
			Response.Write("<JomonCode>")
			If vListTbl(3, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(3, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</JomonCode>")
			
			Response.Write("</SelectMShainMJomon>")
		Next

		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</List>")
	Response.Write("</Result>")
	
End Sub
%>