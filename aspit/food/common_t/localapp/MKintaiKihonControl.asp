<!-- MKintaiKihonControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: MKintaiKihonControl.asp
'*	機能概要		: ローカルアプリケーション通信用：MKintaiKihonからの要求を処理
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'*	更新履歴		: Rev 14.5.14   日付切替区分対応 by 樋野
'*	更新履歴		: Rev 19.3.4    No.17_088 勤怠大改修PJ_2次 勤怠使用区分追加 by tamura
'*	                : Rev 19.7.10 バグ対応（勤怠使用区分の取得にFC準拠考慮不要） by 高木
'************************************************************************

Sub cfMKintaiKihonControl()
'************************************************************************
'*	関数名			: Sub cfMKintaiKihonControl
'*	機能概要		: メイン処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'*	更新履歴		: Rev 13.3.5    DB接続エラー時メッセージ変更 by 神田
'*	更新履歴		: Rev 14.5.14   日付切替区分対応 by 樋野
'*	更新履歴		: Rev 19.3.4    No.17_088 勤怠大改修PJ_2次 勤怠使用区分追加 by tamura
'************************************************************************
Dim xPostKigyoCode	'企業CD
Dim xPostTenpoCode	'店舗CD

Dim xDataTbl()
Dim xDataCnt
Dim xFcKigyoCd
Dim xChangeOverTime	 '日付切替時刻
Dim xChangeOverKubun '日付切替区分
Dim xJomonMaxCount	 '静紋最大登録数
Dim xKintaiUseKubun	 '勤怠使用区分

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
			xErrorDetail = "cfMKintaiKihonControl(MKintaiKihonControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'マスタデータの取得
		If Not(cfSelectMKintaiKihonByKey(xPostKigyoCode, xPostTenpoCode, xDataTbl, xDataCnt, xFcKigyoCd, xChangeOverTime, xJomonMaxCount, xChangeOverKubun, xKintaiUseKubun)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "cfSelectMKintaiKihonByKey(MKintaiKihonControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If

		If xDataCnt = 1 Then
			'XML作成
			Call csCreateMKintaiKihonXml(0, "SUCCESSFUL", xDataTbl, xPostKigyoCode, xFcKigyoCd, xChangeOverTime, xJomonMaxCount, xChangeOverKubun, xKintaiUseKubun)
		Else
			'マスタデータの取得失敗
			Call csCreateResultXml(1, Replace(MSG_INF005,"{0}","勤怠基本"))
			Exit Sub
		End If
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function cfSelectMKintaiKihonByKey(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rListTbl(), ByRef rListCnt, _
                                   ByRef rFcKigyoCd, ByRef rChangeOverTime, ByRef rJomonMaxCount, ByRef rChangeOverKubun, ByRef rKintaiUseKubun)
'************************************************************************
'*  関数名　　: Function cfSelectMKintaiKihonByKey()
'*  機能概要　: M_勤怠基本データの取得
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTempoCd   : 店舗CD
'*  　　　　　: rListTbl() : 出勤者情報テーブル
'*  　　　　　: rListCnt   : 出勤者情報数
'*  　　　　　: rFcKigyoCd : M_勤怠基本の企業CD
'*  　　　　　: rChangeOverTime : 日付切替時刻
'*  　　　　　: rJomonMaxCount  : 静紋最大登録数
'*  　　　　　: rChangeOverKubun : 日付切替区分
'*  　　　　　: rKintaiUseKubun  : 勤怠使用区分
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*	更新履歴　: Rev 14.5.14 日付切替区分対応 by 樋野
'*	更新履歴  : Rev 19.3.4  No.17_088 勤怠大改修PJ_2次 勤怠使用区分追加 by tamura
'*	          : Rev 19.7.10 バグ対応（勤怠使用区分の取得にFC準拠考慮不要） by 高木
'************************************************************************
Dim xFcKubun
Dim xSql
Dim xCount
Dim xData()

	cfSelectMKintaiKihonByKey = False
	
	'初期値
	rChangeOverTime = ""
	rJomonMaxCount  = 2
	
	'①勤怠マスタ取得用企業CDを取得
	If Not cfSetFcKigyoCode(vKigyoCd, vTenpoCd, xFcKubun, rFcKigyoCd) Then
		'DBｴﾗｰ
		Exit Function
	End If

	'②出退勤ボタン情報取得
	Select Case cfGetKintaiMaster_ForButtonName(rFcKigyoCd, rListCnt, rListTbl)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Erase rListTbl
			rListCnt = 0
		Case Else
			'SQL_SUCCESS
			xSql = ""
			xSql = xSql & " SELECT 日付切替時刻 "
			xSql = xSql & "      , ISNULL(静紋最大登録数, 0) AS 静紋最大登録数 "
			xSql = xSql & "      , 日付切替区分 "
			xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK) "
			xSql = xSql & "  WHERE 企業CD = " & rFcKigyoCd
			Select Case cfMkArraySearchData(xSql, xCount, xData, False)
				Case SQL_NG
					Exit Function
				Case SQL_DATA_NONE
					rChangeOverTime = ""
					rJomonMaxCount  = 2
					rChangeOverKubun  = 0
				Case Else
					'SQL_SUCCESS
					rChangeOverTime = xData(0, 0)
					rJomonMaxCount  = xData(1, 0)
					rChangeOverKubun  = xData(2, 0)
			End Select
	End Select

	'③勤怠使用区分取得（FCを加味しないため②とは別で取得）
	xSql = ""
	xSql = xSql & " SELECT 勤怠使用区分 "
	xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK) "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCd
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			rListCnt = 0
            rKintaiUseKubun = 0
		Case Else
			'SQL_SUCCESS
			rKintaiUseKubun = xData(0, 0)
	End Select

	cfSelectMKintaiKihonByKey = True
	
End Function
%>

<%
Sub csCreateMKintaiKihonXml(ByVal vResultCd, ByVal vDetail, ByVal vListTbl(), ByVal vKigyoCd, _
                            ByVal vFcKigyoCd, ByVal vChangeOverTime, ByVal vJomonMaxCount, ByVal vChangeOverKubun, ByVal vKintaiUseKubun)
'************************************************************************
'*  関数名　　: Function csCreateMKintaiKihonXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd:結果コード
'*  　　　　　: vDetail:結果詳細
'*  　　　　　: vListTbl():データリスト
'*  　　　　　: vKigyoCd        : 企業CD
'*  　　　　　: vFcKigyoCd      : M_勤怠基本の企業CD
'*  　　　　　: vChangeOverTime : 日付切替時刻
'*  　　　　　: vJomonMaxCount  : 静紋最大登録数
'*  　　　　　: vChangeOverKubun: 日付切替区分
'*  　　　　　: vKintaiUseKubun : 勤怠使用区分
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*	更新履歴　: Rev 14.5.14 日付切替区分対応 by 樋野
'*	更新履歴  : Rev 19.3.4  No.17_088 勤怠大改修PJ_2次 勤怠使用区分追加 by tamura
'************************************************************************
Dim Stream
	
	Response.Clear()
	Response.Charset= "utf-8"
	Response.Write("<?xml version=""1.0"" encoding=""UTF-8"" ?>")
	Response.Write("<Result>")
	
	Call csResponseWriteResultCommonBlock(vResultCd, vDetail)
		
		Set Stream = Server.CreateObject( "ADODB.Stream" )
		Stream.Open
		
		Response.Write("<MKintaiKihon>")
		
		'企業CD
		Response.Write("<KigyoCode>" & Cstr(vKigyoCd) & "</KigyoCode>")
		'FC企業CD(※M_勤怠基本を取得するための企業CD)
		Response.Write("<FCKigyoCode>" & Cstr(vFcKigyoCd) & "</FCKigyoCode>")
		'日付切替時刻
		Response.Write("<DayChangeTime>")
		If CStr(vChangeOverTime) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText CStr(vChangeOverTime)
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</DayChangeTime>")
		'休憩設定時間1(※休憩打刻区分の制御も含む)
		Response.Write("<RestConfigTime1>" & Cstr(vListTbl(0, 0)) & "</RestConfigTime1>")
		'休憩設定時間2(※休憩打刻区分の制御も含む)
		Response.Write("<RestConfigTime2>" & Cstr(vListTbl(1, 0)) & "</RestConfigTime2>")
		'カウント1名称
		Response.Write("<CountName1>")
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
		Response.Write("</CountName1>")
		'カウント2名称
		Response.Write("<CountName2>")
		If vListTbl(3, 0) <> "" Then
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
		Response.Write("</CountName2>")
		'カウント3名称
		Response.Write("<CountName3>")
		If vListTbl(4, 0) <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText cfMakeStringForXml(vListTbl(4, 0))
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</CountName3>")
		'静紋最大登録数
		Response.Write("<JomonMaxRecordCount>" & Cstr(vJomonMaxCount) & "</JomonMaxRecordCount>")
		'日付切替区分
		Response.Write("<DayChangeKubun>" & Cstr(vChangeOverKubun) & "</DayChangeKubun>")
		'勤怠使用区分
		Response.Write("<KintaiUseKubun>" & Cstr(vKintaiUseKubun) & "</KintaiUseKubun>")

		Response.Write("</MKintaiKihon>")
		
		Stream.Close
		Set Stream = Nothing
		
	Response.Write("</Result>")
	
End Sub
%>
