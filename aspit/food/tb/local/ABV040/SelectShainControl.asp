<!-- SelectShainControl -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名　: SelectShainControl.asp
'*  機能概要　　: ローカルアプリケーション通信用：SelectShainからの要求を処理
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'*              : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*              : Rev 14.5.14 日付切替時刻対応 by 樋野
'*  　　        : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************

Sub afSelectShainControl()
'************************************************************************
'*  関数名　　　: Sub afSelectShainControl
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.2.28 新規作成 by 神田
'*  更新履歴　　: Rev 13.3.5  DB接続エラー時メッセージ変更 by 神田
'************************************************************************
Dim xPostKigyoCode		'企業CD
Dim xPostTenpoCode		'店舗CD
Dim xPostToday			'本日日付
Dim xPostJugyouinCode	'従業員CD
Dim xPostZenjitsuHanteiFlag	'前日判定フラグ

Dim xJugyouinExistFlg	'従業員存在フラグ[0:存在 / 1:存在しない]
Dim xNyutenCheckTime	'入店チェック用時刻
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
		xPostKigyoCode    = CLng(Trim(CStr(Request("KigyoCode"))))
		xPostTenpoCode    = CLng(Trim(CStr(Request("TenpoCode"))))
		xPostToday        = CStr(Trim(CStr(Request("Today"))))
		xPostJugyouinCode = CLng(Trim(CStr(Request("JugyouinCode"))))
		xPostZenjitsuHanteiFlag = CInt(Trim(CStr(Request("ZenjitsuHanteiFlag"))))

		'DB接続
		If Not(cfConnectDatabase) Then
''			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorMessage = Server.HTMLEncode(P_CON_MESSAGE_DB_UNCONNECTED)
			'エラーログ
			xErrorDetail = "afSelectShainControl(SelectShainControl.asp):" & err.Description
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If

		'データの取得
		If Not(afSearchJugyouinDataByKey(xPostKigyoCode, xPostTenpoCode, xPostToday, xPostJugyouinCode, _
		                                 xPostZenjitsuHanteiFlag, xJugyouinExistFlg, xNyutenCheckTime, _
		                                 xDataTbl, xDataCnt)) Then
			xErrorMessage = Server.HTMLEncode(MSG_ERR001)
			xErrorDetail = "afSearchJugyouinDataByKey(SelectShainControl.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, xErrorDetail, "Error", xLogName)
			Call cfCloseDatabase
			Call csCreateResultXml(99, xErrorMessage)
			Exit Sub
		End If
		
		'XMLの作成
		Call asCreateSelectShainXml(0, "SUCCESSFUL", xPostZenjitsuHanteiFlag, xJugyouinExistFlg, xNyutenCheckTime, xDataTbl, xDataCnt)
		
		'DB接続解除
		Call cfCloseDatabase
		
	End Select
	
End Sub
%>

<%
Function afSearchJugyouinDataByKey(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vDate, ByVal vJugyouinCd, _
                                   ByRef rZenjitsuHanteiFlag, ByRef rJugyouinExistFlg, ByRef rNyutenCheckTime, _
                                   ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名　　: Function afSearchJugyouinDataByKey()
'*  機能概要　: 検索社員のデータ取得
'*  引数　　　: vKigyoCd    : 企業CD
'*  　　　　　: vTenpoCd    : 店舗CD
'*  　　　　　: vDate       : 年月日
'*  　　　　　: vJugyouinCd : 従業員CD
'*  　　　　　: rZenjitsuHanteiFlag : 前日判定フラグ[0:初期状態 1:判断メッセージ必要 2:当日 3:前日]
'*  　　　　　: rJugyouinExistFlg   : 従業員存在フラグ[0:存在 / 1:存在しない]
'*  　　　　　: rNyutenCheckTime    : 入店チェック用時刻
'*  　　　　　: rListTbl() : 社員情報テーブル
'*  　　　　　: rListCnt   : 社員情報数
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*            : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*            : Rev 14.5.14 日付切替時刻対応 by 樋野
'************************************************************************
Dim xFcKigyoCd
Dim xFcKubun
Dim xToday
Dim xZenjitsuToday
Dim xZenjitsuCheck
Dim xIdxArray()
Dim xCnt
Dim xChangeoverTime
Dim xChangeoverKbn

	afSearchJugyouinDataByKey = False

	'各フラグ[default]の設定
	rJugyouinExistFlg = 0	'従業員存在
	rNyutenCheckTime  = ""	'入店チェック用時刻


	'①勤怠マスタ取得用企業CDを取得
	If Not cfSetFcKigyoCode(vKigyoCd, vTenpoCd, xFcKubun, xFcKigyoCd) Then
		'DBｴﾗｰ
		Exit Function
	End If

    '②日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(xFcKigyoCd, xCnt, xIdxArray)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Exit Function
	End Select
	xChangeoverTime = xIdxArray(0,0)
	xChangeoverKbn  = Cstr(xIdxArray(1,0))	
	
	'③本日日付を取得
	Select Case cfGetKintaiToday2(xChangeoverTime, xChangeoverKbn, xToday)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Exit Function
	End Select

	'まるめによる年月日取得
	if cfGetMarumeDay(vKigyoCd,vTenpoCd,"","","",xToday) = false then
		Exit Function
	end if

	'④前日判定をするかどうか
	If rZenjitsuHanteiFlag = 0 Then
		'初期状態の場合、前日打刻の判定
		xZenjitsuToday = DateAdd("d", -1, xToday)
		If Not cfGetTaikinDakoku(vKigyoCd, vJugyouinCd, xZenjitsuToday, xZenjitsuCheck) Then
			'DBｴﾗｰ
			Exit Function
		End If
		
		'前日判定処理
		If xZenjitsuCheck = True Then
			'前日判定のメッセージが必要→ローカルに戻す
			rZenjitsuHanteiFlag = 1
			afSearchJugyouinDataByKey = True
			Exit Function
		End If

	ElseIf rZenjitsuHanteiFlag = 3 Then
		'前日を選択された場合、本日日付を前日にする
		xToday = DateAdd("d", -1, xToday)
		xToday = Format(xToday,"yyyy/mm/dd")
		
	End If


	'⑤検索従業員情報を取得
	ReDim rListTbl(G_CON_J_SEARCH_MAX, 0)
	Select Case cfGetJugyouinMaster_Search(vKigyoCd, vTenpoCd, CLng(vJugyouinCd), xToday, _
	                                       rListCnt, rListTbl, rNyutenCheckTime)
		Case SQL_NG
		'DBｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'従業員存在フラグを存在無しに
			rJugyouinExistFlg = 1
	End Select

	afSearchJugyouinDataByKey = True
	
End Function
%>

<%
Sub asCreateSelectShainXml(ByVal vResultCd, ByVal vDetail, _
                           ByVal vZenjitsuHanteiFlag, ByVal vJugyouinExistFlg, ByVal vNyutenCheckTime, _
                           ByVal vListTbl(), ByVal vListCnt)
'************************************************************************
'*  関数名　　: Sub asCreateSelectShainXml()
'*  機能概要　: 返却XML作成処理
'*  引数　　　: vResultCd : 結果コード
'*  　　　　　: vDetail   : 結果詳細
'*  　　　　　: vZenjitsuHanteiFlag : 前日判定フラグ[0:初期状態 1:判断メッセージ必要 2:当日 3:前日]
'*  　　　　　: vJugyouinExistFlg   : 従業員存在フラグ[0:存在 / 1:存在しない]
'*  　　　　　: vNyutenCheckTime    : 入店チェック用時刻
'*  　　　　　: vListTbl() : 社員情報テーブル
'*  　　　　　: vListCnt   : 社員情報総数
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.28 新規作成 by 神田
'*  　　      : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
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
		
		Response.Write("<SelectShain>")

		'前日判定フラグ
		Response.Write("<ZenjitsuHanteiFlag>" & Cstr(vZenjitsuHanteiFlag) & "</ZenjitsuHanteiFlag>")
		'従業員存在フラグ
		Response.Write("<JugyouinExistFlag>" & Cstr(vJugyouinExistFlg) & "</JugyouinExistFlag>")
		'入店チェック用時刻
		Response.Write("<NyutenCheckTime>")
		If vNyutenCheckTime <> "" Then
			Stream.Position = 0
			Stream.SetEOS
			Stream.Type = 2                ' テキスト
			Stream.Charset = "utf-8"
			Stream.WriteText vNyutenCheckTime
			Stream.Position = 0
			Stream.Type = 1                ' バイナリ
			Stream.Position = 3            ' BOM
			
			Response.BinaryWrite Stream.Read()
		End If
		Response.Write("</NyutenCheckTime>")

		For xIdx = 0 To vListCnt - 1
			'社員CD
			Response.Write("<ShainCode>" & Cstr(vListTbl(G_CON_J_SEARCH_CODE, xIdx)) & "</ShainCode>")
			'氏名
			Response.Write("<ShainName>")
			If vListTbl(G_CON_J_SEARCH_NAME, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText cfMakeStringForXml(vListTbl(G_CON_J_SEARCH_NAME, xIdx))
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShainName>")
			'出勤時間まるめ分
			Response.Write("<ShukkinTimeMarumeMinute>" & Cstr(vListTbl(G_CON_J_SEARCH_S_MARUME, xIdx)) & "</ShukkinTimeMarumeMinute>")
            '退勤時間まるめ分
            Response.Write("<TaikinTimeMarumeMinute>" & Cstr(vListTbl(G_CON_J_SEARCH_T_MARUME, xIdx)) & "</TaikinTimeMarumeMinute>")
			'休憩時間まるめ分
			Response.Write("<RestTimeMarumeMinute>" & Cstr(vListTbl(G_CON_J_SEARCH_S_MARUME, xIdx)) & "</RestTimeMarumeMinute>")
			'出勤時間
			Response.Write("<ShukkinTime>")
			If vListTbl(G_CON_J_SEARCH_SHUKKIN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_SHUKKIN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShukkinTime>")
			'退勤時間
			Response.Write("<TaikinTime>")
			If vListTbl(G_CON_J_SEARCH_TAIKIN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_TAIKIN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</TaikinTime>")
			'入店時間
			Response.Write("<NyutenTime>")
			If vListTbl(G_CON_J_SEARCH_NYUTTEN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_NYUTTEN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</NyutenTime>")
			'退店時間
			Response.Write("<TaitenTime>")
			If vListTbl(G_CON_J_SEARCH_TAITEN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_TAITEN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</TaitenTime>")
			'休憩1開始時間
			Response.Write("<Rest1StartTime>")
			If vListTbl(G_CON_J_SEARCH_REST_1_S, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_1_S, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest1StartTime>")
			'休憩1終了時間
			Response.Write("<Rest1EndTime>")
			If vListTbl(G_CON_J_SEARCH_REST_1_E, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_1_E, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest1EndTime>")
			'休憩2開始時間
			Response.Write("<Rest2StartTime>")
			If vListTbl(G_CON_J_SEARCH_REST_2_S, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_2_S, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest2StartTime>")
			'休憩2終了時間
			Response.Write("<Rest2EndTime>")
			If vListTbl(G_CON_J_SEARCH_REST_2_E, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_2_E, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest2EndTime>")
			'休憩3開始時間
			Response.Write("<Rest3StartTime>")
			If vListTbl(G_CON_J_SEARCH_REST_3_S, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_3_S, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest3StartTime>")
			'休憩1終了時間
			Response.Write("<Rest3EndTime>")
			If vListTbl(G_CON_J_SEARCH_REST_3_E, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_3_E, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</Rest3EndTime>")
			'ｶｳﾝﾄ1
			Response.Write("<Count1>" & cfSetZero(Cstr(vListTbl(G_CON_J_SEARCH_COUNT_1, xIdx))) & "</Count1>")
			'ｶｳﾝﾄ2
			Response.Write("<Count2>" & cfSetZero(Cstr(vListTbl(G_CON_J_SEARCH_COUNT_2, xIdx))) & "</Count2>")
			'ｶｳﾝﾄ3
			Response.Write("<Count3>" & cfSetZero(Cstr(vListTbl(G_CON_J_SEARCH_COUNT_3, xIdx))) & "</Count3>")
			'出勤時間ボタン制御
			Response.Write("<ShukkinButtonMode>")
			If vListTbl(G_CON_J_SEARCH_SHUKKIN_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_SHUKKIN_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</ShukkinButtonMode>")
			'退勤時間ボタン制御
			Response.Write("<TaikinButtonMode>")
			If vListTbl(G_CON_J_SEARCH_TAIKIN_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_TAIKIN_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</TaikinButtonMode>")
			'入店時間ボタン制御
			Response.Write("<NyutenButtonMode>")
			If vListTbl(G_CON_J_SEARCH_NYUTTEN_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_NYUTTEN_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</NyutenButtonMode>")
			'退店時間ボタン制御
			Response.Write("<TaitenButtonMode>")
			If vListTbl(G_CON_J_SEARCH_TAITEN_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_TAITEN_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</TaitenButtonMode>")
			'休憩開始ボタン制御
			Response.Write("<RestStartButtonMode>")
			If vListTbl(G_CON_J_SEARCH_REST_S_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_S_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</RestStartButtonMode>")
			'休憩終了ボタン制御
			Response.Write("<RestEndButtonMode>")
			If vListTbl(G_CON_J_SEARCH_REST_E_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_REST_E_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</RestEndButtonMode>")
			'カウントボタン制御
			Response.Write("<CountButtonMode>")
			If vListTbl(G_CON_J_SEARCH_COUNT_BTN, xIdx) <> "" Then
				Stream.Position = 0
				Stream.SetEOS
				Stream.Type = 2                ' テキスト
				Stream.Charset = "utf-8"
				Stream.WriteText vListTbl(G_CON_J_SEARCH_COUNT_BTN, xIdx)
				Stream.Position = 0
				Stream.Type = 1                ' バイナリ
				Stream.Position = 3            ' BOM
				
				Response.BinaryWrite Stream.Read()
			End If
			Response.Write("</CountButtonMode>")
		Next
		
		Response.Write("</SelectShain>")
		
		Stream.Close
		Set Stream = Nothing
		
		
	Response.Write("</Result>")
	
End Sub
%>