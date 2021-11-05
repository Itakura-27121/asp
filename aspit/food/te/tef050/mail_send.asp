<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tef050/include_ajax.asp"-->
<!--#INCLUDE FILE="mail_send_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : mail_send.asp
'*  機能概要    : メール送信画面を表示
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 15.10.5 №15_035 店舗ごとに部署作成・時間表記対応 INCLUDE修正 by 藤本
'*              : Rev 15.10.5  include_ajax.aspに修正 by 吉村
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
    agstrLogName = SESSION("PROCID")
%>

<%
Response.Charset = "Shift_JIS"

'データ取得用変数
Dim apstrMailTimeData()
Dim aplngMailTimeCount
Dim apstrMailAddress
Dim apstrMailHistoryComment
Dim apstrMailSetteiData()
Dim apstrMailSetteiCount
Const P_CON_SETTEI_KIGYO   = 0
Const P_CON_SETTEI_WEEK    = 29
Const P_CON_SETTEI_TIME    = 30
Const P_CON_SETTEI_ADDRESS = 31
Const P_CON_SETTEI_TEXT    = 32
Const P_CON_SETTEI_MAX     = 32
Dim apstrMailWeekData()
Dim apstrMailWeekCount
Dim apblnMasterMessageFlg
apblnMasterMessageFlg = False

'データ登録用変数
Dim apstrMailTourokuData()
Const P_CON_MAIL_TOUROKU_ADDRESS = 0
Const P_CON_MAIL_TOUROKU_TEXT    = 1
Const P_CON_MAIL_TOUROKU_WEEK    = 2
Const P_CON_MAIL_TOUROKU_TIME    = 3
Const P_CON_MAIL_TOUROKU_DATE1   = 4
Const P_CON_MAIL_TOUROKU_MAX     = 31
Dim apstrMailShainData()
Dim apstrMailShainCSV_Select
Dim apstrMailShainCSV_ALL


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	'HTML作成
	Call asMakeHtml_MailSend()
	'JavaScript作成
	Call asJavaScript_MailSend()



Sub asMain()

Dim xIdx

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If

	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CLng(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	'引継項目
	apstrKensakuTenpoIdx = CStr(Trim(Request("selTenpo")))		'検索店舗INDEX
    apstrSelGatsudo  = CStr(Trim(Request("hidSelDateGatsudo"))) '月度[yyyy/mm]
	apstrSelDateFrom = CStr(Trim(Request("hidSelDateFrom")))	'年月日From[yyyy/mm/dd]
	apstrSelDateTo   = CStr(Trim(Request("hidSelDateTo")))		'年月日To[yyyy/mm/dd]
    apblnUseAppApply = (Trim(Request("hidUseAppApply")) = "1")  'アプリ申請機能の利用企業の場合にTrue
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'送信時間の配列セット(07:30～19:30)
	ReDim apstrMailTimeData(1,13)
	apstrMailTimeData(0,0) = "99:99"
	apstrMailTimeData(1,0) = "送信停止"
	aplngMailTimeCount = 1
	For xIdx = 7 To 19
		apstrMailTimeData(0,aplngMailTimeCount) = Right("0" & xIdx, 2) & ":30"
		apstrMailTimeData(1,aplngMailTimeCount) = Right("0" & xIdx, 2) & ":30"
		aplngMailTimeCount = aplngMailTimeCount + 1
	Next
	'送信曜日の配列セット
	ReDim apstrMailWeekData(1,7)
	apstrMailWeekData(0,0) = "0"
	apstrMailWeekData(1,0) = "設定無し"
	apstrMailWeekCount = 1
	For xIdx = 1 To 7
		apstrMailWeekData(0,apstrMailWeekCount) = CStr(xIdx)
		apstrMailWeekData(1,apstrMailWeekCount) = WeekDayName(xIdx,True)
		apstrMailWeekCount = apstrMailWeekCount + 1
	Next


	'各処理
	Select Case apstrPhase
		Case P_CON_MAIL_SEND_INPUT
			'データ取得
			If Not afGetMailAddress() Then Exit Sub
			If Not afGetMailHistory() Then Exit Sub
			If Not afGetMailSettei() Then Exit Sub

		Case P_CON_MAIL_SAVE_INPUT
			'データ取得
			If Not afGetMailAddress() Then Exit Sub
			If Not afGetMailSettei() Then Exit Sub
			If Not afGetMasterForMessage() Then Exit Sub

		Case P_CON_MAIL_SEND
		'送信処理
			'配列設定
			Call asSetMailTourokuData()
			'送信処理
			If Not afSendMail() Then Exit Sub
			apintErrCd = P_CON_ERR_MAIL_SUCCESS

		Case P_CON_MAIL_SAVE
		'保存処理
			'配列設定
			Call asSetMailTourokuData()
			If Not afUpdateMailSettei() Then Exit Sub
			apintErrCd = P_CON_ERR_KOUSHIN

	End Select


End Sub
%>

<%
Sub asSetMailTourokuData()
'************************************************************************
'*  関数名　　　: Sub asSetMailTourokuData()
'*  機能概要　　: 送信・保存対象データの配列化
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xShainChk
Dim xShainCd
Dim xSourceAddress
Dim xMailText
Dim xSendDate
Dim xSendWeek
Dim xSendTime
Dim xIdx
Dim xDateVal
Dim objBASP

	'配列初期化
	Erase apstrMailTourokuData
	Erase apstrMailShainData
	apstrMailShainCSV_Select = ""
	apstrMailShainCSV_ALL = ""

	'引継項目
	xShainChk      = CStr(Trim(Request("chkMailSend")))
	xShainCd       = CStr(Trim(Request("hidMailShain")))
	xSourceAddress = CStr(Trim(Request("TxtSourceAddress")))
	Set objBASP = Server.CreateObject("BASP21")
	xMailText = CStr(Trim(objBASP.Base64( Request("TxtSendMailText") , 5)))
	Set objBASP = Nothing
	xSendDate = CStr(Trim(Request("chkSendDate")))
	xSendWeek = CStr(Trim(Request("SelMailWeek")))
	xSendTime = CStr(Trim(Request("SelMailTime")))
	xSendTime = Replace(xSendTime, "99:99", "")

	'配列化
	xShainChk = Split(xShainChk,",")
	xShainCd  = Split(xShainCd,",")
	If xSendDate <> "" Then
		xSendDate = Split(xSendDate,",")
	End If


	'基本情報の配列化
	ReDim apstrMailTourokuData(P_CON_MAIL_TOUROKU_MAX)
	apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) = xSourceAddress
	apstrMailTourokuData(P_CON_MAIL_TOUROKU_TEXT)    = xMailText
	apstrMailTourokuData(P_CON_MAIL_TOUROKU_WEEK)    = xSendWeek
	apstrMailTourokuData(P_CON_MAIL_TOUROKU_TIME)    = xSendTime
	If IsArray(xSendDate) Then
		For xIdx = 0 To Ubound(xSendDate)
			xDateVal = CStr(Trim(xSendDate(xIdx)))
			If xDateVal = "" Then
				xDateVal = 0
			End If
			apstrMailTourokuData(P_CON_MAIL_TOUROKU_DATE1 + xIdx) = xDateVal
		Next
	End If

	'社員データの配列化
	For xIdx = 0 To Ubound(xShainCd)
		ReDim Preserve apstrMailShainData(1, xIdx)
		apstrMailShainData(0, xIdx) = Trim(xShainCd(xIdx))
		apstrMailShainData(1, xIdx) = Trim(xShainChk(xIdx))
		If CStr(Trim(xShainChk(xIdx))) = "1" Then
		'チェックがついた社員のCSV作成
			If apstrMailShainCSV_Select = "" Then
				apstrMailShainCSV_Select = apstrMailShainCSV_Select & Trim(xShainCd(xIdx))
			Else
				apstrMailShainCSV_Select = apstrMailShainCSV_Select & "," & Trim(xShainCd(xIdx))
			End If
		End If
		'明細表示されている社員のCSV
		If apstrMailShainCSV_ALL = "" Then
			apstrMailShainCSV_ALL = apstrMailShainCSV_ALL & Trim(xShainCd(xIdx))
		Else
			apstrMailShainCSV_ALL = apstrMailShainCSV_ALL & "," & Trim(xShainCd(xIdx))
		End If
	Next

End Sub
%>

<%
Function afGetMailAddress()
'************************************************************************
'*  関数名　　　: Function afGetMailAddress()
'*  機能概要　　: メール送信元アドレス(M_ﾕｰｻﾞ)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetMailAddress = False

	xSql = ""
	xSql = xSql & " SELECT ISNULL(M_ﾕｰｻﾞ.ﾒｰﾙｱﾄﾞﾚｽ,'') AS ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "   FROM M_ﾕｰｻﾞ "
	xSql = xSql & "  WHERE M_ﾕｰｻﾞ.企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	'SQL実行
	Select Case cfGetSearchData(xSql, apstrMailAddress, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetMailAddress(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			apstrMailAddress = ""
	End Select


	afGetMailAddress = True

End Function
%>

<%
Function afGetMailHistory()
'************************************************************************
'*  関数名      : Function afGetMailHistory()
'*  機能概要    : メール履歴(E_ｼﾌﾄﾒｰﾙ送信履歴)取得処理
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xSql
Dim xCount
Dim xData()

	afGetMailHistory = False

	xSql = ""
	xSql = xSql & " SELECT TOP 1 ISNULL(ﾒｰﾙ送信ｺﾒﾝﾄ, '') AS ｺﾒﾝﾄ "
	xSql = xSql & "      , ISNULL(ﾒｰﾙ送信元ｱﾄﾞﾚｽ, '') AS ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "   FROM E_ｼﾌﾄﾒｰﾙ送信履歴 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	xSql = xSql & "    AND ProgramID = '" & LCase(P_CON_PROCID) & "' "
	xSql = xSql & "  ORDER BY ﾒｰﾙ送信日時 DESC, ID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetMailHistory(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			apstrMailHistoryComment = ""
		Case Else
			'データ有
			apstrMailHistoryComment = xData(0, 0)
			apstrMailAddress = xData(1, 0)
	End Select


	afGetMailHistory = True

End Function
%>

<%
Function afGetMailSettei()
'************************************************************************
'*  関数名　　　: Function afGetMailSettei()
'*  機能概要　　: メール設定(E_ｼﾌﾄ申請ﾒｰﾙ自動送信設定)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xIdx

	afGetMailSettei = False


	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	For xIdx = 1 To 28
		xSql = xSql & "  , ﾒｰﾙ送信日" & xIdx
	Next
	xSql = xSql & "      , ﾒｰﾙ送信曜日 "
	xSql = xSql & "      , ﾒｰﾙ送信時間 "
	xSql = xSql & "      , ﾒｰﾙ送信元ｱﾄﾞﾚｽ "
	xSql = xSql & "      , ﾒｰﾙ定型文 "
	xSql = xSql & "   FROM E_ｼﾌﾄ申請ﾒｰﾙ自動送信設定 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apstrMailSetteiCount, apstrMailSetteiData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetMailSettei(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			ReDim apstrMailSetteiData(P_CON_SETTEI_MAX, 0)
			apstrMailSetteiData(P_CON_SETTEI_KIGYO, 0) = ""
			For xIdx = 1 To 28
				apstrMailSetteiData(xIdx, 0) = ""
			Next
			apstrMailSetteiData(P_CON_SETTEI_WEEK,0)     = 0
			apstrMailSetteiData(P_CON_SETTEI_TIME, 0)    = ""
			apstrMailSetteiData(P_CON_SETTEI_ADDRESS, 0) = apstrMailAddress
			apstrMailSetteiData(P_CON_SETTEI_TEXT, 0)    = ""
	End Select


	afGetMailSettei = True

End Function
%>

<%
Function afGetMasterForMessage()
'************************************************************************
'*  関数名　　　: Function afGetMasterForMessage()
'*  機能概要　　: メッセージ表示非表示(VM_店舗別勤怠設定.申請開始区分)取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoCode

	afGetMasterForMessage = False


	If apstrKensakuTenpoIdx <> "0" Then
		If Not afGetTenpoCd(aplngLogonKigyoCd, apstrKensakuTenpoIdx, xTenpoCode) Then
			Exit Function
		End If
	End If

	xSql = ""
	xSql = xSql & " SELECT 申請開始区分 "
	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	If apstrKensakuTenpoIdx <> "0" Then
		xSql = xSql & " AND 店舗CD = " & xTenpoCode
	End If
	xSql = xSql & "    AND 申請開始区分 = 0 "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetMasterForMessage(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合、全店舗で設定有り
			apblnMasterMessageFlg = False
		Case SQL_SUCCESS
			'データが有る場合、設定無しの店舗が存在
			apblnMasterMessageFlg = True
	End Select


	afGetMasterForMessage = True

End Function
%>

<%
Function afSendMail()
'************************************************************************
'*  関数名      : Function afSendMail()
'*  機能概要    : メールを送信
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xCnt
Dim xIdx
Dim xData()
Dim xNoticeTitle
Dim xNoticeBody
Dim xNoticeKey
Dim xUser()
Dim xNoticeCnt
Dim xNoticeTbl()
Dim xMailSendDateTime
Const CON_KIGYO     = 0
Const CON_SHAIN     = 1
Const CON_ADDRESS   = 2
Const CON_FCM_TOKEN = 3
Dim objBASP
Dim xFrom_Mail
Dim xRply_To
Dim xTitle
Dim xBody
Dim xURL
Dim xResult

On Error Resume Next

	afSendMail = False


'■■送信設定を取得■■
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  件名"
	xSql = xSql & ", ｺﾒﾝﾄ"
	xSql = xSql & ", URL "
	xSql = xSql & ", アプリ通知_タイトル "
	xSql = xSql & ", アプリ通知_メッセージボディ "
	xSql = xSql & "   FROM M_ｼﾌﾄﾒｰﾙﾃﾝﾌﾟﾚｰﾄ "
	xSql = xSql & "  WHERE ProgramID = '" & LCase(P_CON_PROCID) & "' "
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select

    xNoticeTitle = xData(3, 0)
    xNoticeBody = xData(4, 0)
    xNoticeKey = cfFormatDateTime_YYYYMMDDHHMMSS(Now) & P_CON_PROCID & Session("AspitId")
    xNoticeCnt = 0
    Erase xNoticeTbl

'■■送信するｱﾄﾞﾚｽを取得■■
	xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  M_社員.企業CD"
    xSql = xSql & ", M_社員.社員CD"
    xSql = xSql & ", M_社員.ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & ", ISNULL(Z_APPログオン情報.FCMトークン,'') AS FCMトークン"
    xSql = xSql & "   FROM M_社員 "
    xSql = xSql & "   LEFT JOIN Z_APPログオン情報 "
    xSql = xSql & "     ON Z_APPログオン情報.企業CD = M_社員.企業CD"
    xSql = xSql & "    AND Z_APPログオン情報.社員CD = M_社員.社員CD"
    xSql = xSql & "    AND EXISTS (SELECT * FROM M_勤怠基本 WHERE M_勤怠基本.企業CD = Z_APPログオン情報.企業CD AND M_勤怠基本.勤怠シフトアプリ使用フラグ = 1)"
    xSql = xSql & "  WHERE M_社員.企業CD = " & aplngLogonKigyoCd
    xSql = xSql & "    AND M_社員.表示用社員CD IN (" & apstrMailShainCSV_Select & ")"
    xSql = xSql & "  UNION "
    xSql = xSql & " SELECT"
    xSql = xSql & "  0 AS 企業CD "
    xSql = xSql & ", 0 AS 社員CD "
    xSql = xSql & ", '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) & "' AS ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & ", '' AS FCMトークン "
	Select Case cfMkArraySearchData(xSql, xCnt, xUser, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
	End Select

    xMailSendDateTime = cfSetDatetime()

'■■送信元情報■■
	'***** 送信元をｾｯﾄ *****
	xFrom_Mail = "<" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) & ">"
	xRply_To   = "<" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) & ">"

	'***** 件名をｾｯﾄ *****
	xTitle = xData(0, 0)
	
'■■該当者へメール送信■■
	Set objBASP = Server.CreateObject("BASP21")
	For xIdx = 0 To Ubound(xUser,2)
        If xUser(CON_FCM_TOKEN, xIdx) > "" Then
            'アプリ通知・準備
            Set xParameterList = New ParameterList
            xSql = ""
            xSql = xSql & "INSERT INTO [Z_FCM送信メッセージ] ("
            xSql = xSql & " [通知識別キー]"
            xSql = xSql & ",[タイトル]"
            xSql = xSql & ",[メッセージボディ]"
            xSql = xSql & ",[FCMトークン]"
            xSql = xSql & ",[ユーザID]"
            xSql = xSql & ",[更新日付]"
            xSql = xSql & ") VALUES ("
            xSql = xSql & " ?"  '通知識別キー:varchar(255)
            Call xParameterList.AddVarchar(xNoticeKey, 255)
            xSql = xSql & ",?"  'タイトル:nvarchar(20)
            Call xParameterList.AddVarchar(xNoticeTitle, 20)
            xSql = xSql & ",?"  'メッセージボディ:nvarchar(100)
            Call xParameterList.AddVarchar(xNoticeBody, 100)
            xSql = xSql & ",?"  'FCMトークン:varchar(255)
            Call xParameterList.AddVarchar(xUser(CON_FCM_TOKEN, xIdx), 255) 
            xSql = xSql & ",?"  'ユーザID:nvarchar(8)
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)
            xSql = xSql & ",Replace(CONVERT(VARCHAR, GETDATE(), 120),'-','/')"
            xSql = xSql & ")"
            
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afSendMail(mail_send.asp)")
            Select Case xDBResult.Code
            Case SQL_NG
                'DBエラー
                Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):アプリ通知失敗【社員CD】" & xUser(CON_SHAIN,xIdx), "Error",SESSION("PROCID"))
            Case Else
                'SQL_SUCCESS:成功
                Redim Preserve xNoticeTbl(1, xNoticeCnt)
                xNoticeTbl(0, xNoticeCnt) = cfSetDatetime()         '現在時刻
                xNoticeTbl(1, xNoticeCnt) = xUser(CON_SHAIN,xIdx)   '社員CD
                xNoticeCnt = xNoticeCnt + 1
            End Select
            Set xParameterList = Nothing
            'アプリ通知・準備はココマデ
         Else
            'メール送信
		'URL作成
		xURL = xData(2, 0)
		xURL = xURL & "?key1=" & objBASP.Base64(CStr(Trim(xUser(CON_KIGYO, xIdx))), 0)
		xURL = xURL & "&key2=" & objBASP.Base64(CStr(Trim(xUser(CON_SHAIN, xIdx))), 0)
		xURL = xURL & "&key3=" & objBASP.Base64(CStr(Trim(apstrSelDateFrom)), 0)
		xURL = xURL & "&key4=" & objBASP.Base64(CStr(Trim(apstrSelDateTo)), 0)
		'***** 本文 *****
		xBody = ""
		xBody = xBody & apstrMailTourokuData(P_CON_MAIL_TOUROKU_TEXT)
		If CStr(xUser(CON_SHAIN, xIdx)) <> "0" Then
			xBody = xBody & vbCrlf
			xBody = xBody & vbCrlf & xData(1, 0)
			xBody = xBody & vbCrlf & xURL
		End If

		'送信処理
		xResult = objBASP.SendMail(MAIL_SV_ADDRESS, xUser(CON_ADDRESS,xIdx) & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xTitle, xBody,"")
		xResult = objBASP.Result
		If xResult < 0 Then
			'エラー
			Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):メール送信失敗【社員CD】" & xUser(CON_SHAIN,xIdx) & "【メールアドレス】" & xUser(CON_ADDRESS,xIdx), "Error",SESSION("PROCID"))
		Else
			'成功⇒履歴に登録
			xSql = ""
			xSql = xSql & " INSERT INTO E_ｼﾌﾄﾒｰﾙ送信履歴 "
			xSql = xSql & " ( ﾒｰﾙ送信日時 "
			xSql = xSql & " , 企業CD "
			xSql = xSql & " , 社員CD "
			xSql = xSql & " , ﾒｰﾙ送信ｺﾒﾝﾄ "
			xSql = xSql & " , ProgramID "
			xSql = xSql & " , ﾒｰﾙ送信元ｱﾄﾞﾚｽ "
			xSql = xSql & " , ﾕｰｻﾞID "
			xSql = xSql & " , 更新日付 "
			xSql = xSql & " ) VALUES ( "
			xSql = xSql & "   '" & xMailSendDateTime & "' "
			xSql = xSql & " , "  & aplngLogonKigyoCd
			xSql = xSql & " , "  & xUser(CON_SHAIN,xIdx)
			xSql = xSql & " , '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_TEXT) & "' "
			xSql = xSql & " , '" & P_CON_PROCID & "' "
			xSql = xSql & " , '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) & "' "
			xSql = xSql & " , '" & apstrLogonUserId & "' "
			xSql = xSql & " , '" & cfSetDatetime() & "' "
			xSql = xSql & " ) "
			'**** 実行 ****
			objConn.EXECUTE xSql
			If err <> 0 Then
				'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = P_CON_ERR_DB_ERROR
				Exit Function
			End If
		End If
            'メール送信ココまで
        End If
	Next
	Set objBASP = Nothing

    If xNoticeCnt > 0 Then
        'アプリ通知・起動
        If afExecuteBatchFcm(xNoticeKey) Then
            '成功⇒履歴に登録
            For xIdx = 0 To xNoticeCnt - 1
                Set xParameterList = New ParameterList
                xSql = ""
                xSql = xSql & "INSERT INTO [E_ｼﾌﾄﾒｰﾙ送信履歴] ("
                xSql = xSql & " [ﾒｰﾙ送信日時]"
                xSql = xSql & ",[企業CD]"
                xSql = xSql & ",[社員CD]"
                xSql = xSql & ",[ﾒｰﾙ送信ｺﾒﾝﾄ]"
                xSql = xSql & ",[ProgramID]"
                xSql = xSql & ",[ﾒｰﾙ送信元ｱﾄﾞﾚｽ]"
                xSql = xSql & ",[ﾕｰｻﾞID]"
                xSql = xSql & ",[更新日付]"
                xSql = xSql & ",[申請依頼月度]"
                xSql = xSql & ",[申請依頼期間開始日]"
                xSql = xSql & ",[申請依頼期間終了日]"
                xSql = xSql & ") VALUES ("
                xSql = xSql & " ?"  'ﾒｰﾙ送信日時:varchar(19)
                Call xParameterList.AddVarchar(xMailSendDateTime, 19)
                xSql = xSql & ",?"  '企業CD:numeric(8,0)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
                xSql = xSql & ",?"  '社員CD:numeric(9,0)
                Call xParameterList.AddNumeric(xNoticeTbl(1, xIdx), 9, 0)
                xSql = xSql & ",?"  'ﾒｰﾙ送信ｺﾒﾝﾄ:varchar(500)
                Call xParameterList.AddVarchar(xNoticeBody, 500)
                xSql = xSql & ",?"  'ProgramID:varchar(20)
                Call xParameterList.AddVarchar(P_CON_PROCID, 20)
                xSql = xSql & ",''" 'ﾒｰﾙ送信元ｱﾄﾞﾚｽ:varchar(50)
                xSql = xSql & ",?"  'ﾕｰｻﾞID:varchar(8)
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)
                xSql = xSql & ",?"  '更新日付:varchar(19)
                Call xParameterList.AddVarchar(cfSetDatetime(), 19)
                xSql = xSql & ",?"  '申請依頼月度:varchar(7)
                Call xParameterList.AddVarchar(apstrSelGatsudo, 7)
                xSql = xSql & ",?"  '申請依頼期間開始日:varchar(10)
                Call xParameterList.AddVarchar(apstrSelDateFrom, 10)
                xSql = xSql & ",?"  '申請依頼期間終了日:varchar(10)
                Call xParameterList.AddVarchar(apstrSelDateTo, 10)
                xSql = xSql & ")"
                
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afSendMail(mail_send.asp)")
                Select Case xDBResult.Code
                Case SQL_NG
                    'DBエラー
                    Call csOutputLogTxt(Err.Number, "afSendMail(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
                    apintErrCd = P_CON_ERR_DB_ERROR
                Case Else
                    'SQL_SUCCESS:成功
                End Select
                Set xParameterList = Nothing
            Next
        End If
    End If

	afSendMail = True

End Function


Function afExecuteBatchFcm(ByVal vNoticeKey)
'************************************************************************
'*  関数名      : Function afExecuteBatchFcm()
'*  機能概要    : バッチ起動処理
'*  引数        : ByVal vNoticeKey : 通知識別キー(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatchFcm = False
    
    'BatchFcm\bin\BatchFcm.bat (通知識別キー)
    xExe = SERVER_EXEPATH & "\BatchFcm\bin\BatchFcm.bat """ & vNoticeKey & """"
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afExecuteBatchFcm(mail_send.asp)", "アプリ通知失敗 BatchFcm.bat " & vNoticeKey & ":" & err.Description)
        Exit Function
    End If
    
    afExecuteBatchFcm = True
    
End Function
%>

<%
Function afUpdateMailSettei()
'************************************************************************
'*  関数名　　　: Function afUpdateMailSettei()
'*  機能概要　　: メール自動送信の設定を保存
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xIdx

On Error Resume Next

	afUpdateMailSettei = False


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

'■■E_ｼﾌﾄ申請ﾒｰﾙ自動送信設定■■

	'既存データを削除する
	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請ﾒｰﾙ自動送信設定 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	'**** 実行 ****
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateMailSettei(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If

	'入力した値を登録する
	xSql = ""
	xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請ﾒｰﾙ自動送信設定 "
	xSql = xSql & "      ( 企業CD "
	xSql = xSql & "      , ﾕｰｻﾞID "
	For xIdx = 1 To 28
		xSql = xSql & "  , ﾒｰﾙ送信日" & xIdx
	Next
	xSql = xSql & "      , ﾒｰﾙ送信曜日 "
	xSql = xSql & "      , ﾒｰﾙ送信時間 "
	xSql = xSql & "      , ﾒｰﾙ送信元ｱﾄﾞﾚｽ "
	xSql = xSql & "      , ﾒｰﾙ定型文 "
	xSql = xSql & "      , 更新日付 "
	xSql = xSql & "      ) VALUES ( "
	xSql = xSql &               aplngLogonKigyoCd
	xSql = xSql & "      , '" & apstrLogonUserId & "' "
	For xIdx = 0 To 27
		xSql = xSql & "  , "  & apstrMailTourokuData(P_CON_MAIL_TOUROKU_DATE1 + xIdx)
	Next
	xSql = xSql & "      , "  & apstrMailTourokuData(P_CON_MAIL_TOUROKU_WEEK)
	xSql = xSql & "      , '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_TIME) & "' "
	xSql = xSql & "      , '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_ADDRESS) & "' "
	xSql = xSql & "      , '" & apstrMailTourokuData(P_CON_MAIL_TOUROKU_TEXT) & "' "
	xSql = xSql & "      , '" & cfSetDatetime() & "' "
	xSql = xSql & "      ) "
	'**** 実行 ****
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateMailSettei(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If


'■■E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報■■

	'明細に表示されている社員は全て削除
	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報 "
	xSql = xSql & "  WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "    AND ﾕｰｻﾞID = '" & apstrLogonUserId & "' "
	xSql = xSql & "    AND EXISTS (SELECT * "
    xSql = xSql & "   FROM M_社員 "
    xSql = xSql & "  WHERE 企業CD= " & aplngLogonKigyoCd
    xSql = xSql & "    AND 表示用社員CD IN ( " & apstrMailShainCSV_ALL & ")"
    xSql = xSql & "    AND E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.企業CD = M_社員.企業CD "
    xSql = xSql & "    AND E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報.社員CD = M_社員.社員CD ) "
	'**** 実行 ****
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateMailSettei(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If

	'チェックされているデータだけ登録
	xSql = ""
	xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請ﾒｰﾙ自動送信先情報 "
    xSql = xSql & "           ( 企業CD "
    xSql = xSql & "           , ﾕｰｻﾞID "
    xSql = xSql & "           , 社員CD "
    xSql = xSql & "           , 更新日付 )"
	xSql = xSql & " SELECT   '"  & aplngLogonKigyoCd & "' "
	xSql = xSql & "       ,  '"  & apstrLogonUserId & "' "
	xSql = xSql & "       ,  社員CD "
	xSql = xSql & "       ,  '" & cfSetDatetime() & "' "
	xSql = xSql & "  FROM M_社員 "
    xSql = xSql & " WHERE 企業CD = '" & aplngLogonKigyoCd & "' "
    xSql = xSql & "   AND 表示用社員CD IN ( " & apstrMailShainCSV_Select & ")"
	'**** 実行 ****
	objConn.EXECUTE xSql
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateMailSettei(mail_send.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afUpdateMailSettei = True

End Function
%>

<%
Sub asMakeHtml_MailSend()
'************************************************************************
'*  関数名      : Sub asMakeHtml_MailSend()
'*  機能概要    : メール送信画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>

<form name="frmMailSend" onsubmit="return false;">

	<div id="divMailSendMeisai">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">シフト変更申請<%= cfIIf(apblnUseAppApply, "通知", "メール") %>送信</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

<%	If apintErrCd <> 0 Then
	'エラー画面表示
		Call asMakeErrorHtml()
	Else
	'明細画面表示
		Call asMakeHtml_MailSend_Meisai()
	End If%>
	</div>

<%
	If apintErrCd = 0 Then
		Call asMakeHtml_WaitSecond()
	End If
%>

</form>

<%
End Sub
%>

<%
Sub asMakeHtml_MailSend_Meisai()
'************************************************************************
'*  関数名      : Sub asMakeHtml_MailSend_Meisai()
'*  機能概要    : メール送信画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xIdx
Dim xIndex
Dim xCount
Dim xTeikei
Dim xHistory
Dim xDateAreaWidth

	xTeikei = cfHtmlEncode(apstrMailSetteiData(P_CON_SETTEI_TEXT, 0))
	xTeikei = Replace(xTeikei, vbCrLf, "<br>")
	xTeikei = Replace(xTeikei, vbCr, "<br>")
	xTeikei = Replace(xTeikei, vbLf, "<br>")

	xHistory = cfHtmlEncode(apstrMailHistoryComment)
	xHistory = Replace(xHistory, vbCrLf, "<br>")
	xHistory = Replace(xHistory, vbCr, "<br>")
	xHistory = Replace(xHistory, vbLf, "<br>")

	xDateAreaWidth = "40px"
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDateAreaWidth = "30px"
	End If
%>
	<br>

	<div class="left" style="width:95%; margin-bottom:5px;">
		<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" id="imgSubMailReset" class="img_button img_right" alt="入力リセット">
	</div>

<%	Select Case apstrPhase
		Case P_CON_MAIL_SEND_INPUT
'★★★★ メール送信 ★★★★%>
	<table class="tbl_border left" width="95%">
		<tr>
			<td class="cell_header cell_center">送信元アドレス</td>
		</tr>
		<tr>
			<td class="cell_field">
				<input class="txt_100per txtAlphabet" type="text" maxlength="50" id="idTxtSourceAddress" value="<%= apstrMailAddress %>">
			</td>
		</tr>
	</table>

	<table class="tbl_border left" style="margin-top:10px;" width="95%">
		<tr>
			<td class="cell_header cell_center">前回メール送信　本文</td>
		</tr>
		<tr>
			<td class="cell_field cell_left" style="padding-top:5px; padding-bottom:5px; word-break:break-all;"><%= xHistory %></td>
			<input type="hidden" id="idTxtSendMailBack" value="<%= apstrMailHistoryComment %>">
		</tr>
	</table>
	<div class="left" style="width:95%; margin-top:3px; margin-bottom:5px;">
		<img src="<%=G_CON_IMG_BTN_ZENKAIBUN_COPY%>" alt="前回本文をコピー" class="img_right img_button" id="imgSubZenkaiCopy">
	</div>

	<table class="tbl_border left" style="margin-top:10px;" width="95%">
		<tr>
			<td class="cell_header cell_center">送信メール　定型文</td>
		</tr>
		<tr>
			<td class="cell_field cell_left" style="padding-top:5px; padding-bottom:5px; word-break: break-all;"><%= xTeikei %></td>
			<input type="hidden" id="idTxtSendMailTeikei" value="<%= apstrMailSetteiData(P_CON_SETTEI_TEXT, 0) %>">
		</tr>
	</table>
	<div class="left" style="width:95%; margin-top:3px; margin-bottom:5px;">
		<img src="<%=G_CON_IMG_BTN_TEIKEIBUN_COPY%>" alt="定型文をコピー" class="img_right img_button" id="imgSubTeikeiCopy">
	</div>
	
	<table class="tbl_border left" style="margin-top:10px;" width="95%">
		<tr>
			<td class="cell_header cell_center">送信メール　本文</td>
		</tr>
		<tr>
			<td class="cell_field cell_center">
				<textarea id="idTxtSendMailText" class="txtAreaClass" style="width:100%; height:100px; word-break:break-all;" maxlength="500"></textarea>
			</td>
		</tr>
	</table>


<%		Case P_CON_MAIL_SAVE_INPUT
'★★★★ 定期メール ★★★★%>
	<table class="tbl_border" width="95%">

		<tr>
			<td class="cell_header cell_center">送信元アドレス</td>
			<td class="cell_field cell_left" colspan="14">
				<input class="txt_100per txtAlphabet" type="text" maxlength="50" id="idTxtSourceAddress" value="<%= apstrMailSetteiData(P_CON_SETTEI_ADDRESS, 0) %>">
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center" rowspan="4">送信日付</td>
<%			xCount = 1
			For xIdx = xCount To xCount + 6 %>
			<td width="<%=xDateAreaWidth%>" class="cell_header cell_center" nowrap><%= xIdx %></td>
			<td width="<%=xDateAreaWidth%>" class="cell_field cell_center">
				<input type="checkbox" name="chkSendDate" value="1" id="idChkSendDate_<%=xIdx%>" <% asMakeHtml_MailChecked(xIdx) %>>
			</td>
<%			Next
			xCount = xCount + 7 %>
		</tr>
<%		For xIndex = 0 To 2 %>
		<tr>
<%			For xIdx = xCount To xCount + 6 %>
			<td class="cell_header cell_center" nowrap><%If xIdx = 28 Then Response.Write "月末" Else Response.Write xIdx End If%></td>
			<td class="cell_field cell_center">
				<input type="checkbox" name="chkSendDate" value="1" id="idChkSendDate_<%=xIdx%>" <% asMakeHtml_MailChecked(xIdx) %>>
			</td>
<%			Next
			xCount = xCount + 7 %>
		</tr>
<%		Next %>
		<tr>
			<td class="cell_header cell_center">送信曜日</td>
			<td class="cell_field cell_left" colspan="14">
				<select id="idSelMailWeek" class="selNum10">
					<%Call csMakeList(apstrMailWeekData,0,1,apstrMailSetteiData(P_CON_SETTEI_WEEK, 0),False,apstrMailWeekCount)%>
				</select>
			</td>
		</tr>
		<tr>
			<td class="cell_header cell_center">送信時間</td>
			<td class="cell_field cell_left" colspan="14">
				<select id="idSelMailTime" class="selNum10">
					<%Call csMakeList(apstrMailTimeData,0,1,apstrMailSetteiData(P_CON_SETTEI_TIME, 0),False,aplngMailTimeCount)%>
				</select>
				<label>時頃</label>
			</td>
		</tr>
	</table>

	<table class="tbl_border" width="95%">
		<tr>
			<td class="cell_header cell_center">送信メール　本文</td>
		</tr>
		<tr>
			<td class="cell_field cell_center">
				<textarea id="idTxtSendMailText" class="txtAreaClass" style="width:100%; height:100px; word-break:break-all;" maxlength="500"><%= apstrMailSetteiData(P_CON_SETTEI_TEXT, 0) %></textarea>
			</td>
		</tr>
	</table>

<%	End Select%>

	<%'ボタン%>
	<div style="width:95%; margin-top:10px; margin-bottom:5px;">
        <% If apblnMasterMessageFlg Or apblnUseAppApply Then %>
        <div class="left" style="text-align:left; margin-left:30px;">
            <% If apblnMasterMessageFlg Then %>
            <div class="forMessage" style="margin: 5px 0;">勤怠基本マスタでシフト申請設定がされていないため、<br>定期メール<%= cfIIf(apblnUseAppApply, "（定期通知）", "") %>は送信されません。</div>
            <% End If %>
            <% If apblnUseAppApply Then %>
            <div class="forMessage" style="margin: 5px 0;">※勤怠シフトアプリを利用中の従業員にはアプリ内通知による通知、<br>　利用中でない従業員にはメールによる通知が行われます。<br>※設定した「送信メール 本文」はアプリ内通知には含まれません。</div>
            <% End If %>
        </div>
        <% End If %>
        
        <% If apstrPhase = P_CON_MAIL_SEND_INPUT Then %>
        <%  If apblnUseAppApply Then %>
        <img src="<%=G_CON_IMG_BTN_SUB_NOTICE_SEND%>" alt="通知送信" class="img_right img_button" id="imgSubSend">
        <%  Else %>
        <img src="<%=G_CON_IMG_BTN_SUB_MAIL_SEND%>" alt="メール送信" class="img_right img_button" id="imgSubSend">
        <%  End If %>
        <% ElseIf apstrPhase = P_CON_MAIL_SAVE_INPUT Then %>
        <img src="<%= G_CON_IMG_BTN_SUB_SAVE %>" alt="保存" class="img_right img_button" id="imgSubMailSave">
        <% End If %>
	</div>

<%
End Sub
%>

<%
Sub asMakeHtml_MailChecked(vIdx)
'************************************************************************
'*  関数名　　　: Sub asMakeHtml_MailChecked()
'*  機能概要　　: メール送信画面チェックのHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************

	If CStr(apstrMailSetteiData(vIdx,0)) = "1" Then
		Response.Write "checked"
	End If

End Sub
%>