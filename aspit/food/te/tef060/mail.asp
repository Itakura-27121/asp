<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="mail_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : mail.asp
'*  機能概要    : メール送信画面
'*  備考        :
'*  更新履歴    : Rev 12.9.14  新規作成 by 神田
'*              : Rev 14.9.22  勤怠シフト改修三次(INCLUDE) by 内田
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'*              : Rev 24.11.14 V2A9-1157 勤怠シフトアプリの申請機能強化_フェーズ１（s-1176） by 吉村
'************************************************************************
Dim apstrMailListData()
Dim aplngMailListCnt
Const P_CON_MAIL_KIGYO_CD = 0
Const P_CON_MAIL_SHAIN_CD = 1
Const P_CON_MAIL_SHAIN_NM = 2
Const P_CON_MAIL_DATE     = 3
Const P_CON_MAIL_TENPO_CD = 4
Const P_CON_MAIL_ADDRESS  = 5
Const P_CON_MAIL_CHECKED  = 6

Dim apstrMailAddress
Dim apstrMailHistoryComment
Dim apstrMailSubject
Dim apstrMailURLComment
Dim apstrMailURLAddress


	'メイン
	Call asMain()

	'画面作成HTML
	Call asMakeHtml_MailSend()

	'JavaScript作成
	Call asJavaScript_MailSend()

	'DB接続解除
	Call cfCloseDatabase()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  機能概要    : メール送信画面メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.14  新規作成 by 神田
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************

	'セッションチェック
	If Not cfSessionCheck_t Then Exit Sub

	aplngErrorCd = 0
    apblnUseAppApply = (Trim(Request("hidUseAppApply")) = "1")  'アプリ申請機能の利用企業の場合にTrue

	'DB接続
	If Not(cfConnectDatabase()) Then
		aplngErrorCd = 99
		Exit Sub
	End If


	If CStr(Trim(Request("hidPhase"))) = "" Then
		'メール送信先データを取得
		If Not afGetMailData() Then Exit Sub
	Else
		'メール送信処理
		If Not afSendMail() Then Exit Sub
		aplngErrorCd = 20
	End If


End Sub
%>

<%
Function afGetMailData()
'************************************************************************
'*  関数名      : Function afGetMailData() 
'*  機能概要    : メール送信データを取得
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 12.9.14  新規作成 by 神田
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xSql

	afGetMailData = False


	'初期表示時のメール送信元アドレス取得
	xSql = ""
	xSql = xSql & " SELECT ISNULL(M_ﾕｰｻﾞ.ﾒｰﾙｱﾄﾞﾚｽ,'') AS ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "      , 1 AS 使用順 "
	xSql = xSql & "   FROM M_ﾕｰｻﾞ "
	xSql = xSql & "  WHERE M_ﾕｰｻﾞ.企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & "    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = '" & Session("LOGONID") & "' "
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "      , 0 AS 使用順 "
	xSql = xSql & "   FROM ( "
	xSql = xSql & "        SELECT TOP 1 ISNULL(ﾒｰﾙ送信元ｱﾄﾞﾚｽ, '') AS ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "          FROM E_ｼﾌﾄﾒｰﾙ送信履歴 "
	xSql = xSql & "         WHERE 企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & "           AND ﾕｰｻﾞID = '" & Session("LOGONID") & "' "
	xSql = xSql & "           AND ProgramID = '" & Session("PROCID") & "' "
	xSql = xSql & "         ORDER BY ﾒｰﾙ送信日時 DESC, ID "
	xSql = xSql & "        ) WK_履歴 "
	xSql = xSql & "  ORDER BY 使用順 "
	'SQL実行
	Select Case cfGetSearchData(xSql, apstrMailAddress, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMailData(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			apstrMailAddress = ""
	End Select

	'前回送信した本文を取得
	xSql = ""
	xSql = xSql & " SELECT TOP 1 ISNULL(ﾒｰﾙ送信ｺﾒﾝﾄ, '') AS ｺﾒﾝﾄ "
	xSql = xSql & "   FROM E_ｼﾌﾄﾒｰﾙ送信履歴 "
	xSql = xSql & "  WHERE 企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & "    AND ﾕｰｻﾞID = '" & Session("LOGONID") & "' "
	xSql = xSql & "    AND ProgramID = '" & Session("PROCID") & "' "
	xSql = xSql & "  ORDER BY ﾒｰﾙ送信日時 DESC, ID "
	'SQL実行
	Select Case cfGetSearchData(xSql, apstrMailHistoryComment, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMailData(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			apstrMailHistoryComment = ""
	End Select


	afGetMailData = True

End Function
%>

<%
Function afSendMail()
'************************************************************************
'*  関数名      : Function afSendMail()
'*  機能概要    : メール送信処理
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 12.9.14  新規作成 by 神田
'*              : Rev 21.8.4   No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'*              : Rev 24.11.14 V2A9-1157 勤怠シフトアプリの申請機能強化_フェーズ１（s-1176） by 吉村
'************************************************************************
'Request値
Dim xKigyoCd
Dim xShainCd
Dim xAddress
Dim xMailText
Dim xDateFrom
Dim xDateTo
'データ取得変数
Dim xSql
Dim xParameterList
Dim xCount
Dim xData()
Dim xNoticeTitle
Dim xNoticeBody
Dim xNoticeKey
Dim xNoticeCnt
Dim xNoticeTbl()
Dim xDBResult
Const CON_SHAIN_CD    = 0
Const CON_TENPO_CD    = 1
Const CON_MAILADDRESS = 2
Const CON_DATE        = 3
Const CON_FCM_TOKEN   = 4
'送信用変数
Dim objBASP
Dim xFrom_Mail
Dim xRply_To
Dim xTitle
Dim xBody
Dim xURL
Dim xIdx
Dim xResult

On Error Resume Next

	afSendMail = False


	'******************************
	'****** Request値 を取得 ******
	'******************************
	Set objBASP = Server.CreateObject("BASP21")
	xKigyoCd  = CStr(Trim(Request("selKigyo")))
	xShainCd  = CStr(Trim(Request("selShain")))
	xAddress  = CStr(Trim(Request("TxtSourceAddress")))
	xMailText = CStr(Trim(objBASP.Base64( Request("TxtSendMailText") , 5)))
	xDateFrom = CStr(Trim(Request("hidDateFrom")))
	xDateTo   = CStr(Trim(Request("hidDateTo")))
	Set objBASP = Nothing


	'***********************************
	'****** メール送信設定 を取得 ******
	'***********************************
	xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  件名"
    xSql = xSql & ", ｺﾒﾝﾄ"
    xSql = xSql & ", URL"
    xSql = xSql & ", アプリ通知_タイトル"
    xSql = xSql & ", アプリ通知_メッセージボディ"
	xSql = xSql & "   FROM M_ｼﾌﾄﾒｰﾙﾃﾝﾌﾟﾚｰﾄ "
	xSql = xSql & "  WHERE ProgramID LIKE '" & Left(Session("PROCID"),5) & "%' "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSendMail(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'データが無い場合
			Call csOutputLogTxt(err.number, "afSendMail(mail.asp):M_ｼﾌﾄﾒｰﾙﾃﾝﾌﾟﾚｰﾄにデータ無し" & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 21
			Exit Function
	End Select
	apstrMailSubject    = xData(0, 0)
	apstrMailURLComment = xData(1, 0)
	apstrMailURLAddress = xData(2, 0)
    xNoticeTitle        = xData(3, 0)
    xNoticeBody         = xData(4, 0)

    xNoticeKey = cfFormatDateTime_YYYYMMDDHHMMSS(Now) & Session("PROCID") & Session("AspitId")
    xNoticeCnt = 0
    Erase xNoticeTbl

	'*****************************************
	'****** メール送信先アドレス を取得 ******
	'*****************************************
	xSql = ""
	xSql = xSql & " SELECT M_社員.社員CD "
	xSql = xSql & "      , CASE WHEN M_社員.新店舗開始日 <= '" & xDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "      , M_社員.ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "      , CASE WHEN ISNULL(E_人員配置F.年月日,'') = '' THEN '" & xDateFrom & "' ELSE E_人員配置F.年月日 END AS 年月日 "
    xSql = xSql & "      , ISNULL(Z_APPログオン情報.FCMトークン, '') AS FCMトークン"
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "      ( SELECT 企業CD, 社員CD, MIN(年月日) AS 年月日 "
	xSql = xSql & "          FROM E_人員配置F "
	xSql = xSql & "         WHERE 企業CD = " & xKigyoCd
	xSql = xSql & "           AND E_人員配置F.年月日 BETWEEN '" & xDateFrom & "' AND '" & xDateTo & "' "
	xSql = xSql & "         GROUP BY 企業CD, 社員CD "
	xSql = xSql & "      ) E_人員配置F "
	xSql = xSql & "     ON M_社員.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = E_人員配置F.社員CD "
    xSql = xSql & "   LEFT JOIN Z_APPログオン情報 "
    xSql = xSql & "     ON Z_APPログオン情報.企業CD = M_社員.企業CD"
    xSql = xSql & "    AND Z_APPログオン情報.社員CD = M_社員.社員CD"
    xSql = xSql & "    AND EXISTS (SELECT * FROM M_勤怠基本 WHERE M_勤怠基本.企業CD = Z_APPログオン情報.企業CD AND M_勤怠基本.勤怠シフトアプリ使用フラグ = 1)"
	xSql = xSql & "  WHERE M_社員.企業CD = " & xKigyoCd
	xSql = xSql & "    AND M_社員.表示用社員CD IN (" & xShainCd & ") "
	xSql = xSql & "  UNION "
	xSql = xSql & " SELECT 0 AS 社員CD "
	xSql = xSql & "      , 0 AS 店舗CD "
	xSql = xSql & "      , '" & xAddress & "' AS ﾒｰﾙｱﾄﾞﾚｽ "
	xSql = xSql & "      , '' AS 年月日 "
    xSql = xSql & "      , '' AS FCMトークン "
	'検索データの取得
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afSendMail(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
		'データ無し時
			aplngErrorCd = 21
			Exit Function
	End Select


	'****************************
	'****** メール送信処理 ******
	'****************************
	'■ 送信元情報 ■
	xFrom_Mail = "<" & xAddress & ">"
	xRply_To   = "<" & xAddress & ">"

	'■ タイトル ■
	xTitle = apstrMailSubject

	'該当者へメール送信
	Set objBASP = Server.CreateObject("BASP21")
	For xIdx = 0 To Ubound(xData, 2)
        If xData(CON_FCM_TOKEN, xIdx) > "" Then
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
            Call xParameterList.AddVarchar(xData(CON_FCM_TOKEN, xIdx), 255) 
            xSql = xSql & ",?"  'ユーザID:nvarchar(8)
            Call xParameterList.AddVarchar(Session("LOGONID"), 8)
            xSql = xSql & ",Replace(CONVERT(VARCHAR, GETDATE(), 120),'-','/')"
            xSql = xSql & ")"
            
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afSendMail(mail_send.asp)")
            Select Case xDBResult.Code
            Case SQL_NG
                'DBエラー
                Call csOutputLogTxt(Err.Number, "afSendMail(mail.asp):アプリ通知失敗【社員CD】" & xData(CON_SHAIN_CD,xIdx), "Error",SESSION("PROCID"))
            Case Else
                'SQL_SUCCESS:成功
                Redim Preserve xNoticeTbl(1, xNoticeCnt)
                xNoticeTbl(0, xNoticeCnt) = cfSetDatetime()          '現在時刻
                xNoticeTbl(1, xNoticeCnt) = xData(CON_SHAIN_CD,xIdx) '社員CD
                xNoticeCnt = xNoticeCnt + 1
            End Select
            Set xParameterList = Nothing
            'アプリ通知・準備はココマデ
         Else
            'メール送信
		'URL作成
		xURL = apstrMailURLAddress
		xURL = xURL & "?key1=" & objBASP.Base64(CStr(Trim(xKigyoCd)), 0)
		xURL = xURL & "&key2=" & objBASP.Base64(CStr(Trim(xData(CON_TENPO_CD, xIdx))), 0)
		xURL = xURL & "&key3=" & objBASP.Base64(CStr(Trim(xData(CON_SHAIN_CD, xIdx))), 0)
		xURL = xURL & "&key4=" & objBASP.Base64(Replace(CStr(Trim(xData(CON_DATE, xIdx))), "/", ""), 0)
		'■ 本文 ■
		xBody = ""
		xBody = xBody & xMailText
		If CStr(xData(CON_SHAIN_CD, xIdx)) <> "0" Then
			xBody = xBody & vbCrlf
			xBody = xBody & vbCrlf & apstrMailURLComment
			xBody = xBody & vbCrlf & xURL
		End If

		'■ 送信 ■
		xResult = objBASP.SendMail(MAIL_SV_ADDRESS, CStr(Trim(xData(CON_MAILADDRESS, xIdx))) & vbTab & "reply-to" & vbTab & xRply_To, xFrom_Mail, xTitle, xBody,"")
		xResult = objBASP.Result

		'■ 送信結果 ■
		If xResult < 0 Then
			'エラー
			Call csOutputLogTxt(Err.Number, "afSendMail(mail.asp):メール送信失敗【社員CD】" & CStr(Trim(xData(CON_SHAIN_CD, xIdx))) & "【メールアドレス】" & CStr(Trim(xData(CON_MAILADDRESS, xIdx))), "Error",SESSION("PROCID"))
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
			xSql = xSql & "   '" & cfSetDatetime() & "' "
			If CStr(xData(CON_SHAIN_CD, xIdx)) = "0" Then
				xSql = xSql & " , "  & Session("wk_ComCD")
			Else
				xSql = xSql & " , "  & xKigyoCd
			End If
			xSql = xSql & " , "  & xData(CON_SHAIN_CD, xIdx)
			xSql = xSql & " , '" & xMailText & "' "
			xSql = xSql & " , '" & SESSION("PROCID") & "' "
			xSql = xSql & " , '" & xAddress & "' "
			xSql = xSql & " , '" & Session("LOGONID") & "' "
			xSql = xSql & " , '" & cfSetDatetime() & "' "
			xSql = xSql & " ) "
			'**** 実行 ****
			objConn.EXECUTE xSql
			If err <> 0 Then
				'ｴﾗｰ
				Call csOutputLogTxt(Err.Number, "afSendMail(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				aplngErrorCd = 99
'				Exit Function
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
                xSql = xSql & ") VALUES ("
                xSql = xSql & " ?"  'ﾒｰﾙ送信日時:varchar(19)
                Call xParameterList.AddVarchar(xNoticeTbl(0, xIdx), 19)
                xSql = xSql & ",?"  '企業CD:numeric(8,0)
                Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
                xSql = xSql & ",?"  '社員CD:numeric(9,0)
                Call xParameterList.AddNumeric(xNoticeTbl(1, xIdx), 9, 0)
                xSql = xSql & ",?"  'ﾒｰﾙ送信ｺﾒﾝﾄ:varchar(500)
                Call xParameterList.AddVarchar(xNoticeBody, 500)
                xSql = xSql & ",?"  'ProgramID:varchar(20)
                Call xParameterList.AddVarchar(SESSION("PROCID"), 20)
                xSql = xSql & ",''" 'ﾒｰﾙ送信元ｱﾄﾞﾚｽ:varchar(50)
                xSql = xSql & ",?"  'ﾕｰｻﾞID:varchar(8)
                Call xParameterList.AddVarchar(Session("LOGONID"), 8)
                xSql = xSql & ",?"  '更新日付:varchar(19)
                Call xParameterList.AddVarchar(cfSetDatetime(), 19)
                xSql = xSql & ")"
                
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afSendMail(mail.asp)")
                Select Case xDBResult.Code
                Case SQL_NG
                    'DBエラー
                    Call csOutputLogTxt(Err.Number, "afSendMail(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
                    aplngErrorCd = 99
                Case Else
                    'SQL_SUCCESS:成功
                End Select
                xParameterList.Clear()
                
                '[E_人員配置F].[アプリ通知日時]にシステム日時を登録
                xSql = ""
                xSql = xSql & "UPDATE [E_人員配置F] SET"
                xSql = xSql & " [アプリ通知日時] = GETDATE()"
                xSql = xSql & " WHERE [企業CD] = ?"             '企業CD:numeric(8,0)
                xSql = xSql & " AND [社員CD] = ?"               '社員CD:numeric(9,0)
                xSql = xSql & " AND [年月日] BETWEEN ? AND ?"   '年月日:varchar(10)
                Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
                Call xParameterList.AddNumeric(xNoticeTbl(1, xIdx), 9, 0)
                Call xParameterList.AddVarchar(xDateFrom, 10)
                Call xParameterList.AddVarchar(xDateTo, 10)
                
                Set xDBResult = cfExecuteSql(xSql, xParameterList, "afSendMail:6(mail.asp)")
                Select Case xDBResult.Code
                Case SQL_NG
                    'DBエラー
                    Call csOutputLogTxt(Err.Number, "afSendMail:6(mail.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
                    aplngErrorCd = 99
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
'*  更新履歴    : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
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
        Call csWriteErrorLog("afExecuteBatchFcm(mail.asp)", "アプリ通知失敗 BatchFcm.bat " & vNoticeKey & ":" & err.Description)
        Exit Function
    End If
    
    afExecuteBatchFcm = True
    
End Function
%>

<%
Sub asMakeHtml_MailSend()
'************************************************************************
'*  関数名      : Sub asMakeHtml_MailSend()
'*  機能概要    : メール送信画面の作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.14 新規作成 by 神田
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
Dim xIdx
Dim xHistory

	xHistory = cfHtmlEncode(apstrMailHistoryComment)
	xHistory = Replace(xHistory, vbCrLf, "<br>")
	xHistory = Replace(xHistory, vbCr, "<br>")
	xHistory = Replace(xHistory, vbLf, "<br>")
%>
<form name="frmMailSend">

	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;"><%= cfIIf(apblnUseAppApply, "通知", "メール") %>送信</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubMailClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>

<%	If aplngErrorCd <> 0 Then
	'■■エラー画面■■%>
	<table width="90%" height="200px" align="center">
	<tr>
		<td class="cell_center">
			<span class="forMessage"><%= afGetErrorMessage(aplngErrorCd) %></span>
		</td>
	</tr>
	</table>
<%	Else
	'■■一覧画面■■%>
<div>
	<%'ボタン%>
	<table style="width:95%; margin-top:10px; margin-bottom:5px;">
		<tr><td>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubMailClear" alt="入力リセット" class="img_right img_button" />
		</td></tr>
	</table>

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
			<td class="cell_header cell_center">送信メール　本文</td>
		</tr>
		<tr>
			<td class="cell_field cell_center">
				<textarea id="idTxtSendMailText" class="txtAreaClass" style="width:100%; height:100px; word-break:break-all;" maxlength="500"></textarea>
			</td>
		</tr>
	</table>

	<%'ボタン%>
	<div class="left" style="width:95%; margin-top:10px; margin-bottom:5px;">
        <% If apblnUseAppApply Then %>
        <label class="forMessage left" style="text-align:left; margin:10px 0 0 30px;">※勤怠シフトアプリを利用中の従業員にはアプリ内通知による通知、<br>　利用中でない従業員にはメールによる通知が行われます。<br>※設定した 「送信メール 本文」 はアプリ内通知には含まれません。</label>
        <img src="<%=G_CON_IMG_BTN_SUB_NOTICE_SEND%>" alt="通知送信" class="img_right img_button" id="imgSubMailSend">
        <% Else %>
		<img src="<%=G_CON_IMG_BTN_SUB_MAIL_SEND%>" alt="メール送信" class="img_right img_button" id="imgSubMailSend">
        <% End If %>
	</div>

</div>

<%
Call asMakeHtml_WaitSecond()
%>

<%	End If%>

</form>

<%
End Sub
%>