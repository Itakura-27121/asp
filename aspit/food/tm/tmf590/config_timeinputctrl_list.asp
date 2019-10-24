<%@ Language=VBScript %>
<% Option Explicit %>
<!-- config_timeinputctrl_list.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->				<% '共通SQL定義ファイル %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../tmf590/search_tenpo/default.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="config_timeinputctrl_list_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_timeinputctrl_list.asp
'*	機能概要		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面の処理
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
''************************************************************************
Dim apintResult
Dim apintKensakuHoko		'--- 検索方向
Dim apintHyojiKensu			'--- 表示件数
Dim apintRcdNum				'--- 検索開始レコード位置
Dim aplngTimeInputCtrlCnt	'--- タイムレコーダーマスタ件数
Dim apstrTimeInputCtrlTbl()	'--- タイムレコーダーマスタデータ
Dim apstrCountNmTbl()		'--- カウント名称データ

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx

    Call csCollectOperationLog("初期表示")

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrTitle			= P_CON_TITLE_CONFIG_TIMEINPUT_CTRL
	agstrUserId			= CStr(Session("LogonID"))
	agstrKigyoCd		= CStr(Session("wk_ComCD"))
	apintFcKbn			= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn		= 9
	apintHyojiKensu		= Request("hidHyojiKensu")			
	apintKensakuHoko	= Request("hidKensakuHoukou")
	apintRcdNum			= Request("hidRcdNumber")

	if apintHyojiKensu = ""  then 
		apintHyojiKensu = 10
	else
		apintHyojiKensu	= CLng(trim(cstr(Request("hidHyojiKensu"))))
	end if
	if apintKensakuHoko = "" then
		apintKensakuHoko = 0
	else
		apintKensakuHoko = CLng(trim(cstr(Request("hidKensakuHoukou"))))
	end if
	if apintRcdNum = "" then
		apintRcdNum = 0
	else
		apintRcdNum = CLng(trim(cstr(Request("hidRcdNumber"))))
	end if
	
	'ヘッダ表示制御
	agblnImgTimeZoneVisible = True
	agblnImgWorkKbnVisible = True
	apblnImgInputCtrlKbnVisible = True
	apblnImgTimeInputCtrlKbnVisible = True
	apblnImgWorkShiftTime = True
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_work_kbn.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke=False) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End if
		
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, agstrKigyoCd, agstrUserId, False) Then
		agstrMessage = MSG_ERR001
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, apstrKitenbi, False) Then
		'店舗リストが存在しません
		agstrMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'明細リスト作成
	If Not(afGetMeisaiTimeInputCtrlList(xListTbl, xListCnt)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'DB切断
	Call cfCloseDatabase
				
	'ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面表示
	Call asMakeHtml_timeInputCtrl
	
End Sub

Sub asMakeHtml_timeInputCtrl()
'************************************************************************
'*	関数名			: Sub asMakeHtml_timeInputCtrl
'*	機能概要		: HTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF590 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
	Call asCreateJavascriptForTiemCtrl_list()
	'クッキー操作関数呼出
	Call csFixKeyCookie
%>
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_SEARCH_TENPO %>"></script>
</head>
<body>
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>  
<div class="divMain">
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_timeinputctrl_list_main.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtml() %>
</body>
</html>
<%
End Sub

Function afGetMeisaiTimeInputCtrlList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiTimeInputCtrlList
'*	機能概要		: 明細リスト取得処理
'*	引数			: ByRef rListTbl：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	afGetMeisaiTimeInputCtrlList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rListCnt = 0
		Erase rListTbl
		afGetMeisaiTimeInputCtrlList = True
		Exit Function
	End If
	
	'SQL文
	xStr = ""
	xStr = xStr & " SELECT"
	If( CStr(Request("hidTenpoCd")) = "0" )Then
		xStr = xStr & " TOP 1 "
	End If
	xStr = xStr & "      M_店舗.店舗CD"
	xStr = xStr & "     ,M_店舗.店舗名称"
	xStr = xStr & "     ,'企業基本設定'"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.従業員表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.個人認証方式ﾌﾗｸﾞ"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ1表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ2表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.ｶｳﾝﾄ3表示区分"
	xStr = xStr & "     ,M_ﾀｲﾑﾚｺｰﾀﾞｰ.WEB画面ｻｲｽﾞ区分"
	xStr = xStr & "     ,WK_企業基本設定.従業員表示区分 企業従業員表示区分"
	xStr = xStr & "     ,WK_企業基本設定.個人認証方式ﾌﾗｸﾞ 企業個人認証方式ﾌﾗｸﾞ"
	xStr = xStr & "     ,WK_企業基本設定.入店ﾎﾞﾀﾝ名称 企業入店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,WK_企業基本設定.退店ﾎﾞﾀﾝ名称 企業退店ﾎﾞﾀﾝ名称"
	xStr = xStr & "     ,WK_企業基本設定.入店ﾎﾞﾀﾝ表示区分 企業入店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,WK_企業基本設定.退店ﾎﾞﾀﾝ表示区分 企業退店ﾎﾞﾀﾝ表示区分"
	xStr = xStr & "     ,WK_企業基本設定.ｶｳﾝﾄ1表示区分 企業ｶｳﾝﾄ1表示区分"
	xStr = xStr & "     ,WK_企業基本設定.ｶｳﾝﾄ2表示区分 企業ｶｳﾝﾄ2表示区分"
	xStr = xStr & "     ,WK_企業基本設定.ｶｳﾝﾄ3表示区分 企業ｶｳﾝﾄ3表示区分"
	xStr = xStr & "     ,WK_企業基本設定.WEB画面ｻｲｽﾞ区分 企業WEB画面ｻｲｽﾞ区分"
	xStr = xStr & "     ,CASE WHEN M_店舗.真FC区分 = 1 THEN CASE WHEN M_店舗.FCｵｰﾅｰ企業CD = 0 THEN M_店舗.企業CD ELSE M_店舗.FCｵｰﾅｰ企業CD END ELSE M_店舗.企業CD END FC企業CD"
	xStr = xStr & "     , M_静紋ﾊﾟｽﾜｰﾄﾞ.ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & "     , WK_企業基本設定.ﾊﾟｽﾜｰﾄﾞ 企業ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & " FROM"
	xStr = xStr & "     M_店舗"
	'--- JOIN
	xStr = xStr & "     LEFT JOIN"
	xStr = xStr & "     M_ﾀｲﾑﾚｺｰﾀﾞｰ"
	xStr = xStr & "     ON"
	xStr = xStr & "			M_店舗.企業CD = M_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD "
	xStr = xStr & "     AND"
	xStr = xStr & "			M_店舗.店舗CD = M_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD "
	xStr = xStr & "     LEFT JOIN"
	xStr = xStr & "     ("
	xStr = xStr & "        SELECT  "
	xStr = xStr & "            M_ﾀｲﾑﾚｺｰﾀﾞｰ.*,M_静紋ﾊﾟｽﾜｰﾄﾞ.ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & "        FROM M_ﾀｲﾑﾚｺｰﾀﾞｰ "
	xStr = xStr & "            LEFT JOIN M_静紋ﾊﾟｽﾜｰﾄﾞ  "
	xStr = xStr & "            ON M_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.企業CD "
	xStr = xStr & "            AND M_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.店舗CD "
	xStr = xStr & "        WHERE "
	xStr = xStr & "            M_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD = 0 "
	xStr = xStr & "     ) AS WK_企業基本設定"
	xStr = xStr & "     ON"
	xStr = xStr & "			M_店舗.企業CD = WK_企業基本設定.企業CD "
	xStr = xStr & "     LEFT JOIN M_静紋ﾊﾟｽﾜｰﾄﾞ "
	xStr = xStr & "     ON M_店舗.企業CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.企業CD "
	xStr = xStr & "   	AND M_店舗.店舗CD = M_静紋ﾊﾟｽﾜｰﾄﾞ.店舗CD "
	'--- 閉店店舗対応
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, apstrKitenbi, agstrKigyoCd, 0)
	xStr = xStr & "       ) WK_企業"
	xStr = xStr & "    ON M_店舗.企業CD = WK_企業.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = WK_企業.店舗CD"
	'--- WHERE
	xStr = xStr & " WHERE M_店舗.企業CD = " & agstrKigyoCd
	'店舗検索後の店舗絞り込み
	if( CStr(Request("hidTenpoCd")) <> "" AND CStr(Request("hidTenpoCd")) <> "0" )Then
		xStr = xStr & " AND M_店舗.店舗CD = " & CStr(Request("hidTenpoCd"))
	End If
	xStr = xStr & " ORDER BY M_店舗.店舗CD "
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiTimeInputCtrlList(config_timeinputctrl_list.asp)")
	
	'検索データの取得
    apintResult = cfSelectPageData_CPT(xStr, Nothing, apintKensakuHoko, apintHyojiKensu, apintRcdNum, aplngTimeInputCtrlCnt, apstrTimeInputCtrlTbl, "afGetMeisaiTimeInputCtrlList(config_timeinputctrl_list.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case apintResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
		aplngTimeInputCtrlCnt = 0
		Erase apstrTimeInputCtrlTbl
    Case SQL_DATA_DEL
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(apintResult) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	afGetMeisaiTimeInputCtrlList = True
	
End Function
%>


<%
Function afGetCountNmData(vFCOwnerCD, rOwnerKigyoCD)
'************************************************************************
'*  関数名　　		: function afGetCountNmData() 
'*  機能概要　		: カウント名称ﾃﾞｰﾀを取得
'*  引数　　　		: vFCOwnerCD	：FCｵｰﾅｰ企業CD
'*		　　　		: rOwnerKigyoCD	：FCｵｰﾅｰ企業ｺｰﾄﾞ
'*  戻り値　　		: 成功時:true / 失敗時:false
'*  備考　　　		: 
'*	更新履歴		: Rev 12.7.27 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xData
Dim xCnt
Dim xResultCode

	afGetCountNmData = False
	
	'■FC店舗設定を確認
	xStr = ""
	xStr = xStr & "SELECT FC店舗設定"
	xStr = xStr & "  FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & vFCOwnerCD
	xStr = xStr & "   AND FC店舗設定 = 1 "
	'店舗CDﾃﾞｰﾀ取得
    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xData, "afGetCountNmData(config_timeinputctrl_list.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	'ﾃﾞｰﾀ有り⇒FCｵｰﾅｰ企業
		rOwnerKigyoCD = vFCOwnerCD		'-- FCｵｰﾅｰ企業
    Case SQL_DATA_NONE
		rOwnerKigyoCD = agstrKigyoCd	'-- ﾛｸﾞｲﾝ企業
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	'■登録用ﾏｽﾀﾃﾞｰﾀ取得SQL文作成
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "     CASE WHEN (ｶｳﾝﾄ1名称 = '' or ｶｳﾝﾄ1名称 IS NULL) THEN '(カウント１)' ELSE ｶｳﾝﾄ1名称 END"
	xStr = xStr & "     ,CASE WHEN (ｶｳﾝﾄ2名称 = '' or ｶｳﾝﾄ2名称 IS NULL) THEN '(カウント２)' ELSE ｶｳﾝﾄ2名称 END"
	xStr = xStr & "     ,CASE WHEN (ｶｳﾝﾄ3名称 = '' or ｶｳﾝﾄ3名称 IS NULL) THEN '(カウント３)' ELSE ｶｳﾝﾄ3名称 END"
	xStr = xStr & " FROM"
	xStr = xStr & "     M_勤怠基本"
	'--- WHERE
	xStr = xStr & " WHERE"
	xStr = xStr & "		M_勤怠基本.企業CD = " & rOwnerKigyoCD
	Call asOutputDebugModeSqlLogTxt("afGetCountNmData(config_timeinputctrl_list.asp)")

	'検索データの取得
    xResultCode = cfSelectArrayData_CPT(xStr, Nothing,xCnt,apstrCountNmTbl, "afGetCountNmData(config_timeinputctrl_list.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetCountNmData = True

End Function
%>