<%@ Language=VBScript %>
<% Option Explicit %>
<!-- config_inputctrl_list.asp -->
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
<!--#INCLUDE FILE="config_inputctrl_list_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_inputctrl_list.asp
'*	機能概要		: 勤怠入力制御設定一覧画面の処理
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
''************************************************************************
Dim apintResult
Dim apintKensakuHoko		'--- 検索方向
Dim apintHyojiKensu			'--- 表示件数
Dim apintRcdNum				'--- 検索開始レコード位置
Dim aplngInputCtrlCnt		'--- 勤怠コントロールマスタ件数
Dim apstrInputCtrlTbl()		'--- 勤怠コントロールマスタデータ

	'メイン処理
	Call asMain_inputCtrl

Sub asMain_inputCtrl()
'************************************************************************
'*	関数名			: Sub asMain_inputCtrl 
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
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
	
	agstrTitle			= P_CON_TITLE_CONFIG_INPUT_CTRL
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
	If Not(afGetMeisaiInputCtrlList()) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
		
	'DB切断
	Call cfCloseDatabase
	
	'HTML出力
	Call asMakeHtml_inputCtrl()
	
End Sub

Sub asMakeHtml_inputCtrl()
'************************************************************************
'*	関数名			: Sub asMakeHtml_inputCtrl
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
	Call asCreateJavascriptForCtrl_list()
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
	<!--#INCLUDE FILE="config_inputctrl_list_main.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtmlSecond() %>
</body>
</html>
<%
End Sub

Function afGetMeisaiInputCtrlList()
'************************************************************************
'*	関数名			: Function afGetMeisaiInputCtrlList
'*	機能概要		: 明細リスト取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 14.10.17 店舗絞り込みレイヤへの対応 by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

	afGetMeisaiInputCtrlList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rListCnt = 0
		Erase rListTbl
		afGetMeisaiInputCtrlList = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	If( CStr(Request("hidTenpoCd")) = "0" )Then
		xStr = xStr & " TOP 1 "
	End If
	xStr = xStr & " M_店舗.店舗CD, M_店舗.店舗名称, "
	xStr = xStr & " '企業基本設定', "
	xStr = xStr & " M_勤怠基本.締日, M_勤怠基本.締日PA, "
	xStr = xStr & " M_勤怠基本.月度ﾌﾗｸﾞ, M_勤怠基本.月度ﾌﾗｸﾞPA, "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " B_勤怠締F.締年月度, B_勤怠締F.締年月度PA, "
	xStr = xStr & " WK_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " WK_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日付  "
	xStr = xStr & " FROM M_勤怠基本 "
	'--- JOIN
	xStr = xStr & " LEFT JOIN M_店舗 ON M_勤怠基本.企業CD = M_店舗.企業CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 0) AS WM_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xStr = xStr & " AND WM_社員勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 1) AS WM_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xStr = xStr & " AND WM_PA勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 0) AS WK_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " M_勤怠基本.企業CD = WK_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 1) AS WK_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " M_勤怠基本.企業CD = WK_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xStr = xStr & " LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD "
	xStr = xStr & " AND B_勤怠締F.店舗CD = 0 "
	'--- 閉店店舗対応
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, apstrKitenbi, agstrKigyoCd, 0)
	xStr = xStr & "       ) WK_企業"
	xStr = xStr & "    ON M_勤怠基本.企業CD = WK_企業.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = WK_企業.店舗CD"
	'--- WHERE
	xStr = xStr & " WHERE M_勤怠基本.企業CD = " & agstrKigyoCd
	'店舗検索後の店舗絞り込み
	If( CStr(Request("hidTenpoCd")) <> "0" AND CStr(Request("hidTenpoCd")) <> "" )Then
		xStr = xStr & " AND M_店舗.店舗CD = " & CStr(Request("hidTenpoCd"))
	End If
	xStr = xStr & " ORDER BY M_店舗.店舗CD "
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiInputCtrlList(config_inputctrl_list.asp)")
	
	'検索データの取得
    apintResult = cfSelectPageData_CPT(xStr, Nothing, apintKensakuHoko, apintHyojiKensu, apintRcdNum, aplngInputCtrlCnt, apstrInputCtrlTbl, "afGetMeisaiInputCtrlList(config_inputctrl_list.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case apintResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
		If(CStr(Request("hidTenpoCd")) <> "0")Then
			aplngInputCtrlCnt = 0
		Else
			aplngInputCtrlCnt = 1
		End If
		Erase apstrInputCtrlTbl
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

	afGetMeisaiInputCtrlList = True
	
End Function
%>
