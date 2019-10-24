<!-- default_common -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_common.asp
'*	機能概要		: 営業日報：共通処理
'*	備考			: 
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
'モジュール定数
Const P_CON_TAR820_CSS			= "tar820.css"
Const P_CON_TITLE				= "営業日報"
Const P_CON_PHASE_INIT			= 0		'初期表示
Const P_CON_PHASE_NEXT			= 1		'次ページ遷移
Const P_CON_PHASE_PREV			= 2		'前ページ遷移
Const P_CON_PHASE_UPDATE		= 6		'更新実行
Const P_CON_PHASE_DELETE		= 7		'削除実行
Const P_CON_PAGE_MAX			= 20	'1ページ最大表示件数
Const P_CON_TENPO_SEL_MAX		= 50	'店舗選択最大数（JavaScriptで店舗選択数チェック）
Const P_CON_INTERVAL_MSEC		= 5000	'処理率チェック間隔

'モジュール変数
Dim apintPhase				'フェイズ(0:初期表示、6:更新、7:削除)
Dim apstrTitle				'タイトル文字列
Dim apstrSysDate			'システム日付
Dim apstrDefaultDate		'初期日付

Dim apTemplateListTbl()		'帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄマスタデータ
Dim apTemplateListCnt		'帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄマスタ件数
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim aplngLogonKigyoCd	'ログオン企業CD
Dim aplngLogonTenpoCd	'ログオン店舗CD
Dim apstrLogonUserId	'ログオンユーザID
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay		'月度開始日

Dim apstrMessage			'エラーメッセージ
Dim apstrDetail				'エラー詳細情報（デバッグモード用）
Dim apblnDegugMode			'デバッグモード

'デバッグモード設定
	apblnDegugMode = False
	apblnDegugMode = (Request.ServerVariables("SERVER_NAME") = "cos100")	'自マシンだけデバッグモード
'	apblnDegugMode = True

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", P_CON_LOG_NAME)
	End If
End Sub


Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	機能概要		: メイン処理。データ取得を行う。
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期表示ログ出力
    Call csOutputLogTxt(err.number, "asMain(default.asp):初期表示", "Debug", P_CON_LOG_NAME)
    
    'パラメータ取得
	If IsNumeric(Request("hidPhase")) Then
		apintPhase = CInt(Request("hidPhase"))
	Else
		apintPhase = P_CON_PHASE_INIT
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(default.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Sub
	End If
	
	apstrSysDate = Left(cfSetDatetime(), 10)
	apstrDefaultDate = apstrSysDate
	apstrTitle = P_CON_TITLE
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	apstrLogonUserId  = Session("LOGONID")
	apintTenpoKbn     = 0
	
	'帳票ﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄリスト取得
	If Not(afGetTemplateList(apTemplateListTbl, apTemplateListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'カレンダー初期選択日付取得
	If Not(afGetDefaultDate(apstrSysDate, apstrDefaultDate)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'月度開始日取得
	If Not(afGetGetsudoStartDate(apstrKitenDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, False) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If SESSION("PROCID") = "TAR821" Or SESSION("PROCID") = "TAR822" Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
			'企業マスタが登録されていません
			apstrMessage = Replace(MSG_INF005,"{0}","企業")
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		'店舗マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","店舗")
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call cfCloseDatabase
	
End Sub

Sub asHtml()
'************************************************************************
'*	関数名			: Sub asHtml 
'*	機能概要		: HTML処理。
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.7.8  新規作成 by 吉村
'************************************************************************
Dim xShowStatus
	If apstrMessage = "" Then
		xShowStatus = True
	Else
		xShowStatus = False
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_TAR820_CSS %>">
</head>
<body>
<div id="idDivMain">
	<div class="divHeader">
		<div class="divCommand">
			<%'コマンド用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="../tar820/command.asp"-->
		</div>
		<%	If apstrTitle <> "" Then %>
		<div class="divTitle">
			<%'タイトル用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="../tar820/title.asp"-->
		</div>
		<%	End If %>
	</div>
	<div class="divMain">
	<%
		If apblnDegugMode Then
			'調査用
			Dim xTargetDate
			Dim xSelKigyo
			Dim xTenpoList
			Dim xintTenpoKbn
			xTargetDate = "2011/08/01"
			xSelKigyo = "0"
			xTenpoList = "1,2,3,4,5,6,7,8,9"
			xintTenpoKbn = 0
			Response.Write "<textarea style=""width:100%;height:100px;"">"
			Response.Write "cfGetSelectedTenpoSql=["
			Response.Write cfGetSelectedTenpoSql(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, xintTenpoKbn, xSelKigyo, xTenpoList)
			Response.Write "]" & vbCrLf
			Response.Write "cfGetJissekiDataSubQuery=["
			Response.Write cfGetJissekiDataSubQuery("A_日別売上F", xTargetDate, xTargetDate, apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, xintTenpoKbn, xSelKigyo, xTenpoList, "", True)
			Response.Write "]"
			Response.Write "</textarea>"
		End If
		If xShowStatus Then
			Call asMake_Html()
		Else
			Call asMake_MessageHtml()
		End If
	%>
	</div>
	<form action="default.asp" method="post" name="frmMove" onsubmit="return false">
		<%	Call csSessionCheck_hiddenHtml() %>
		<input type="hidden" name="hidPhase">
	</form>
	<%
		'検索待機中画像
		Call csCommonAjaxWaitHtml()
		'共通Div
		Call csCommonDivHtml()
	%>
</div>
</body>
<%
	Call csIncludeCommonJavascriptHtmlHeader()
	Call csGetCookie
	Call csSetCookie
	If xShowStatus Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader()
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader()
		If SESSION("PROCID") = "TAR821" Or SESSION("PROCID") = "TAR822" Then
			'企業セレクトボックスを利用
			Call csIncludeKigyoSelectHeader()
		End If
		Call csIncludeCommonJavascript_Ta()
	End If
%>
<script type="text/javascript" language="JavaScript">
<!--
	
	history.forward();
	
<%
	If xShowStatus Then
		Call asMake_JavaScript()
		Call csFuncChkDate()
	End If
%>
//-->
</script>
</html>
<%
End Sub
%>
