<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 23.2.28-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="class.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: taf110を流用
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
	Response.Charset = "Shift_JIS"
	SESSION("PROCID") = P_CON_PROGRAM_ID

'◆◆変数宣言◆◆
Dim apintErrCd			'エラーコード
Dim apintKensakuFlg		'検索画面表示フラグ(0:表示 1:非表示)
Dim apblnKensakuData	'検索データ取得OKフラグ
Dim apintFcMode			'FCモード (0:通常、1:ジー本部、2:ザー本部、3:SVR)
Dim apintShoriMode		'処理モード (0:初期表示時 / 1:『検索実行』押下時 / 2:『更新』押下時)
Dim apstrKitenDay		'基点日
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

Dim apStrStartMode		'開始モード

'☆☆ 画面遷移用変数 ☆☆
Dim apstrCookieCount	'Cookie特定用カウント
Dim apstrDispCount		'画面遷移数特定用カウント
Dim apstrKensakuOn		'検索実行確認フラグ(自画面用)
Dim apstrSeniMotoURL	'遷移元URL
'Cookie取得変数
Dim apstrCookieURL		'Cookie遷移元URL

Dim aplngKigyoCd		'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗コード
Dim apstrLogonUserId	'ログインユーザID
Dim apstrSysDate		'システム日付取得(yyyy/mm/dd)

'検索部取得変数
Dim apintNendoFlg		'年度フラグ
Dim apingGetsudoFlg		'月度フラグ
Dim apstrKessanMonth	'決算月
Dim apstrKessanDate		'決算日
Dim apstrDateGetsudoFrom'対象期間月度FROM
Dim apstrDateGetsudoTo	'対象期間月度TO
Dim apstrDatePastFrom	'対象期間先月度FROM
Dim apstrDatePastTo		'対象期間先月度TO

'引継変数
Dim aplngSelTenpo		'選択店舗CD
Dim aplngSelIndx		'選択店舗Index
Dim apstrSelTenpoName	'選択店舗名称
Dim apstrSelUriage		'選択売上日
Dim aplngResetTenpoIdx	'Reset用店舗Index
Dim apstrResetUriage	'Reset用売上日

'--------------------------------------
'明細部取得変数
'--------------------------------------
Dim apblnInputControl	'入力制御要否(True:入力可 False:入力不可)
Dim apblnDataExistFlg	'営業日報データ存在フラグ(True:データ有り False:データ無し)

	'データ取得
	Call asGetDataMain()

	'DB接続解除
	Call cfCloseDatabase

	'画面表示
	Call asCreateDefaultHtml()
	
Sub asGetDataMain()
'************************************************************************
'*  関数名　　　: asGetDataMain()
'*  機能概要　　: メイン処理
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
Dim xBackFlg
Dim xKensakuArray

	'------------------------------
	'--- セッションチェック処理 ---
	'------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


	'------------------
	'--- 変数の設定 ---
	'------------------
	aplngKigyoCd = Session("wk_ComCD")		'ログオン企業コード
	aplngTenpoCd = Session("wk_BrcCD")		'ログオン店舗コード
	apstrLogonUserId = Session("LogonId")	'ログオンユーザーID
	apstrSysDate = Left(cfSetDatetime(),10)	'システム日付取得(yyyy/mm/dd)

	'共通変数の初期化
	apintErrCd	= 0
	apintShoriMode		= 0
	apintFcMode			= CInt(Right(Session("PROCID") ,1))
	apstrKitenDay		= 0
	apintTenpoKbn		= 0

	'StartMode(メニューに戻るボタン等の表示用変数)取得
	apStrStartMode  = CStr(Request("hidStartMode"))

	'共通引継値取得
	If CStr(Request("hidShoriMode")) <> "" Then
		apintShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		apintFcMode = CInt(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		apstrKitenDay = CInt(Trim(CStr(Request("hidKitenDay"))))
	End If

	'引数のセット
	aplngSelIndx   = Request("selTenpo")
	apstrSelUriage = Request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & Request("Taisyo_Day")
	aplngSelTenpo  = Request("hidSelTenpoCd")		'引継店舗CD
	apstrSelTenpoName = Request("hidSelTenpoName")	'引継店舗名称
	If Cstr(aplngSelIndx) = "" Then
		'初期値
		aplngSelIndx = 0
	End If
	If Request("Taisyo_Year") = "" Or Request("Taisyo_Month") = "" Or Request("Taisyo_Day") = "" Then
		'初期値はシステム日付
		apstrSelUriage = apstrSysDate
	End If
	apblnDataExistFlg = False

	'Resetボタン押下用変数
	aplngResetTenpoIdx = Request("hidResetTenpoIdx")	'Reset用店舗Index
	apstrResetUriage   = Request("hidResetUriage")		'Reset用売上日
	If Cstr(aplngResetTenpoIdx) = "" Then
		aplngResetTenpoIdx = aplngSelIndx
	End If
	If Cstr(apstrResetUriage) = "" Then
		apstrResetUriage   = apstrSelUriage
	End If


	'--------------
	'--- DB接続 ---
	'--------------
	If cfConnectDatabase = False Then
		apintErrCd = P_CON_ERR_DATABASE_ERROR
		Exit Sub
	End If

	'------------------------
	'--- 検索部のデータ取得 ---
	'------------------------
	apblnKensakuData = False
	If Not afKensakuMain() Then Exit Sub

	apblnKensakuData = True

	'------------------------
	'--- 明細部のデータ取得 ---
	'------------------------
	If Cstr(apintShoriMode) = "1" Then
		If Not afMeisaiMain() Then Exit Sub
	End If
	
	'----------------
	'--- 更新処理 ---
	'----------------
	If Cstr(apintShoriMode) = "2" Then
		If Not afTourokuMain() Then Exit Sub
	End If


End Sub

Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Dim xTitleStyle		'タイトル部のstyle
Dim xKensakuStyle	'検索部のstyle
Dim xMeisaiStyle	'明細部のstyle


	'検索画面表示/非表示フラグのセット
	Select Case Cstr(apintErrCd)
		Case "0","3","4","6","7","10","11"
			'検索画面表示
			apintKensakuFlg = 0
		Case Else
			If apblnKensakuData = True Then
				'検索画面表示
				apintKensakuFlg = 0
			Else
				'検索画面非表示
				apintKensakuFlg = 1
			End If
	End Select
	
	xTitleStyle   = "width:470px;"
	xKensakuStyle = "width:450px;margin-top:10px;"
	xMeisaiStyle  = "width:770px;padding-top:35px;"
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 共通関数Include *
Call csGetCookie
Call csSetCookie
Call cfChgStrToNum()
Call cfChgNumToStr()
'* TA共通関数 *
Call csIncludeCommonJavascript_Ta()

'* 個別のJavaScript *
Call asKensakuJavaScript()
Call asMeisaiJavaScript()

%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
<!-- SmartPhone -->
<link rel="StyleSheet" type="text/css" href="../taf990/taf990_smartphone.css?Rev=20.1.20">
<%End If%>
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%= xTitleStyle %>">
		<!--#INCLUDE FILE="title.asp"-->
	</div>

</div>

<div class="divMain">

<%If Cstr(apintKensakuFlg) = "0" Then%>
	<div id="divKensaku" class="divKensakuFrame" style="<%= xKensakuStyle %>height:auto;">
		<%'検索部
		Call asMakeKensakuHtml()%>
	</div>
<%End If%>

<%If apintErrCd <> 0 Then
  'エラー時%>
		<!--#INCLUDE FILE="error.asp"-->
<%Else%>
	
	<%If Cstr(apintShoriMode) = "1" Then%>	
	<div id="divMeisai" style="<%= xMeisaiStyle %>">
	<%	'明細部
		Call asMakeMeisaiHtml%>
	</div>
	<%End If%>

<%End If%>

</div>

<%
	Call csCommonDivHtml()		'共通使用div読込み用
	Call csCreateTenpoSearchHtml'【POPUP】店舗検索画面
%>

</div>
</body>
</html>
<%	
End Sub
%>
