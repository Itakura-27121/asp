<%@ Language=VBScript %>
<% Option Explicit %>
<!--Rev 22.7.7 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->

<!--#INCLUDE FILE="../taf100/default_js.asp"-->
<!--#INCLUDE FILE="../taf100/kensaku.asp"-->
<!--#INCLUDE FILE="../taf100/kensaku_js.asp"-->
<!--#INCLUDE FILE="../taf100/meisai.asp"-->
<!--#INCLUDE FILE="../taf100/meisai_js.asp"-->
<!--#INCLUDE FILE="../taf100/title_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要	: 初期画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.6.2 新規作成　by takaki
'*				: Rev 12.1.17 予算金額が大きい場合にオーバーフローとなるのを修正 by 鈴木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*              :   　既存バグ修正:検索開く/閉じるボタン表示制御不具合修正
'*              :     既存バグ修正:検索条件レイアウト崩れ修正
'*              :     既存バグ修正:予算比小数点以下表示不具合修正
'*              :     既存バグ修正:検索開く/閉じるボタン表示制御不具合修正(遷移先画面からの戻り時)
'*              : Rev 15.4.3 Cokkie超過対応 呼び出し共通関数を変更 by 田中
'*              : Rev 18.6.13 予算が表示されない不具合を修正(help-2681) by 末永
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.2.28  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031）営業ｺﾒﾝﾄ列を削除 by 川村
'*              : Rev 20.5.20  No.147 店舗ログイン時の売上入力画面で売上データ存在チェックが機能しない不具合(help-5518 ) by 川村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************

	Response.Charset = "Shift_JIS"
	SESSION("PROCID") = "TAF100"

'定数宣言
Const P_CON_TITLE = "売上入力"
Const P_CON_CSS_TAF100 = "../taf100/taf100.css?Rev=20.1.20"

'■変数宣言
Dim apintErrCd			'--- エラーコード
Dim apintFcMode			'--- FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintShoriMode		'--- 処理モード (0:初期表示時、1:『検索実行』押下時)
Dim apstrKitenDay		'--- 基点日
Dim apintTenpoKbn		'--- 店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

Dim apStrStartMode		'--- 開始モード
Dim apintHidstr			'--- 画面遷移ﾌﾗｸﾞ（0:遷移なし、1:他画面から遷移）			
Dim apstrnextjyoken		'--- 画面遷移条件（0:遷移なし、他:検索条件+日付
Dim apintneTenpo		'--- 画面遷移条件（0:遷移なし、他:店舗CD）

Dim aplngKigyoCd		'--- ログオン企業ｺｰﾄﾞ
Dim aplngTenpoCd		'--- ログオン店舗ｺｰﾄﾞ
Dim apstrLogonUserId	'--- ログオンユーザID
Dim apstrSysDate		'--- システム日付
Dim apintLogonTenpoKbn	'--- ログオン店舗の店舗区分

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'共通初期処理を実行
	call asCommonInitialProcess

	'HTMLを作成
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		Call asCreateDefaultHtml_ForSmartPhone()
	Else
		Call asCreateDefaultHtml()
	End If

%>

<%
Sub asCommonInitialProcess()
'************************************************************************
'*  関数名		: Sub asCommonInitialProcess()
'*  機能概要	: 共通の初期処理を実行
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*              : Rev 15.2.17 既存バグ修正:検索開く/閉じるボタン表示制御不具合修正
'************************************************************************
Dim xlen
Dim xFrom
Dim xTo

	'共通変数の初期化
	apintErrCd	= 0
	apintShoriMode		= 0
	apintFcMode			= CInt(Right(Session("PROCID") ,1))
	apstrKitenDay		= 0
	apintTenpoKbn		= 0

	apStrStartMode  = CStr(Request("hidStartMode"))
	apintHidstr		= 0
	apstrnextjyoken	= 0
	apintneTenpo	= 0

    apstrViewFlg = 0
    apintKensakuBtnOn	= 0

	'他画面から戻ってきた場合、戻りﾌﾗｸﾞで1をｾｯﾄ
	If request("hidBackflg") <> "" then		'--- 戻りフラグ取得
		apintHidstr	= 1
    End If
    
	'共通引継値取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		apintFcMode = CInt(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		apstrKitenDay = CInt(Trim(CStr(Request("hidKitenDay"))))
	End If	
	
	aplngKigyoCd = Session("wk_ComCD")		'--- ログオン企業コード
	aplngTenpoCd = Session("wk_BrcCD")		'--- ログオン店舗コード
	apstrLogonUserId = Session("LogonId")	'--- ログオンユーザーID
	apstrSysDate=left(cfSetDatetime(),10)	'--- ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	select case Session("wk_ComType")		'--- 店舗区分取得
	case 3	'--- 本部
		apintLogonTenpoKbn = 1
	case 4	'--- 店舗
		apintLogonTenpoKbn = 0
	end select
	
	'DB接続
	If cfConnectDatabase = False Then
		apintErrCd = 99
		Exit Sub
	End If	

	'■企業情報を取得
	If Not afGetHiduke() Then
		Call cfCloseDatabase
		Exit Sub
	End If
		
	'■閉店の基点日を取得
	Call csGetGetudoDate(Mid(apstrSysDate,1,7),apstrKessanD,apintGetudoFlg,apstrKitenDay,xTo)

	If Not cfCheckSelectBoxMaster(apintFcMode, aplngKigyoCd, apstrLogonUserId, false) Then
		Call cfCloseDatabase
		apintErrCd = 22
		Exit sub	
	End If

	'■店舗一覧を登録
	if not cfIsExsistTenpoList(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, false) then
		Call cfCloseDatabase
		apintErrCd = 22
		Exit Sub
	end if
	
	Call csMain_Kensaku	'--- 検索部
	
	if apintShoriMode = "1" then	
		call csMain_Meisai	'--- 明細部
	end if
	
	'DB接続解除
	Call cfCloseDatabase
	
end sub	

%>

<%
Sub asCreateDefaultHtml()
'***********************************************************************
'*  関数名		: Sub asCreateDefaultHtml()
'*  機能概要	: 初期表示画面のHTML作成（スマートフォン向け）
'*  引数		: 無し
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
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
'Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixkeyCookie()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'Call csGetCookie
'Call csSetCookie
Call csFixKeyCookie
'Call csSetCookieDdown
Call csSetFixKeyCookieDdown
Call csIncludeCommonJavascript_Ta()
'* 個別のJavaScript *
Call asCreateJavascript()
Call asCreate_TitleJavascript()	
call asCreateJavascriptForMeisai()

'■変数宣言
Dim xheight
Dim xTitleStyle		'ﾀｲﾄﾙ部のstyle

	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'SmartPhone
		xTitleStyle   = ""
	Else
		'PC・ﾀﾌﾞﾚｯﾄ
		xTitleStyle   = "width:453px;"
	End If


%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_TAF100 %>">
<title><%= P_CON_TITLE %></title>
</head>
<body>
<div id="idDivMain">
<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../taf100/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="<%= xTitleStyle %>">
		<!--#INCLUDE FILE="../taf100/title.asp"-->
	</div>

</div>

<div class="divMain">

		<br>	
<%	If apintErrCd <= 10 Then	

		'--- 赤枠の調整
		if apintLogonTenpoKbn = 0 then
			xheight = "70px"
		else
			xheight = "110px"
		end if

		if (apintShoriMode = "1"And Trim(Cstr(Request("hidKensakuDisp"))) = "0") or apstrViewFlg = 1 then	%>
			<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:<% = xheight %>;display:none;">
	<%	elseif (apintShoriMode = "1"And  request("hidDispCount") <>"") or apstrViewFlg = 1 then %>
			<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:<% = xheight %>;display:none;">
	<%	else	%>
			<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:<% = xheight %>;">	
	<%	end if
		'---検索部
		Call asKensakuHTML	%>
		</div>
<%	end if
	If apintErrCd = 0 Then	
		
		if apintShoriMode = "1" then	%>
			<div id="divMeisai" style="width:850px;padding-top:35px;">
		<%	'--- 明細部	
			call csMeisaiHTML	%>
			</div>
	<%	end if
	
	Else	%>
	
		<!--#INCLUDE FILE="../taf100/error.asp"-->
<%	End If	%>

</div>

<%'共通使用div読込み用
Call csCommonDivHtml()

'検索待機中画像
Call csCommonAjaxWaitHtml() 

'【POPUP】店舗検索画面
If apintErrCd = 0 Then
	call csCreateTenpoSearchHtml
end if
%>
</div>
</body>

</html>
<%	
End Sub
%>

<%
Sub asCreateDefaultHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asCreateDefaultHtml_ForSmartPhone()
'*  機能概要	: 初期表示画面のHTML作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%
'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
'Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeCommonJavaScriptHtml_FixkeyCookie()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'Call csGetCookie
'Call csSetCookie
Call csFixKeyCookie
'Call csSetCookieDdown
Call csSetFixKeyCookieDdown
Call csIncludeCommonJavascript_Ta()
'* 個別のJavaScript *
Call asCreateJavascript()
Call asCreate_TitleJavascript()
call asCreateJavascriptForMeisai()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_TAF100 %>">
<title><%= P_CON_TITLE %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../taf100/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
		<!--#INCLUDE FILE="../taf100/title.asp"-->
	</div>

</div>

<div class="divMain">

<%	if apintErrCd <= 10 Then	
	
		if (apintShoriMode = "1"And Trim(Cstr(Request("hidKensakuDisp"))) = "0") or apstrViewFlg = 1 then	%>
			<div id="divKensaku" class="divKensakuFrame" style="height:auto;display:none;">
	<%	elseif (apintShoriMode = "1"And  request("hidDispCount") <>"") or apstrViewFlg = 1 then %>
			<div id="divKensaku" class="divKensakuFrame" style="height:auto;display:none;">
	<%	else	%>
			<div id="divKensaku" class="divKensakuFrame" style="height:auto;">	
	<%	end if
		'---検索部
		Call asKensakuHTML_ForSmartPhone	%>
		</div>
<%	end if
	If apintErrCd = 0 Then	
		
		if apintShoriMode = "1" then	%>
			<br>
			<div style="width:96%;padding-left:2%">
		<%	'--- 明細部	
			call csMeisaiHTML_ForSmartPhone	%>
			</div>
	<%	end if
	
	Else	%>
	
		<!--#INCLUDE FILE="../taf100/error.asp"-->
<%	End If	%>

</div>

<%'共通使用div読込み用
Call csCommonDivHtml_NoFrame()

'検索待機中画像
Call csCommonAjaxWaitHtml() 

'【POPUP】店舗検索画面
If apintErrCd = 0 Then
	call csCreateTenpoSearchHtml_NoFrame
end if
%>
</body>
</html>
<%	
End Sub
%>
