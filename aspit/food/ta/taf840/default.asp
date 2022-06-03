<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.6.3 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../../../food/sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->

<!--#INCLUDE FILE="../taf840/default_js.asp"-->
<!--#INCLUDE FILE="../taf840/kensaku.asp"-->
<!--#INCLUDE FILE="../taf840/kensaku_js.asp"-->
<!--#INCLUDE FILE="../taf840/meisai.asp"-->
<!--#INCLUDE FILE="../taf840/meisai_js.asp"-->
<!--#INCLUDE FILE="../taf840/title.asp"-->
<!--#INCLUDE FILE="../taf840/title_js.asp"-->
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴　　	: Rev 11.7.13 新規作成　by takaki
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*                  : Rev 20.1.20  No.19_035 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                  : Rev 20.4.13  No.121 支払明細入力の支払内訳名称が消える不具合の改修の件（s-1056） by 廣瀬
'*                  : Rev 21.6.4   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*                  : Rev 22.6.3   V2A9-386 売上日報入力の入力欄移動でEnterキーが使えない件（help-7873） by 松尾
'************************************************************************

	Response.Charset = "Shift_JIS"
	SESSION("PROCID") = "TAF840"

'定数宣言
Const P_CON_TITLE = "売上値割引・支払明細入力"

'■変数宣言
Dim apintErrCd			'--- エラーコード
Dim apintFcMode			'--- FCモード (0:通常、1:ｼﾞｰ本部、2:ｻﾞｰ本部、3:SVR)
Dim apintShoriMode		'--- 処理モード (0:初期表示時、1:『検索実行』押下時、2:『更新』押下時)
Dim apstrKitenDay		'--- 基点日
Dim apintTenpoKbn		'--- 店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)

Dim apStrStartMode		'--- 開始モード

Dim apBlnImgSearchVisible	'--- 検索ボタン表示制御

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
	Call asCreateDefaultHtml()

%>

<%
Sub asCommonInitialProcess()
'************************************************************************
'*  関数名		: Sub asCommonInitialProcess()
'*  機能概要	: 共通の初期処理を実行
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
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
		apintErrCd = 32
		Exit sub	
	End If

	'■店舗一覧を登録
	if not cfIsExsistTenpoList(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, false) then
		Call cfCloseDatabase
		apintErrCd = 32
		Exit Sub
	end if
	
	Call asMain_Kensaku	'--- 検索部
	
	if apintShoriMode = "1" then	
		call asMain_Meisai	'--- 明細部
	end if
	
	If Cstr(apintShoriMode) = "2" Then
		If Not afMain_Update() Then Exit Sub	'--- 更新処理
	End If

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
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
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
Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
Call csGetCookie
Call csSetCookie
Call csSetCookieDdown
Call cfChgStrToNum()
Call cfChgNumToStr()
Call csIncludeCommonJavascript_Ta()
'* 個別のJavaScript *
Call asCreateJavascript()
Call asCreate_TitleJavascript()	
call asCreateJavascriptForMeisai()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<title><%= P_CON_TITLE %></title>
</head>
<body>
<div id="idDivMain">
<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../taf840/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:695px;">
	<%	call asTitleHTML  %>
	</div>

</div>

<div class="divMain">
	
		<br>
<%	If apintErrCd <= 30 Then	
		if apintShoriMode = "1" or apintShoriMode = "2" or apstrViewFlg = 1 then	%>
			<div id="divKensaku" class="divKensakuFrame" style="width:510px;height:140px;display:none;">
	<%	else	%>
			<div id="divKensaku" class="divKensakuFrame" style="width:510px;height:140px;">	
	<%	end if
		'---検索部
		Call asKensakuHTML	%>
		</div>
<%	end if
	If apintErrCd = 0 Then	
		
		if apintShoriMode = "1" then	%>
			<div id="divMeisai" style="width:790px;padding-top:35px;">
		<%	'--- 明細部	
			call asMeisaiHTML	%>
			</div>
	<%	end if
	
	Else	%>
		<!--#INCLUDE FILE="../taf840/error.asp"-->
<%	End If	%>

</div>

<%'共通使用div読込み用
Call csCommonDivHtml()

'【POPUP】店舗検索画面
If apintErrCd <= 30 Then
	call csCreateTenpoSearchHtml
end if
%>
</div>
</body>

</html>
<%	
End Sub
%>

