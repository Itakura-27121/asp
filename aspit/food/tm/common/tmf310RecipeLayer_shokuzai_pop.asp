<!-- tmf310RecipeLayer_shokuzai_pop.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: tmf310RecipeLayer_shokuzai_pop.asp
'*  機能概要	: ポップアップ表示
'*  備考		: ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param\shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param\shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->


<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_const.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_shokuzai_pop_html.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_shokuzai_pop_js.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_common_js.asp"-->
<%
	'■変数宣言
	Dim apintDefault_ShoriMode		'食材検索処理モード
	Dim apintHyojiKbn				'0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	Dim apintNewOldKbn
	Dim apintFirstSecondKbn
	Dim apintWindowKbn				'ウィンドウ区分(0:ポップアップ 1:レイヤ)
	Dim apMenuSiyoFlg
    Dim apRequestDataMap
    Dim apintZeiHyojiKbn            '税表示区分 1:税込 2:税抜 0:レシピマスタ画面以外からの呼出時
    Dim apstrNewReserveDay
		
	call asTMF310LayerInitialize_Default
	
Sub asTMF310LayerInitialize_Default()
'************************************************************************
'*  関数名      : Sub asTMF310LayerInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考		: ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	'Call csCheckUseFunction(SESSION("PROCID"))
	
    Set apRequestDataMap = New RequestDataMap
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------	
	call asTMF310LayerRequestSet
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'初期表示
		call asTMF310LayerSyokuzaiSearchInitialize_Meisai()
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------

	'初期表示
	If apintDefault_ErrCd = 0 Then
		call asTMF310LayerDispHtml
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<%
	End If
	
    Set apRequestDataMap = Nothing
	
	
End Sub

function afTMF310LayerGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : function afTMF310LayerGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afTMF310LayerGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afTMF310LayerGetKessanDayGatsudoFlg(syokuzai_pop_vbs.asp)", agstrLogName, agblnDebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afTMF310LayerGetKessanDayGatsudoFlg(syokuzai_pop_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afTMF310LayerGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

Sub asTMF310LayerSyokuzaiSearchInitialize_Meisai()
'************************************************************************
'*  関数名      : function asTMF310LayerSyokuzaiSearchInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************

	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afTMF310LayerGetKessanDayGatsudoFlg(apstrKessanD, apintGetudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apstrKessanD, apintGetudoFlg, apstrDefMonth)
	Call csGetGetudoDate(apstrDefMonth, apstrKessanD, apintGetudoFlg,apstrKiten,apstrDateGetsudoTo)
	
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(0, aplngKigyoCd, apstrLogonId, 0, apstrKiten, agblnDebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If	
	
End Sub

Sub asTMF310LayerRequestSet
'************************************************************************
'*	ファイル名	: Sub asTMF310LayerRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	
	apstrLogonId				= Trim(Session("LogonId"))
	apintPhase 					= cfRequestToCLng("hidPhase",0)
	agstrLogName 				= cfRequestToCStr("hidLogName")
	apintDefault_ShoriMode   	= P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_KENSAKU
	apintHyojiKbn 				= cfRequestToCLng("hidHyojiKbn",0)
	aplngKigyoCd 				= cfRequestToCStr("hidSelKigyoCd")
	aplngGyotaiCd 				= cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd  				= cfRequestToCStr("hidSelTenpoCd")
	apintNewOldKbn 				= request("hidNewOldKbn")
	apintFirstSecondKbn 		= request("hidFirstSecondKbn")
	apMenuSiyoFlg 				= cfRequestToCLng("hidMenuSiyoFlg",0)
	apStrTaisyoBi 				= cfRequestToCStr("hidTaisyobi")
	apintHyojiKensu 			= CLng(Request("selKensu"))
	apStrSyoriTime 			    = cfRequestToCStr("hidStrSyoriTime")
	apintWindowKbn 				= 0
	agblnDebugMode 				= apRequestDataMap.GetBool("hidDebugMode")
	apintZeiHyojiKbn 			= apRequestDataMap.GetInt("hidZeiHyojiKbn", 0)
	apstrNewReserveDay          = cfRequestToCStr("hidNewReserveDay")
end sub

Sub asTMF310LayerDispHtml
'************************************************************************
'*	ファイル名	: Sub asTMF310LayerDispHtml
'*	版数		: 001
'*	機能概要	: 食材検索画面表示
'*	備考		:
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by H.Ishikawa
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
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
	
'--------------------------------------------------
' 全機能共通JS
'--------------------------------------------------
Call csIncludeCommonJavaScriptHtml_MainByProcId(True, G_CON_VERSION4JQUERY_OLD, SESSION("PROCID"))
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="../common/recipe_layer/tmf310_recipe.css?20130531a">
<link rel="StyleSheet" type="text/css" href="../tmf310/tmf310.css?20130531a">
<title><%= P_CON_TMF310_LAYER_TITLE_SYOKUZAI_POP%></title>
</head>
<body onunload="asClosePopup();">
<%
	'クッキー値の設定・取得用
	Call csSetCookie()
	Call csGetCookie()
	
	call asTMF310LayerCreateJavascriptHtml_Common
	
	'食材共通javascript
	call asTMF310LayerCreateJavascriptHtml_SyokuzaiSearchCommon
	
	call csRoundNumber
	call cfChgNumToStr
%>
<br>
<!--閉じるボタン(使用可)-->
<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button" onclick="window.close();">

<%		'画面表示
		call asTMF310LayerCreateSyokuzaiSearchHtml_Default()
		'仕入先検索レイヤー用
		Call csCreateShiiresakiSearchLayerHtml_Param(True)
%>
	<input type="hidden" id="hidTMF310LayerSelGyotaiCd" 	value="<%=aplngGyotaiCd%>">
	<input type="hidden" id="hidTMF310LayerSelTenpoCd" 	value="<%=aplngTenpoCd%>">
	<input type="hidden" id="hidTMF310LayerNewOldKbn"		value="<%=apintNewOldKbn%>">
	<input type="hidden" id="hidTMF310LayerFirstSecondKbn" value="<%=apintFirstSecondKbn%>">
	<input type="hidden" id="hidTMF310LayerMenuSiyoFlg" 	value="<%=apMenuSiyoFlg%>">

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         		name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" 		name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  		name="Select_Common_LogonUserId"  value="<%= apstrLogonId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   		name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     		name="Select_Common_KitenDay"     value="<%= apstrKiten %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmSyokuzaiSearch" 		/>
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" 			/>
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" 			/>
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

<script type="text/javascript">
<!--
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
// -->
</script>
<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤを使う場合は「csCommonDivHtmlSecond」に変更してください
Call csCommonDivHtmlSecond()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<% cwStr(G_CON_IMG_ICON_AJAX_WAIT) %>">
<div id="idAjaxWaitBlock">&nbsp;</div>


</body>
</html>
<%
end sub
Sub asTMF310LayerCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
【prototype】▼メッセージ表示部DIV▼<br>
<div id="idTMF310LayerCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanTMF310LayerJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

%>