<!-- syokuzai_pop_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
    
'************************************************************************
'*  ファイル名  : syokuzai_pop_vbs.asp
'*  機能概要    : ポップアップ表示
'*  備考        : ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_pop.asp』を使用しています★★★
'*              : ★★★レシピ設定レイヤ以外での食材検索ではこのファイルが使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/common_js.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_pop_html.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_pop_js.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_common_js.asp"-->
<%
	'■変数宣言
	Dim apintDefault_ShoriMode		'食材検索処理モード
	Dim apintHyojiKbn				'0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	Dim apintNewOldKbn
	Dim apintFirstSecondKbn
	Dim apintWindowKbn				'ウィンドウ区分(0:ポップアップ 1:レイヤ)
	Dim apMenuSiyoFlg
		
	call asInitialize_Default
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------	
	call asRequestSet
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'初期表示
		Call asSyokuzaiSearchInitialize_Meisai()
		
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
		call asDispHtml
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<%
	End If
	
	
	
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(syokuzai_pop_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(syokuzai_pop_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CInt(xTempTbl(0,0))
		rintGatsudoFlg    = CInt(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function

Sub asSyokuzaiSearchInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asSyokuzaiSearchInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apstrKessanD, apintGetudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apstrKessanD, apintGetudoFlg, apstrDefMonth)
	Call csGetGetudoDate(apstrDefMonth, apstrKessanD, apintGetudoFlg,apstrKiten,apstrDateGetsudoTo)
	
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(0, aplngKigyoCd, apstrLogonId, 0, apstrKiten, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If	
	
End Sub

Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	版数		: 001
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	
	aplngKigyoCd				= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonId				= Trim(Session("LogonId"))
	apintPhase 					= cfRequestToCInt("hidPhase",0)
	apstrLogName 				= cfRequestToCStr("hidLogName")
	apintDefault_ShoriMode   	= P_CON_SYOKUZAI_POP_MODE_KENSAKU
	apintHyojiKbn 				= cfRequestToCInt("hidHyojiKbn",0)
	aplngKigyoCd 				= Trim(CStr(Session("wk_ComCD")))
	aplngGyotaiCd 				= cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd  				= cfRequestToCStr("hidSelTenpoCd")
	apintNewOldKbn 				= request("hidNewOldKbn")
	apintFirstSecondKbn 		= request("hidFirstSecondKbn")
	apMenuSiyoFlg 				= cfRequestToCInt("hidMenuSiyoFlg",0)
	apStrTaisyoBi 				= cfRequestToCStr("hidTaisyobi")
	apintHyojiKensu 			= Cint(Request("selKensu"))
	apintWindowKbn 				= 0
end sub

Sub asDispHtml
'************************************************************************
'*  ファイル名  : Sub asDispHtml
'*  機能概要    : 食材検索画面表示
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
Call csIncludeCommonJavascriptHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="tmf310.css?Rev=22.1.20">
<title><%= P_CON_TITLE_SYOKUZAI_POP%></title>
</head>
<body>
<%
	'クッキー値の設定・取得用
	Call csSetCookie()
	Call csGetCookie()
	
	call asCreateJavascriptHtml_Common
	
	'食材共通javascript
	call asCreateJavascriptHtml_SyokuzaiSearchCommon
	
	call csRoundNumber
	call cfChgNumToStr
%>
<br>
<!--閉じるボタン(使用可)-->
<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button" onclick="window.close();">

<%		'画面表示
		Call asCreateSyokuzaiSearchHtml_Default()
		'仕入先検索レイヤー用
		Call csCreateShiiresakiSearchLayerHtml_Param(True)
%>
	<input type="hidden" id="hidSelGyotaiCd" 	value="<%=aplngGyotaiCd%>">
	<input type="hidden" id="hidSelTenpoCd" 	value="<%=aplngTenpoCd%>">
	<input type="hidden" id="hidNewOldKbn"		value="<%=apintNewOldKbn%>">
	<input type="hidden" id="hidFirstSecondKbn" value="<%=apintFirstSecondKbn%>">
	<input type="hidden" id="hidMenuSiyoFlg" 	value="<%=apMenuSiyoFlg%>">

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
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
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
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>


</body>
</html>
<%
end sub
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
【prototype】▼メッセージ表示部DIV▼<br>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>