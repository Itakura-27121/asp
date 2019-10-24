<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common/fccommon.asp"-->
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->

<!--#INCLUDE FILE="../tar180/command_js.asp"-->
<!--#INCLUDE FILE="../tar180/common_js.asp"-->
<!--#INCLUDE FILE="../tar180/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tar180/title_js.asp"-->
<!--#INCLUDE FILE="../tar180/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.8.4 新規作成 by 神田
'*          　　　: Rev 14.10.21 includeファイルの変更 by 末永
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "予算実績表(日別)"

Const P_CON_HONBU = "TAR180" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TAR181" 'プログラムID(ジー)
Const P_CON_SOR   = "TAR182" 'プログラムID(ザー)
Const P_CON_SVR   = "TAR183" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_GRAPH      = "0"	'グラフ
Const P_CON_PHASE_PREVIEW    = "1"	'プレビュー
Const P_CON_PHASE_SEARCH     = "3"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "4"	'ページ遷移
Const P_CON_PHASE_PDFALL     = "5"	'全店舗PDF出力
Const P_CON_PHASE_PDFSELECT  = "6"	'選択店舗PDF出力

Dim apintErrCd
Dim apintShoriMode
%>





<%
Sub asMain()


	'セッションの値設定
	Call cfSessionSet
	
	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate	  = Left(cfSetDatetime(), 10)
    apintTenpoKbn	  = 0
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'検索部ﾃﾞｰﾀ取得
	If Not afKensakuMain() Then Exit Sub


End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　: Sub asCreateDefaultHtml()
'*  機能概要　　: 初期表示画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.4 新規作成 by 神田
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
'* TA共通処理Include *
Call csIncludeCommonJavascript_Ta()

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()

'* 詳細分析Include *
Call csIncludeDetailAnalyzeJavascriptHtmlHeader()

'* 共通関数Include *
Call csGetCookie
Call csSetCookie
Call csSetCookieDdown
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asCommandJavaScript()
	Call asCommonJavaScript()
	Call asKensakuJavaScript()
	Call asTitleJavaScript()
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tar180/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:840px;">
		<!--#INCLUDE FILE="../tar180/title.asp"-->
	</div>

</div>

<div class="divMain">

<%If apintErrCd = 0 Or apintErrCd = 4 Then%>
	<%'検索部%>
	<div id="divKensaku" style="width:840px;">
		<div id="divKensakuFrame" class="divKensakuFrame">
			<%Call asMakeKensakuHtml()%>
		</div>
	</div>
<%End If%>

<%If apintErrCd <> 0 Then
  'ｴﾗｰ時
		Call asMakeErrorHtml()
  Else%>

	<%'明細部%>
	<div id="divMeisai_jouken" style="width:840px;"></div>
	<div id="divMeisai_meisai"></div>

	<%'明細部(PDF出力時ﾛｰﾄﾞ用)%>
	<div id="divMeisaiForPDF" style="width:100%;"></div>

	<%'検索待機中画像
	Call csCommonAjaxWaitHtml()%>

<%End If%>

</div>

<%
Call csDetailAnalyzeDivHtml()	'詳細分析

Call csCommonDivHtml()			'共通使用div読込み用
Call csCreateTenpoSearchHtml	'【POPUP】店舗検索画面

%>

</div>
</body>
</html>
<%
End Sub
%>
