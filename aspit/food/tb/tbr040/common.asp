<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->	<% 'vbScript汎用関数（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->		        <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->		    <% 'JavaScript文記述) %>
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->		    <% 'JavaScript文記述2) %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/existstenpo/ExistsTenpoSearch.asp"-->



<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../common/vbs_pageInfomation.asp"-->
<!--#INCLUDE FILE="../tbr020/report_js.asp"-->

<!--#INCLUDE FILE="default_Common.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="js_common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="pattern.asp"-->
<!--#INCLUDE FILE="download.asp"-->
<%
'************************************************************************
'*  ファイル名　: common.asp
'*  版数　　　　: 001
'*  機能概要　　: 初期画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'*  　　　　　　: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 12.10.10 新勤怠4次(月給者・画面遷移対応) by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Const P_CON_JS_ECL = "../../common/javascript/ecl.js"
Dim apintErrorCd	'ｴﾗｰｺｰﾄﾞ
	
	'メイン
	Call asMain


Sub asMain()

Dim xBodyOnLoad

	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then Exit Sub

	' 画面の使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'ｴﾗｰｺｰﾄﾞの初期化
	apintErrorCd = ""
	xBodyOnLoad  = ""

	'帳票ﾊﾟﾀｰﾝ設定取得
	Call asPatternSet()
	
	'検索部ﾃﾞｰﾀ取得
	Call asMain_Kensaku()
	
	If Request("hidPhase") <> "UPDATE" And Request("hidPhase") <> "DELETE" Then
		If Cstr(apintErrorCd) <> "" Then
			'ｴﾗｰ時は、ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ押下不可処理
			xBodyOnLoad = "asSetPreviewDis(0);"
		End If
	End If
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tbr040/tbr040.css">
<script type="text/javascript" src="<%= P_CON_JS_ECL %>"></script>
<%
'*** 共通JavaScript/CSS の読込 ***
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csIncludeKigyoSelectHeader()
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
Call csIncludeBushoSelectHeader_Param("idBushoSelector", apblnDegugMode)
Call csIncludeKanriKubunSelectHeader()
Call csGetCookie
Call csSetCookie

'*** 個別JavaScript の読込 ***
Call asCreateJavascript()
%>
<title>勤怠集計表(従業員)</title>
</head>

<body style="margin:0px; padding:0px;" onload="<%= xBodyOnLoad %>">

<div id="idDivMain">

<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle" style="width:820px;">
		<%'タイトル用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>

<div class="divMain" id="divKensakuMeisai">
	<%'検索部%>
	<div id="divKensaku">
		<%''Call asMain_Kensaku()%>
		<%
		If Request("hidPhase") <> "UPDATE" And Request("hidPhase") <> "DELETE" Then
			If Cstr(apintErrorCd) <> "" Then
				'ｴﾗｰ表示
				Call asEditError(apintErrorCd)
				Exit Sub
			Else
				'html表示
				Call asMakeHtml_Kensaku()
			End If
		Else
			'html表示
			Call asMakeHtml_Kensaku()
		End If %>
	</div>
	<% If Request("hidPhase") = "CSV" Then
		   If Not afDownLoad() Then
	           'ｴﾗｰ表示
			   'Call asEditError(apintErrorCd)
		   End If
	   End If %>
	<%'明細部%>
	<div id="divMeisai" style="width:100%;">
	</div>
	<form action="../<%=LCase(SESSION("PROCID"))%>/default.asp" method="post" id="idFrmDL" name="frmDL" target="_self">
		<input type="hidden" name="hidPhase">
		<input type="hidden" id="idHidStrMakeDateTime" name="hidStrMakeDateTime">
		<input type="hidden" id="idHidSort" name="hidSort">
		<input type="hidden" id="idHidTenpoCd" name="hidTenpoCd">
		<%'セッションチェック用hidden項目
		Call csSessionCheck_hiddenHtml()%>
	</form>
</div>

</div>
<%
	If Request("hidBackUrl") <> "" Then
		'戻る用フォーム
%>
<form action="<% = Request("hidBackUrl") %>" method="post" name="frmBackToPrePage" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="2">
<input type="hidden" name="hidBackInfo"		 value="<% = Request("hidBackInfo") %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
	End If
%>
<div id="divReport"></div>
<div id="divPdfPatternSetArea" class="PopupWrapper">
 <% Call afCreatePatternSetHtml() %>
</div>

 
 <% If Cstr(apintErrorCd) <> "" Then
	   'ｴﾗｰ表示
		Call asEditError(apintErrorCd)
    End If

	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'ポップアップ時背景 & カレンダー
	Call csCommonDivHtml()
	'【POPUP】店舗検索画面
	Call csCreateTenpoSearchHtml()
	
	If Request("hidPhase") = "UPDATE" Or Request("hidPhase") = "DELETE" Then %>
<script language="javascript">
<!--
    asSetKensakuDisplay(0);
//-->
</script>
 <% End If%>
</body>
</html>
<%
End Sub
%>
