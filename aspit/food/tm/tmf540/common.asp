<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="command.asp"-->
<!--#INCLUDE FILE="title.asp"-->
<!--#INCLUDE FILE="js_common.asp"-->
<%
'************************************************************************
'*	ファイル名　: common.asp
'*  版数　　　　: 001
'*  機能概要　　: 初期画面表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/20 Rev11.5.20 新規作成 by 池松
'*			    : Rev12.4.12 新勤怠2次フェーズ対応（テンポス要望分）by 佐藤
'************************************************************************

'************************************************************************
' 変数定義
'************************************************************************
Dim agintErrFlg           'ｴﾗｰ判定ﾌﾗｸﾞ
Dim agintPhase            '処理フェーズ
Dim aglngGyotaiCd		  '業態CD

Dim agstrBtnUpdateVisible '更新ボタン表示可否
Dim agstrBtnDelVisible	  '削除ボタン表示可否
Dim agstrTitle

'************************************************************************
' 定数定義
'************************************************************************
CONST P_CON_PHASE_UPDATE = 1	'更新処理
CONST P_CON_PHASE_DELETE = 9	'削除処理
CONST P_CON_PHASE_SEARCH = 10	'業態リスト表示
CONST P_CON_PHASE_SEARCH_S = 11 '閾値設定リスト表示

CONST P_CON_PHASE_SHIKII_M = 20 '閾値設定
CONST P_CON_PHASE_SHIKII_U = 21 '閾値設定(更新処理)
CONST P_CON_PHASE_SHIKII_D = 29 '閾値設定(削除処理)

CONST P_CON_PHASE_HANSOKU_M = 30 '販促設定
CONST P_CON_PHASE_HANSOKU_U = 31 '販促設定(更新処理)

CONST P_CON_TITLE = "売上基本マスタ" ' プログラム名
CONST P_CON_TITLE_KIHON = "基本設定" ' 検索画面タイトル名（基本設定）
CONST P_CON_TITLE_SHIKII = "閾値設定" ' 検索画面タイトル名（閾値設定）
CONST P_CON_TITLE_HANSOKU = "販促設定" ' タイトル名（販促設定）
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js"


	'初期化
	agstrBtnUpdateVisible = "hidden"
	agstrBtnDelVisible = "hidden"
	
	'リクエスト値の設定
	agintPhase = Request("hidPhase")	'フェーズ
	aglngGyotaiCd = Request("hidGyotaiCd")	'業態CD
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<!-- 共通CSS -->
<% Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="tmf540.css">
<!-- デコード用 -->
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<% Call csIncludeCommonJavascriptHtmlHeader() %>
<title><%=P_CON_TITLE%></title>
<%
'* 個別のJavaScript *
Call asCreateJavascript()
Call csGetCookie
Call csSetCookie
%>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

  <body onload="asjOnLoad();">
    <div class="divHeader">
      <div class="divCommand">
		<% 'コマンド部HTML作成 %>
		<%Call asMakeHtml_Command()%>
	  </div>

	  <div class="divTitle">
		<% 'タイトル部HTML作成 %>
		<%
		select case cint(agintPhase)
		case P_CON_PHASE_SEARCH_S,P_CON_PHASE_SHIKII_M,P_CON_PHASE_SHIKII_U,P_CON_PHASE_SHIKII_D
			agstrTitle = P_CON_TITLE_SHIKII
		case P_CON_PHASE_HANSOKU_M,P_CON_PHASE_HANSOKU_U
			agstrTitle = P_CON_TITLE_HANSOKU
		case else
			agstrTitle = P_CON_TITLE
		end select
		
		Call asMakeHtml_Title()
		
		%>
	  </div>

	  <div class="divMain">
		<% 'メインHTML(明細)作成 %>
		<!--#INCLUDE FILE="meisai.asp"-->
	  </div>
    </div>
    <br />
    <%Call csCommonDivHtml()%>
  </body>
  
<script Language="JavaScript">
<!--
    function asjOnLoad() {
	    // 画面表示初期処理
		asInitDisp('<%=agintPhase%>', '<%=agintBunsekiKbn%>', '<%=agintSeigyokbn%>',  '<%=aglngGyotaiCd%>', '<%=agintErrFlg%>');
	}
	
	// 更新・削除のボタン表示制御
	imgDelete.style.visibility = '<%=agstrBtnDelVisible%>';
	imgUpdate.style.visibility = '<%=agstrBtnUpdateVisible%>';
-->
</script>
</html>