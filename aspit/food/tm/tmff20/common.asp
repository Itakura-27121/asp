<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="js_common.asp"-->
<%
'************************************************************************
'*	ファイル名　: common.asp
'*  版数　　　　: 001
'*  機能概要　　: 初期画面表示
'*  備考　　　　:
'*  更新履歴　　: 2012/11/01 Rev12.11.1 新規作成 by 井上
'************************************************************************

'************************************************************************
' 変数定義
'************************************************************************
Dim apintPhase            '処理フェーズ
Dim apblnBtnUpdateVisible '更新ボタン表示可否

'************************************************************************
' 定数定義
'************************************************************************
Const P_CON_PHASE_UPDATE = 1	             '更新処理
Const P_CON_TITLE = "小口現金基本マスタ"     'タイトル

	'リクエスト値の設定
	apintPhase = Request("hidPhase")	     'フェーズ
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<!-- 共通CSS -->
<% Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<!-- デコード用 -->
<% Call csIncludeCommonJavascriptHtmlHeader() %>
<title><%=P_CON_TITLE%></title>
<%
'* 個別のJavaScript *
Call asCreateJavascript()
%>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

  <body>
  <div id="idDivMain">
    <div class="divHeader">
      <div class="divCommand">
		<% 'コマンド部HTML作成 %>
		<!--#INCLUDE FILE="command.asp"-->
	  </div>
	  <div class="divTitle">
		<% 'タイトル部HTML作成 %>
		<!--#INCLUDE FILE="title.asp"-->
	  </div>
    </div>
	<div class="divMain">
		<% 'メインHTML(明細)作成 %>
		<!--#INCLUDE FILE="meisai.asp"-->
	</div>
    <%Call csCommonDivHtml()%>
  </div>
  </body>

<script Language="JavaScript">
<!--
	//更新ボタン非表示
	$("#imgUpdate").toggle(<%=apblnBtnUpdateVisible%>);
-->
</script>
</html>