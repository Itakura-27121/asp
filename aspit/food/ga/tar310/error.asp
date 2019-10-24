<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ファイル名	: error.asp
'*  版数			: 001
'*  機能概要		: エラー表示
'*  備考			:
'*  更新履歴　　	: 2002/08/08 Ver 001 版数を001とする  by 中本
'*  更新履歴　　	: 2004/10/29 Ver 002 ソースを見やすく全面修正  by 山村
'************************************************************************
Dim xMsg

	select case Request("errorCd")
	case "1"
		xMsg="企業マスタより決算月・決算日を取得できませんでした"
	case "2"
		xMsg="店舗マスタに必要なデータが存在しませんでした"
	case else
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<font color="red"><b><%=xMsg%><br></b></font>
		<p>
	<!--ﾒﾆｭｰ画面に戻る-->
	<!--
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
	</form>
	-->
	</td></tr></table>
	
</body>
</html>