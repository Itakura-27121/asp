<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : error.asp
'*  機能概要    : 該当データ無しを表示
'*  備考        : 
'*  更新履歴    : Rev 13.7.12 アイビー向け開発のためggr170より分割し作成 by 江崎
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>

<html>
<head>
</head>

<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<%
	select case Request("errorCd")
	Case "0"
		'企業マスタより決算月・決算日を取得できませんでした。
		%>
		<font color="red"><strong><%=MSG_INF009%><br></strong></font>
		<%
	Case "1"
		'店舗マスタに必要なデータが存在しませんでした。
		%>
		<font color="red"><strong><%=Replace(MSG_INF006, "{0}", "店舗マスタ")%><br></strong></font>
		<%
	Case "2"
		'部門マスタに必要なデータが存在しませんでした。
		%>
		<font color="red"><strong><%=Replace(MSG_INF006, "{0}", "部門マスタ")%><br></strong></font>
		<%
	Case "3"
		'在庫基本マスタに必要なデータが存在しませんでした。
		%>
		<font color="red"><strong><%=Replace(MSG_INF006, "{0}", "在庫基本マスタ")%><br></strong></font>
		<%
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		%>
		<font color="red"><strong><%=MSG_INF007%><br></strong></font>
		<%
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		%>
		<font color="red"><strong><%=MSG_ERR001%><br></strong></font>
		<%
	Case Else
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		%>
		<font color="red"><strong><%=MSG_ERR001%><br></strong></font>
		<%
	end select
	%>
	<p>
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1"></form>
	</td></tr></table>
	</center>
</body>
</html>

