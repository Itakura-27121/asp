<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : data_none.asp
'*  版数            : 002
'*  機能概要        : データ無しを表示
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする  by 林田
'*                  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                  : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<title>該当データなしまたはDBエラー</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=Request("xMsg")%></strong></font>
			<p>
			<form action="Javascript:window.close();" method="post" id="form1" name="frmNothing">
				<input type="submit" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="Nothing">
			</form>
		</td>
	</tr>
	</table>
</body>
</html>
