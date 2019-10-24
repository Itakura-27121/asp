<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : Data_none.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<title>データなし</title>
</head>
<script language="javascript">
<!--
	history.forward(); 
-->
</script>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<font color="red" size="4"><%=request("errMsg")%></font>
		<p>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="メニューに戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>
