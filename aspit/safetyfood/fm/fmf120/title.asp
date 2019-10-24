<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ?t?@?C????      : title.asp
'*  ?A??            : 001
'*  ?@?\?T?v        : ?^?C?g???a?E?d?\?|
'*  ?o?l            :
'*  ?X?V???d        : 2009/11/18  ?V?K?i??E?@by ??L?{
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報登録</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="200px" valign="top">
		<!--タイトル画像-->
			<img SRC="images/fmf120.gif" alt="商品情報ｱｯﾌﾟﾛｰﾄﾞ" WIDTH="227" HEIGHT="40">
		</td>
		<td nowrap width="20px">
		</td>
	</tr>
	</table>
	
	<table class="tblTitle">
	<tr>
		<td class="tdHead" nowrap width="100px" height="12px">
			<font class="font01">&nbsp;USER</font>
		</td>
		<td class="tdData" nowrap width="200px" height="12px">
			&nbsp;<% = Session("LogonID") %>
		</td>
	</tr>

	<tr>
		<td class="tdHead" nowrap width="60px" height="12px">
			<font class="font01">&nbsp;企業名</font>
		</td>
		<td class="tdData" nowrap height="12px">
			&nbsp;<% = Session("wk_ComName") %>
		</td>
	</tr>
	</table>	
</body>
</html>
