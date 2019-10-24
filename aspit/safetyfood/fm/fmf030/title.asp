<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************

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

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

</head>
<body>
<table class="tblCommand" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/fmf030.gif" height="40">
	</td>
</tr>
</table>
<table class="tblTitle">
<tr>
	<td nowrap class="tdHead font01" width="60px" height="12px">
		USER</td>
	<td nowrap class="tdData" colspan="3" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td nowrap class="tdHead font01" width="60px" height="12px">
		企業名</td>
	<td nowrap class="tdData" height="12px">
		<% = Session("wk_ComName") %> </td>
</tr>
</table>

</body>
</html>