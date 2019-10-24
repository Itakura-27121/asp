<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 002
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="1&quot;" CELLPADDING="1" HEIGHT="45px" style="margin-left:10px;" >
	<tr><td NOWRAP valign="top">
		<img SRC="images/fmf150.gif" HEIGHT="40"></td></tr>
	</table>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" style="margin-left:10px;" bordercolor="black">
	<tr height="22px">
		<td width="60px" nowrap class="tdHead"><font color="white">USER</font></td>
		<td NOWRAP class="tdData"><% = Session("LogonID") %></td></tr>
	<tr height="22px">
		<td NOWRAP class="tdHead"><font color="white">企業名</font></td>
		<td NOWRAP class="tdData"><% = Session("wk_ComName") %></td></tr>
	<tr height="22px">
		<td nowrap class="tdHead"><font color="white">店舗名</font></td>
		<td NOWRAP class="tdData"><% = Session("wk_BrcName") %></td></tr>
	</table>

</body>
</html>