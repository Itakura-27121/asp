<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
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
			<img src="images/fmf100.gif" height="40">
		</td>
	</tr>
</table>
<table class="tblTitle">
	<tr>
		<td  class="tdHead font01" width="60px" height="12px">
			USER</td>
		<td  class="tdData" colspan="3" height="12px" width="150px">
			<nobr><% = Session("LogonID") %></nobr>
		</td>
	</tr>
	<tr>
		<td  class="tdHead font01" width="60px" height="12px">
			企業名</td>
		<td  class="tdData" height="12px" width="150px">
			<nobr><% = Session("wk_ComName") %></nobr>
		</td>
	</tr>
</table>
</body>
</html>