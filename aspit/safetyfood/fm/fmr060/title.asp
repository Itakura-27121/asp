<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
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
			<img SRC="images/fmr060.gif" width="200" height="40" alt="商品情報登録">
		</td>
		<td nowrap width="20px">
		</td>
	</tr>
	</table>
	
	<table class="tblTitle">
	<tr>
		<td class="tdHead" width="100px" height="12px">
			<font class="font01">&nbsp;USER</font>
		</td>
		<td class="tdData" width="200px" height="12px">
			&nbsp;<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td class="tdHead">
			<font class="font01">&nbsp;企業名</font>
		</td>
		<td class="tdData">
			&nbsp;<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>

		<td class="tdHead">
			<font class="font01">&nbsp;店舗名</font>
		</td>
		<td class="tdData">
			&nbsp;<% = Session("wk_BrcName") %>
		</td>
	</tr>
	</table>	
</body>
</html>
