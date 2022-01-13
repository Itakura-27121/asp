<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : A2AU???d?\?|
'*  備考        :
'*  更新履歴    : 2009.11.4  Rev 9.11.4 ?@?@?V?K?i??E by ?r??
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
<title>商品情報履歴</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
    <div style="min-width:600px">
	<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="200px" valign="top">
		<!--タイトル画像-->
			<img SRC="images/fmf110.gif" alt="商品情報履歴" WIDTH="227" HEIGHT="40">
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
	</table>
	</div>
</body>
</html>