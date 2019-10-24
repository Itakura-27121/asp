<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : title.asp
'*  版数            : 002
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2004/01/15 Ver 001 版数を001とする  by toho大森
'*                  : 2006/10/02 Ver 6.10.2 伝票制御機能追加 by T.Yoshimura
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
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>出荷単価一括変更</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" Width="100%" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top" width="200px">
			<!--タイトル画像-->
			<img SRC="images/gjf130.gif" HEIGHT="40">
		</td>
	</tr>
	</table>
	<!--ログイン情報-->
	<table width=* height="50px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = REFER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">USER</font>
		</td>
		<td colspan="3" bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">営業所名</font>
		</td>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = cfSetSpace(Session("wk_BrcName")) %>
		</td>
	</tr>
	</table>
	<!--検索部ｰ-->
	<form name="frmKensaku" action="kensaku.asp" target="fraKensaku" method="post">
		<input type="hidden" name="selKensu" value="10">
		<input type="hidden" name="hidTanChgFlg" value="0">
	</form> 
</body>
</html>

