<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　　: title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2011/04/07 Ver 001 版数を001とする  by oisi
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->

</script>
</head>
<body>
 
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<td NOWRAP valign="top" width="200px">
		<!--タイトル画像-->
		<img src="images/ggr380.gif" WIDTH="180" HEIGHT="40">
		</td>
		<td>
		<!--ログイン情報-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font>
				</td>
				<td colspan="3" NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height="12px">
					<% = Session("LogonID") %>
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
					<font color="white">企業名</font>
				</td>
				<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_ComName") %>
				</td>
			</tr>
		</table>
		</td>
	</tr>
</table>

</body>
</html>