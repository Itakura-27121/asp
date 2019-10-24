<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 表画面を表示
'*  備考　　　　　: 食材地区マスタ(gmf230)の99%コピー
'*  更新履歴　　　: 2001/03/16 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 1.2.0 2002/07/08 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
var KakuninFlg = false;		//確認用フラグ(明細フレーム)
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>

<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px" width="100%">
<tr>
	<td NOWRAP width="180px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/tenposettei_title.gif" WIDTH="170" HEIGHT="40">
	</td>
<td valign="top">

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>
	</td>
</tr>
</table>
</td></tr>
</table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</html>