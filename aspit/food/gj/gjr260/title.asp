<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/06/09 Rev 10.6.9 新規作成 by 宮本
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

<script language="javascript">
<!--
	history.forward(); 
-->
</script>


</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP width="175px" valign="top">
	<!--タイトル画像-->
	<img SRC="images/gjr260.gif" HEIGHT="40">
	</td>
</tr>
</table>
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="150px" NOWRAP>
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="150px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">営業所名</font>
	</td>
	<td bgcolor="<% = REFER_TABLE_FIELD %>" height="12px" width="150px" NOWRAP>
		<% = cfSetSpace(Session("wk_BrcName")) %>
	</td>
</tr>

</table>

</body>
</html>