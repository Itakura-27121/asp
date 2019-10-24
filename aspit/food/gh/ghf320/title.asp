<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="ghf320common.asp"-->
<%
'************************************************************************
'*  ファイル名　	: title.asp
'*  版数　　　　	: 001
'*  機能概要　　	: ﾀｲﾄﾙ部表示
'*  備考　　　　	:
'*  更新履歴		: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'*  更新履歴		: 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	 
<!--タイトル画像-->
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
	<td NOWRAP valign="top">
		<% if Request("hidAlertKubun") = "" then		%>
			<%	select case Cstr(SESSION("wk_ComType")) %>
			<%	case CON_SIIRE							%>
			<img SRC="images/ghf320_1.gif" WIDTH="180" HEIGHT="40">
			<%	case else								%>
			<img SRC="images/ghf320_2.gif" WIDTH="180" HEIGHT="40">
			<%	end select								%> 
		<% else %>
			<%	select case Cstr(SESSION("wk_ComType")) %>
			<%	case CON_SIIRE							%>
			<img SRC="images/ghf320_3.gif" WIDTH="200" HEIGHT="40">
			<%	case else								%>
			<img SRC="images/ghf320_4.gif" WIDTH="200" HEIGHT="40">
			<%	end select								%> 
		<% end if %>
	</td>
	</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ZAIKO_TABLE_BORDERCOLOR %>" bordercolordark="<% = ZAIKO_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ZAIKO_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" width="60px" nowrap><font color="white">USER</font></td>
		<td bgcolor="<% = ZAIKO_TABLE_FIELD %>" nowrap><% = Session("LogonID") %></td>
	</tr>
	<tr height="20px">
		<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap><font color="white">企業名</font></td>
		<td bgcolor="<% = ZAIKO_TABLE_FIELD %>" nowrap><% = Session("wk_ComName") %></td>
	</tr>
	<tr height="20px">
	<%Dim xTitleName
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		xTitleName = "営業所名"
	Else
		xTitleName = "店舗名"
	End If%>
		<td bgcolor="<% = ZAIKO_TABLE_TITLE %>" nowrap><font color="white"><%= xTitleName %></font></td>
		<td bgcolor="<% = ZAIKO_TABLE_FIELD %>" nowrap><% = cfSetSpace(Session("wk_BrcName")) %></td>
	</tr>
</table>

</body>
</html>