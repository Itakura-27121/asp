<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 002
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  更新履歴　　　: 2003/08/19 Ver 3.8.19 GMR270をｺﾋﾟｰし新規作成  by 藤田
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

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
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/orderbooksakusei_title.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>&nbsp;
	</td>
</tr>

<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>&nbsp;
	</td>	
	<%if Session("wk_ComType") = CON_SIIRE then '【仕入先】%>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="55px" height="12px" NOWRAP>
		<font color="white">営業所名</font>
	<%else%>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	<%end if%>
	</td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>&nbsp;
	</td>
</tr>
</table>

</body>
</html>