<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@	 : 2001/08/10 Ver 001 ?A???d001?A??E?e  by ?{?e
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
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
</head>
<body>
<table border="0" cellspacing="0" cellpadding="0" align="left">
	<tr>
		<td nowrap width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="images/gbr020.gif" WIDTH="180" HEIGHT="40">
		</td>
	</tr>
	<tr>
		<td>
			<!--ログイン情報-->
			<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td bgcolor="<% = WORK_TABLE_TITLE %>" width="60px" height="12px" nowrap>
					<font color="white">USER</font>
				</td>
				<td colspan="3" NOWRAP bgcolor="<% = WORK_TABLE_FIELD %>" height="12px">
					<% = Session("LogonID") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = WORK_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
					<font color="white">企業名</font>
				</td>
				<td bgcolor="<% = WORK_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_ComName") %>
				</td>
			</tr>

			<tr>
				<td bgcolor="<% = WORK_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
					<font color="white">店舗名</font>
				</td>
				<td bgcolor="<% = WORK_TABLE_FIELD %>" height="12px" NOWRAP>
					<% = Session("wk_BrcName") %>
				</td>
			</tr>

			</table>
		</td>
	</tr>
</table>
</body>
</html>
