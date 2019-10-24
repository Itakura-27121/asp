<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　: title.asp
'*  版数　　　　: 001
'*  機能概要　　: タイトル画面を表示
'*  備考　　　　:
'*  更新履歴　　: 2011/05/27 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<body>
	<table border="0" cellspacing="0" cellpadding="0" height="45px">
		<tr>
			<td nowrap width="175px" valign="top">
				<!--タイトル画像-->
			<%If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
			'仕入先ﾛｸﾞｲﾝ時 %>
				<img src="images/ggf400_shiire.gif" width="180" height="40">
			<%Else
			'企業ﾛｸﾞｲﾝ時%>
				<img src="images/ggf400_kigyou.gif" width="180" height="40">
			<%End If%>
			</td>
		</tr>
	</table>
	<table border="1" cellspacing="1" cellpadding="2" width="200px"
						bordercolor="<%= P_CON_TABLE_BORDERCOLOR %>" 
						bordercolordark="<%= P_CON_TABLE_BORDERCOLORDARK %>" 
						bordercolorlight="<%= P_CON_TABLE_BORDERCOLORLIGHT %>">
		<tr height=12px>
			<td bgcolor="<%= P_CON_TABLE_TITLE %>" nowrap width=60px>
				<font color="white">USER</font>
			</td>
			<td bgcolor="<%= P_CON_TABLE_FIELD %>" nowrap><%= Session("LogonID") %></td>
		</tr>
		<tr height=12px>
			<td bgcolor="<%= P_CON_TABLE_TITLE %>" nowrap width=60px>
				<font color="white">企業名</font></td>
			<td bgcolor="<%= P_CON_TABLE_FIELD %>" nowrap><%= Session("wk_ComName") %></td>
		</tr>
<%	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
	'仕入先ﾛｸﾞｲﾝ時 %>
		<tr height=12px>
			<td bgcolor="<%= P_CON_TABLE_TITLE %>" nowrap width="60px">
				<font color="white">営業所名</font>
			</td>
			<td bgcolor="<%= P_CON_TABLE_FIELD %>" nowrap><%= cfSetSpace(Session("wk_BrcName")) %></td>
		</tr>
<%	End If%>
	</table>
</body>
</html>

