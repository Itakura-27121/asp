<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : head.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー画面(ヘッダー)を表示
'*  備考　　　　　: PDA専用メニュー画面
'*  更新履歴　　  : 2008/05/09 Rev 8.5.9 新規作成  by tamura
'************************************************************************
%>

<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
	if Trim(Session("KaizoudoFlg"))="0" then
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_MENU_S_STYLESHEET%>">
<%
	else
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_MENU_B_STYLESHEET%>">
<%
	end if
%>
<base target="_top">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//-->
</script>
<%
	
	call Main
%>

<%
Sub Main()

%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr>
			<td width="80%">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<form name="frmtop" action="<%=Application("portal")%>" target="_top">
					</form>
					<tr height="40%" valign="bottom">
						<td NOWRAP align="left">
							<font color="blue"><strong>&nbsp;&nbsp;ようこそ</strong></font>
						</td>
					</tr>
					<tr height="30%" valign="middle">
						<td align="left">
							<font color="red"><strong>&nbsp;&nbsp;&nbsp;&nbsp;<%=Session("ComName")%></strong></font>
						</td>
					</tr>
					<tr height="30%" valign="middle">
						<td align="left">
							<font color="red"><strong>&nbsp;&nbsp;&nbsp;&nbsp;<%=Session("BrcName")%></strong></font>　さん
						</td>
					</tr>
				</table>
			</td>
			<td valign="bottom">
				<input type="button" name="btnLogoff" value="ログオフ" class="Logoff_Btn" onclick="frmtop.submit();">
			</td>
		</tr>
	</table>
</body>
	
</html>
<% 
End sub
%>





