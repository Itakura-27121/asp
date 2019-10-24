<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 地区無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/24 Ver 001 版数を001とする  by 山村
'*          　　　: 2012/08/24 エラー内容追加(4)  by tamura
'************************************************************************
	Dim xMsg

	Select Case Request("hiErr")
		Case 0
			xMsg = "企業マスタに必要なデータが存在しませんでした"
		Case 1
			xMsg = "店舗マスタに必要なデータが存在しませんでした"
		Case 2
			xMsg = "科目マスタに必要なデータが存在しませんでした"
		Case 3
			xMsg = "選択可能な仕入先が存在しませんでした"
		Case 4
			xMsg = "不正な起動処理が行われました。<br>メニューに戻ってやり直してください。"
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
	
%>
<%if Request("hiErr") <> 4 then%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>該当データなしまたはDBエラー</title>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<font color="red" ><strong><% =xMsg %></strong></font>
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
			<input type="submit" value="ﾒﾆｭｰへ戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
		</form>
	</td>
</tr>
</table>	
</body>
</html>
<%else%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Cstr(Trim(Session("LogonDevice")))%>
<%Case G_CON_IPAD%>
<meta name="viewport" content="width=device-width, maximum-scale=1, maximum-scale=1, user-scalable=no">
<%Case G_CON_IPHONE%>
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%Case Else%>
<%End Select%>
<LINK rel="StyleSheet" type="text/css" href="<%=ERROR_STYLESHEET%>">
<TITLE>メニュー二重起動エラー</TITLE>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</HEAD>
<BODY>
<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<TR align="center"><TD NOWRAP align="center">
<CENTER><FONT color="white"><b><%=xMsg%></b></FONT>
<P>
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent">
<INPUT type="submit" value="ﾒﾆｭｰへ戻る" class="btn" id=submit2 name=submit2>
</FORM>
</CENTER>
</TD></TR>
</TABLE>
</BODY>
</HTML>
<%end if%>
