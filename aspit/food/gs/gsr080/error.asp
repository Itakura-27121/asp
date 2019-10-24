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
'*  ファイル名      : error.asp
'*  版数            : 003
'*  機能概要        : 該当データ無しを表示
'*  備考            :
'*  更新履歴        : 2001/04/13 Ver 001 版数を001とする  by 田中
'*                  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*					: 2010/03/24 Ver 003 SVR対応 by 樋野
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
	
-->
</script>
<title>該当データなしまたはDBエラー</title>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<%Select Case Request("errorCd")%>
			<%Case "1"%>
			<font color="red"><strong>企業マスタより決算日を取得できませんでした<br></strong></font>
			<%Case "2"%>
			<font color="red"><strong>店舗マスタに必要なデータが存在しませんでした<br></strong></font>
			<%Case "3"%>
			<font color="red"><strong>表示可能な店舗が存在しませんでした<br></strong></font>
			<%Case "99"%>
			<font color="red"><strong>データベースエラー(管理者に問い合わせてください)<br></strong></font>
		<%End Select%>
		<p>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>"
		 method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id="submit1" name="submit1">
		</form>
		</center>
	</td>
</tr>
</table>
</body>
</html>

