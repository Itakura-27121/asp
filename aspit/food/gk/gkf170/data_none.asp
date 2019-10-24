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
'*  ファイル名　  : data_none.asp
'*  版数　　　　　: 002
'*  機能概要　　　: エラー時ＨＴＭＬを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/26 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>該当データなしまたはDBエラー</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
Dim xMsg

	select case cint(Request("pErr"))
	case SQL_DATA_NONE
		xMsg = "締対象の仕入先がありません"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
%>	

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center"><font color="red"><b><%=xMsg%></b></font>
			<p>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
		</form></td></tr>
	</table>
</body>
</html>
