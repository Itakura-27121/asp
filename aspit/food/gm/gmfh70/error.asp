<%@ Language=VBScript %><% Option Explicit %>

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
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/01 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>

<%
Dim xMsg

	select case Request("errorCd")
	case "1"
		xMsg="物流センターマスタに必要なデータが存在しませんでした"
	case "2"
		xMsg="物流センター取扱商品マスタに必要なデータが存在しませんでした"
	case "3"
		xMsg="大分類マスタに必要なデータが存在しませんでした"
	case "99"
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
%>
	<font color="red"><strong><%=xMsg%><br></strong></font>
	<p>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
	</form>
	</center></td></tr>
	</table>
</body>
</html>