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
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xStrMsg
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%
call asMain

Sub asMain()

	'メッセージ作成	
	select case Request("errorCd")
	case "1"
		xStrMsg="店舗マスタに必要なデータが存在しませんでした"
	case "2"
		xStrMsg="仕入先関連マスタ(店舗仕入先/企業仕入先)に必要なデータが存在しませんでした"		
	case "3"
		xStrMsg="コントロールマスタが設定されていません<br>管理者にご連絡ください"
	case "99"
		xStrMsg="処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select

	'HTML表示
	select case Request("errorCd")
	case "10"
%>
		<font color="red" ><strong>締時間をまたいでの発注入力はできません<br></strong></font>
		<p></strong></font>
		<INPUT type="button" value="発注条件指定に戻る" style="HEIGHT: 25px; WIDTH: 130px"
		onclick="document.frmHacchujokyo.submit();" id=button1 name=button1></center></td></tr></table>
		<!--発注条件指定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
		</form>
<%
	case else	
%>
		<font color="red" ><strong><%=xStrMsg%><br></strong></font>
		<p>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1></form>
		</center></td></tr>
		</table>
<%
	end select
%>
</body>

<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</html>
<%
End sub
%>