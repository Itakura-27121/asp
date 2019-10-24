<%@ Language=VBScript %><% Option Explicit %>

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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/07 Rev 7.12.7 新規作成  by 山村
'************************************************************************
Dim xMsg

	select case Request("errorCd")
	case "1"
		xMsg="閲覧可能な業態が登録されていません"
	case "2"
		xMsg="閲覧可能な地区が登録されていません"
	case "3"
		xMsg="閲覧可能な客層が登録されていません"
	case "4"
		xMsg="閲覧可能な店舗が登録されていません"
	case "5"
		xMsg="企業マスタが登録されていません"
	case else
		xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
%>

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
		<font color="red"><strong><%=xMsg%><br></strong></font>
	<p>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
		<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
	</form>
	</center>
	</td></tr>
	</table>
</body>

</html>
