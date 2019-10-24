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
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 志藤
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2006/05/30 Ver 003 HTML整理　by 山村
'************************************************************************
Dim xMsg
select case Request("errorCd")
case "1"
	xMsg="企業仕入先マスタが登録されていません<br>企業様にお問い合わせください"
case "2"
	xMsg="取引対象店舗が登録されていません<br>企業様にお問い合わせください"
case "3"
	xMsg="取扱対象食材が登録されていません"
case "99"
	xMsg="処理がタイムアウトになりました</br>時間をおいて再度実行してください"
end select
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>納品明細書エラー</title>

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
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1></form>
	</center>
	</td></tr></table>
	
</body>
</html>