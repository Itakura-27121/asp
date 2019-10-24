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
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<%
Dim xMsg

	select case Request("errorCd")
	case "1"
		xMsg="企業マスタにデータがありません"
	case "2"
		xMsg="店舗マスタにデータがありません"
	case "3"
		xMsg="地区マスタにデータがありません"
	case "4"
		xMsg="業態マスタにデータがありません"
	case "5"
		xMsg="科目マスタにデータがありません"
	case "6"
		xMsg="大分類マスタにデータがありません"
	case "7"
		xMsg="店舗仕入先マスタにデータがありません"
	case "8"
	    xMsg="配送パターンマスタにデータがありません"
	case else
	'データベースエラー処理
		xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center" height="100%">
		<td NOWRAP align="center" width="100%">
			<font color="red"><strong><%=xMsg%><br></strong></font>
		<p>
	<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<INPUT type="submit" value="ﾒﾆｭｰに戻る" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
			</form>
		</td></tr></table>
</body>
</html>
