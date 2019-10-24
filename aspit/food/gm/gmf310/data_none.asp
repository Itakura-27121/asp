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
'*  版数　　　　　: 001
'*  機能概要　　　: マスタ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　　　: 2006/07/10 Ver 002 ﾒｯｾｰｼﾞの見直し  by 山村
'************************************************************************
Dim xMsg
Dim xAction
Dim xbutton
	
	if Request("HyojiFLG")="2" then
		xbutton    = "閉じる"
		xAction = "Javascript:window.close();"
	else
		xbutton    = "メニュー画面へ"
		xAction = "../../menu/default.asp?hidMenuType=" & Session("WK_ComType") 
	end if
	
	select case Request("pErr")
	case "1"
		xMsg="業態マスタが登録されていません。"
	case "2"
		xMsg="店舗マスタが登録されていません。"
	case "3"
		xMsg="ﾒﾆｭｰが削除されています"
	case "98"
		xMsg="データベースの接続に失敗しました（管理者へお問い合わせください）"
	case else
		xMsg="データベースエラー（管理者へお問い合わせください）"
	end select
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<title>該当データなしまたはDBエラー</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<center><font color="red"><b><%=xMsg%></b></font><p>
		<form action=<%=xAction%> method="post" id="form1" name="form1">
		<input type="submit" value=<%=xbutton%> style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
		</form>
		</center>
	</td></tr>
	</table>
</body>
</html>
