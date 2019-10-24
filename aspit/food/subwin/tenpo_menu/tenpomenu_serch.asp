
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: tenpomenu_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 新規作成
'*          　　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
<html>
<!--Revision 12.5.25 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗メニュー検索</title>
</head>
<frameset frameborder="YES" border="0" rows="195,*,65"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("hidTenpoCD")%>&aplngKigyo=<%=Request.QueryString("hidKigyoCD")%>&hidCtrl=<%=Request.QueryString("hidCtrl")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp">
</frameset>
</html><%
End Sub
%>