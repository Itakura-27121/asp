
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : tenpo_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : 2009/06/04 Ver 001 版数を001とする  by 田中
'*  更新履歴　　  : 2009/07/30 Ver 9.7.30 8桁未満の企業CDの場合のバグ修正  by 大庭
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
<!-- Revision 9.7.30 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗検索</title>
</head>

<frameset frameborder="YES" border="0" rows="150,*,80"> 
	<frame name="fraHed" scrolling="auto" src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>">
	<frame name="fraBody" scrolling="auto" src="../null.asp">
	<frame name="fraBottom" scrolling="auto" src="../null.asp">
</frameset>
</html><%
End Sub
%>

