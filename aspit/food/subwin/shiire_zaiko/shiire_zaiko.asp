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
'*  ファイル名　　: shiire_zaiko.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

'HTML文作成
%>
<html>
<!-- Revision 11.6.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>仕入先検索</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<frameset frameborder="YES" border="0" rows="150,*,70">
	<frame name="fraHead" scrolling="auto" src="head.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
</frameset>
</html>
<%
End Sub
%>