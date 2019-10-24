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
'*  ファイル名　: kigyo_zaiko.asp
'*  版数　　　　: 001
'*  機能概要　　: 企業検索ｻﾌﾞｳｨﾝﾄﾞｳを表示
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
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
<title>企業検索</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<frameset frameborder="YES" border="0" rows="150,*,70">
	<frame name="fraHead" scrolling="auto" src="head.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&apstrShiire=<%=Request.QueryString("apstrShiire")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	<frame name="fraBody" scrolling="auto" src="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&apstrShiire=<%=Request.QueryString("apstrShiire")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
	<frame name="fraBottom" scrolling="auto" src="bottom.asp?selKigyo=<%=Request.QueryString("selKigyo")%>&apstrShiire=<%=Request.QueryString("apstrShiire")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>">
</frameset>
</html>
<%
End Sub
%>