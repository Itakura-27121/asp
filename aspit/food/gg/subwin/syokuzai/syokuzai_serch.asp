<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: syokuzai_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾌﾚｰﾑ分割
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/13 Rev 1.0.0 版数を001とする
'*  　　　　　　　: 2005/04/28 Rev 5.4.28 配送センター対応  by toho大森
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<!-- Revision 10.6.1 -->

<%
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材検索</title>
	<!-- Revision 5.8.26 -->
	</head>
	<frameset frameborder="YES" border="0" rows="200,*,70"> 
		<frame name="fraHed" scrolling="auto" 
		src="hed.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					&cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					&cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					&cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					&cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBody" scrolling="auto" 
		src="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					 &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					 &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					 &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					 &cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBottom" scrolling="auto" 
		src="bottom.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					   &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					   &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					   &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					   &cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	</frameset>
	</html>
<%
End Sub

%>