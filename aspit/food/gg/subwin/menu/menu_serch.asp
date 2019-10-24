<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: menu_serch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 新規作成
'*          　　　: Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<!--Revision 12.5.23 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title>食材検索</title>
	</head>
	<frameset frameborder="YES" border="0" rows="175,*,70"> 
		<frame name="fraHed" scrolling="auto" 
		src="hed.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
					&cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					&cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
					&cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBody" scrolling="auto" 
		src="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
					 &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					 &cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
					 &cgstrProc=<%=Request.QueryString("cgstrProc")%>">
		<frame name="fraBottom" scrolling="auto" 
		src="bottom.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
					   &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					   &cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
					   &cgstrProc=<%=Request.QueryString("cgstrProc")%>">
	</frameset>
	</html>
<%
End Sub

%>