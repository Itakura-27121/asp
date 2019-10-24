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
'*                : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'************************************************************************

	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
%>
	<html>
	<!--Revision 12.9.9 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<title><%IF trim(Request("cgstrMenuKbn")) = "0" then Response.Write("メニュー検索") else  Response.Write("食材検索") %></title>
	</head>
	<frameset frameborder="YES" border="0" rows="175,*,70"> 
<%'Upd -S- Rev 13.7.9%>
<!--
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>&amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>&amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%> &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%> &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%> &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>   &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>   &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>   &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>">
-->
		<frame name="fraHed" scrolling="auto" src="hed.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>&amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>&amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%> &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%> &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%> &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>   &amp;cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>   &amp;cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>   &amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>&amp;cgstrHaikiDate=<%=Request.QueryString("cgstrHaikiDate")%>&amp;cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>">
<%'Upd -E- Rev 13.7.9%>
	</frameset>
	</html>
<%
End Sub

%>