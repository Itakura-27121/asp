
<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!-- Revision 10.11.24 by M.Iiduka -->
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
<title>従業員検索</title>
</head>
<% if CStr(Request("apstrFlg")) = "3" then %>
<frameset frameborder="YES" border="0" rows="170,*,65"> 
<% else %>
<frameset frameborder="YES" border="0" rows="200,*,65"> 
<% end if %>
	<frame name="fraHed" scrolling="auto" 
	src="hed.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrDate=<%=Request.QueryString("apstrDate")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrId=<%=Request.QueryString("apstrId")%>&apstrCd=<%=Request.QueryString("apstrCd")%>">
	<frame name="fraBody" scrolling="auto" 
	src="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrDate=<%=Request.QueryString("apstrDate")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrId=<%=Request.QueryString("apstrId")%>&apstrCd=<%=Request.QueryString("apstrCd")%>">
	<frame name="fraBottom" scrolling="auto" 
	src="bottom.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrDate=<%=Request.QueryString("apstrDate")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFlg=<%=Request.QueryString("apstrFlg")%>&apstrTenpoKbn=<%=Request.QueryString("apstrTenpoKbn")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrId=<%=Request.QueryString("apstrId")%>&apstrCd=<%=Request.QueryString("apstrCd")%>">
</frameset>
</html><%
End Sub
%>