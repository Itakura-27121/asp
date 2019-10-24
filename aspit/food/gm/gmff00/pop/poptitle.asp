<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@	  : 2007/11/07 Rev 7.11.7 ?V?K?i?￢  by ?c?o
'*  更新履歴　	  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>

<%
Dim aglngTirasiCd
Dim agstrKikan
Dim agstrTirasiNm
Dim agintPushFlg
Dim agintTaisyoCd
Dim agstrTaisyoNm
Dim agintSetteiTaisyo
Dim agintSeniPhase
Dim agstrWKDateTime
Dim agintTirasiTaisyoKbn

	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngTirasiCd=request("hidTirasiCd")
	agstrKikan=request("hidKikan")
	agstrTirasiNm=request("hidTirasiNm")
	agintPushFlg=request("hidPushFlg")
	agintTaisyoCd=request("hidTaisyoCd")
	agstrTaisyoNm=request("hidTaisyoNm")
	agintSetteiTaisyo=request("hidSetteiTaisyo")
	agintSeniPhase=request("hidSeniPhase")
	if cint(agintSeniPhase)<>0 then
		agstrWKDateTime=request("hidDateTime")
	else
		agstrWKDateTime=cfSetDatetime
	end if
	agintTirasiTaisyoKbn=request("hidTirasiTaisyoKbn")
	
'	call csGetCookie
%>
<body onload="frmHeadder.submit();">

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="40">
	<tr>
		<td NOWRAP width="175px" valign="top">
			<!--タイトル画像-->
			<img SRC="../images/gmff00.gif" WIDTH="200" HEIGHT="40"></td>
	</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("LogonID") %></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">企業名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("WK_ComName") %></td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("WK_BrcName") %></td>
	</tr>					
	
	<form name="frmHeadder" action="popkensaku.asp" target="fraList" method="post">
		<input type="hidden" name="selHyoujiKensuList">
		<input type="hidden" name="hidTirasiCd" value="<%=request("hidTirasiCd")%>">
		<input type="hidden" name="hidKikan" value="<%=request("hidKikan")%>">
		<input type="hidden" name="hidTirasiNm" value="<%=Trim(request("hidTirasiNm"))%>">
		<input type="hidden" name="hidPushFlg" value="<%=request("hidPushFlg")%>">
		<input type="hidden" name="hidTaisyoCd" value="<%=request("hidTaisyoCd")%>">
		<input type="hidden" name="hidTaisyoNm" value="<%=Trim(request("hidTaisyoNm"))%>">
		<input type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
		<input type="hidden" name="hidKosinPhase" value="0">
		<input type="hidden" name="hidSeniPhase" value="<%=request("hidSeniPhase")%>">
		<input type="hidden" name="hidDateTime" value="<%=Trim(agstrWKDateTime)%>">
		<input type="hidden" name="hidTirasiTaisyoKbn" value="<%=Trim(request("hidTirasiTaisyoKbn"))%>">
		<input type="hidden" name="hidBunrui" value="<%=Trim(request("hidBunrui"))%>">
	</form>
	</table>
</body>
</html>
<%
end sub
%>