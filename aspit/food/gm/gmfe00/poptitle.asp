<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : poptitle.asp
'*  版数            : 001
'*  機能概要        : タイトル画面を表示
'*  備考            :
'*  更新履歴        : 2007/01/10 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック反映詳細</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	Dim xURL
	xURL = "./popmeisai.asp?hidScreenPhase=" & Request("hidScreenPhase") & "&hidSessionId=" & Request("hidSessionId")
	xURL = xURL & "&hidSakuseiJikan=" & Request("hidSakuseiJikan") & "&hidKigyoCd=" & Request("hidKigyoCd")
	xURL = xURL & "&hidKensakuJyouken=" & Request("hidKensakuJyouken") & "&hidKeyCd=" & Request("hidKeyCd")
	xURL = xURL & "&hidKeyNm=" & Request("hidKeyNm") & "&hidHattyuBunruiCd=" & Request("hidHattyuBunruiCd")
	xURL = xURL & "&hidHattyuBunruiNm=" & Request("hidHattyuBunruiNm")
	xURL = xURL & "&hidSyokuzaiKensu=" & Request("hidSyokuzaiKensu")
	xURL = xURL & "&selPopHyoujiKensu=" & Request("selPopHyoujiKensu") & "&chkSentaku=" & Request("chkSentaku")
%>

<body onload="parent.fraPopMeisai.location.href='<%=xURL%>'">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" ALIGN="TOP">
		<tr>
			<td NOWRAP WIDTH="175px" VALIGN="top">
				<img SRC="images/gmfe00_pop.gif" WIDTH="200px" HEIGHT="40px" ALT="オーダブック反映詳細">
			</td>
		</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
		 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">USER</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px"><% = Session("LogonID") %></td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">企業名</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" WIDTH="100px" HEIGHT="12px"><% = Session("WK_ComName") %></td>
		</tr>
		<tr>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_TITLE %>" WIDTH="50px" HEIGHT="12px"><font color="white">店舗名</font></td>
			<td NOWRAP BGCOLOR="<% = MASTER_TABLE_FIELD %>" HEIGHT="12px"><% = Session("WK_BrcName") %></td>
		</tr>
	</table>
</body>
</html>
