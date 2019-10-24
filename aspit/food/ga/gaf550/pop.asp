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
'*  ファイル名　  : pop.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 新規作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/02/02 Ver 001 版数を001とする  by 元野
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">
<title>差額計算式</title>
<%
	Dim agintpopPhase
	Dim agColor(1,2)
	
	agintpopPhase = Request("hidPopPhase")		'フェイズ設定		

	agColor(0,agintpopPhase-1)="<b>"
	agColor(1,agintpopPhase-1)="</b>"

%>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table WIDTH="700px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0">
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" colspan="2">
				<font color="white">入力差額(支払明細)</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=agColor(0,0)%>&nbsp;現金＋ｸﾚｼﾞｯﾄ＋金券＋ｸｰﾎﾟﾝ(釣銭有)＋ｸｰﾎﾟﾝ(釣銭無)＋売掛金＋その他－支払明細合計<%=agColor(1,0)%></td></tr>
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" colspan="2">
				<font color="white">入力差額(割引明細)</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=agColor(0,1)%>&nbsp;割引＋値引＋販促券－割引明細合計<%=agColor(1,1)%></td></tr>
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" colspan="2">
				<font color="white">売上入力差額</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=agColor(0,2)%>&nbsp;総売上＋ｻｰﾋﾞｽ料＋消費税－支払明細合計－割引明細合計-端数値引<%=agColor(1,2)%></td></tr>
	</table>
		<input type="hidden" name="hidPopPhase" value="<%=agintpopPhase%>">
</body>
</html>