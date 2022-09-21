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
'*  更新履歴　　　: 2005/01/21 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">
<title>検索条件詳細</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table WIDTH="450px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="3">
		<tr height="23px">

		<td align="left" bgcolor=darkorange width="100px">
			<font color="white">検索条件名</font></td>
		<td align="left" bgcolor=darkorange width="30px">
			<font color="white">条件</font></td>
		<td align="left" bgcolor=sandybrown>
			<font color="white">&nbsp;説明</font></td></tr>

		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">企業食材</font></td>
		<td align="CENTER" bgcolor="<% = MASTER_TABLE_TITLE %>" width="30px">
			<font color="white">AND</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;業者と取引がある食材が表示されます</td></tr>

		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">使用分</font></td>
		<td align="CENTER" bgcolor="<% = MASTER_TABLE_TITLE %>" width="30px">
			<font  color="white">OR</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;使用可能な食材が表示されます</td></tr>
		
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">未使用分</font></td>
		<td align="CENTER" bgcolor="<% = MASTER_TABLE_TITLE %>" width="30px">
			<font  color="white">OR</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;現在取扱が出来ない食材が表示されます<br>
			&nbsp;(例)：取扱終了が過ぎているもの</td></tr>

		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">全店未使用</font></td>
		<td align="CENTER" bgcolor="<% = MASTER_TABLE_TITLE %>" width="30px">
			<font   color="white">OR</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;全店舗で未使用の食材が表示されます<br>
			&nbsp;(例)店舗別仕入先設定で店舗に割付が無い物<br>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;使用食材設定が無い物<br>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;店舗別食材終了設定がされている物　</td></tr>

		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">単価ｱﾝﾏｯﾁ分</font></td>
		<td align="CENTER"bgcolor="<% = MASTER_TABLE_TITLE %>" width="30px">
			<font color="white">AND</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;業者との単価が一致しないものが表示されます</td></tr>
		
	</table>
			<br>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			(検索例)<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			使用分＋単価ｱﾝﾏｯﾁ＝使用可能食材の中から単価がアンマッチ分を表示<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			使用分＋未使用食材＝使用可能な食材と未使用食材を表示表示<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			全店未使用＋未使用食材＝取扱できないもしくは使用してない食材を表示<br>
</body>
</html>