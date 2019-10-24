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
'*  更新履歴　    : 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　by:北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">
<title>売上区分詳細</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table WIDTH="650px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0">
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="15%" colspan="2">
				<font color="white">対応</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;ローカル集信の店舗のデータにはこの設定は反映されません</td></tr>
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="10%" height="46px" rowspan="3">
				<font color="white">POSﾒｰｶｰ</font></tr>
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="5%" height="23px" rowspan="2">
				<font color="white">TEC</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;<font color="red">1:現金,2:金券,3:ｸﾚｼﾞｯﾄ</font>は固定です。金券,ｸﾚｼﾞｯﾄは複数設定も可能です</td></tr>
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;売上区分が『選択なし』の項目は、日報には<font color="red"><b>反映はされません</b></font></td></tr>
		<tr  height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="5%">
				<font color="white">NEC</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;売上区分が『選択なし』の項目は、日報上では<font color="red"><b>掛売</b></font>に合算されます</td></tr>
		<tr height="23px">	
			<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="15%" height="46px" colspan="2" rowspan="2">
				<font color="white">券売機</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;<font color="red">0:現金</font>は固定です。売上区分は｢その他｣のみ設定可能です</td></tr>
		<tr height="23px">
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				&nbsp;売上区分が『選択なし』の項目は、日報には<font color="red"><b>反映はされません</b></font></td></tr>              	
	</table>
</body>
</html>