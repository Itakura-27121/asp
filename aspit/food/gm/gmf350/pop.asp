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
<title>検品区分詳細</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<body>
	<table WIDTH="650px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2">
		<tr height="23px">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">しない</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;自動検品を行いません。すべて手動で検品してください</td></tr>
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">委任</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;仕入先の変更が<font color="red"><b>常</b></font>に自動で仕入伝票に反映されます(<font color="red">単価は修正可</font>)</td></tr>
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">初回のみ</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;仕入先が出荷確定した伝票を<font color="red"><b>初回</b></font>のみ自動で検品します<br>
			&nbsp;※検品後の出荷訂正分は反映されません</td></tr>
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">発注分のみ</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<font color="red"><b>発注した伝票分</b></font>のみ自動で検品します(修正伝票も反映します)<br>
			&nbsp;※仕入先が新規で入力した伝票は検品されません</td></tr>
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
			<font color="white">変更無分のみ</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<font color="red"><b>発注した数量(金額)と差異がない伝票</b></font>のみ自動で検品します(初回のみ)<br>
			&nbsp;※仕入先が新規で入力した伝票も検品されません</td></tr>
	</table>

</body>
</html>