<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/07/19 Ver 001 版数を001とする  by 中本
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
</head>
<!--HTML本文開始-->
<body>
<form action="table.asp" method="post" name="frmKensaku" target="fraTable">
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td>

<table>
<tr>
<td>

	<!--情報-->
	<table WIDTH="60px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select size="1" name="hidHyojiKensu" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
		</td>
	</tr>
	<tr height="26px">
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">選択</font>
		</td>
		<td NOWRAP WIDTH="200px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<INPUT type="radio" name="chkSel" value="2">地区
			<INPUT type="radio" name="chkSel" value="4" checked>地区･店舗	
		</td>
	</tr>
	</table>

</td>
</tr>
</table>	
<input type="hidden" name="hidSyokuzaiCd" value="<% = Request("hidSyokuzaiCd") %>">
<input type="hidden" name="hidSyokuzaiID" value="<% = Request("hidSyokuzaiID") %>">

</form>
</tr></td></table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</html>
