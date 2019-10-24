<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　: 食材地区マスタ(gmf230)の99%コピー
'*  更新履歴　　　: 2001/03/08 Ver 001 版数を001とする  by 志藤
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
<TABLE WIDTH=100% HEIGHT=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0><TR><TD>
<!--情報-->
<table WIDTH="60px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
		<font color="white">表示件数</font>
	</td>
</tr><tr>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
		<select size="1" name="hidHyojiKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>件
	</td>
</tr>
</table>
<input type="hidden" name="hidKigyoCd" value="<% =  Request("hidKigyoCd") %>">
<input type="hidden" name="hidSyokuzaiCd" value="<% = Request("hidSyokuzaiCd") %>">
</form>
</TR></TD></TABLE>
</body>
<SCRIPT Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</html>
