<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>注意事項/項目説明</title>
</head>

<body>

	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">基本条件</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left" rowspan="3"><font color="white">日付指定</font></td>
		<td width="60px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>">納品日</td>
		<td width="440px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>">指定日付(納品日)に納品可能な食材の発注入力を行います</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_FIELD %>"> 
		<td width="60px" nowrap align="left">発注日</td>
		<td width="440px" nowrap align="left"><b>発注想定日</b>に配送設定されている納品日の食材の発注入力を行います</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_FIELD %>"> 
		<td width="60px" nowrap align="left">直近納品</td>
		<td width="440px" nowrap align="left"><b>発注想定日</b>からみた各食材の直近の納品日の発注入力を行います</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">科目指定</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			科目を指定して発注します(科目毎に別伝票になります)<br>
			指定無しの場合は大分類マスタで設定している科目が適用されます<br>
			<font color="red">※絞込条件ではありません</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">注意事項</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			発注日指定は<font color="red"><b>発注想定日</b></font>であり指定日までデータをプールするわけではございません<br>
			<font color="red"><b>※実際の発注日は画面左上に表示されています</b></font><br>
			基本条件を変更して再検索すると更新前のデータはクリアされます<br>	</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">絞込条件</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">発注分類</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			オーダブックに登録された食材で絞りこむことができます</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">仕入先</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			仕入先で食材を絞りこむことができます(店舗仕入先マスタ参照)<br>
			配送部門(自社配送センター)は名称の頭に『(配送)』がつきます(配送店舗設定参照)<br>
			<font color="red">※特定配送センター発注の食材がある場合はその配送センターも表示されます</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">表示順</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">注意事項</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			発注分類で絞り込んでいない場合は優先順位は無視されます</td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td nowrap align="center" colspan="3"><font color="white">その他</font></td></tr>
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="60px" nowrap align="left"><font color="white">ﾍｯﾀﾞｰ固定</font></td>
		<td width="500px" nowrap align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="2">
			一覧表示部のﾍｯﾀﾞｰ部を固定できます(スクロールしません)</td></tr>
	</table><br>
 	<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
	</center>
</BODY>
</HTML>
