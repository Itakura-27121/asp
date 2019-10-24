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
<title>項目説明</title>
</head>

<body>

	<center>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = ORDER_TABLE_TITLE %>"> 
		<td width="65px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="500px" nowrap align="center" colspan="2">
			<font color="white">内容</font></td> 
	<tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" rowspan="2" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">出力順</font></td> 
		<td nowrap align="left">ﾒﾆｭｰ/食材</td> 
 		<td nowrap align="left">ﾒﾆｭｰCD、食材CD順で表示。ﾒﾆｭｰは売上予測数､食材は使用数量を表示</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="left">食材/ﾒﾆｭｰ</td> 
 		<td nowrap align="left">食材CD、ﾒﾆｭｰCD順で表示。使用数量は、ﾒﾆｭｰ単位の使用数量を表示</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">表示項目</font></td> 
 		<td nowrap align="left"colspan="2">ﾒﾆｭｰ表示行、食材表示行の各行の表示を制御します</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center" bgcolor="<% = ORDER_TABLE_TITLE %>">
			<font color="white">基点納品日</font></td> 
 		<td nowrap align="left" colspan="2">指定した基点納品日から1週間(7日間)のデータを表示します。</td></tr>
	</table><br>
 	<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
	</center>
	
</BODY>
</HTML>
