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
		<td width="75px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="500px" nowrap align="center">
			<font color="white">内容</font></td> 
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">発注想定日</td> 
 		<td nowrap align="left">その日に発注すべき納品日(背景が灰色)を求める仮想の発注日です<br>発注日は画面左上に表示されています<br><b><font color="red">最終的には発注締(発注が確定した)時点で発注日が確定します</font></b></td></tr>
	<tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">基点日</td> 
 		<td nowrap align="left">一覧画面に表示する納品日の開始日です(一度に表示できるのは8日間)</td></tr>
	<tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">発注未確定分</td> 
 		<td nowrap align="left">発注入力分で未だ締められていないデータの件数、金額です</td></tr>
	<tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap bgcolor="DarkGray" align="center">○</td> 
 		<td nowrap align="left">指定した発注日に設定されている納品日(配送日)</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">○</td> 
 		<td nowrap align="left">配送カレンダで設定された納品可能日(配送日)</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">×</td> 
 		<td nowrap align="left">納品可能日(配送日)だが締時間(締日)を過ぎた日</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center"><font color="red">&nbsp;</font></td> 
 		<td nowrap align="left">配送カレンダに設定されていない日(未配送日)</td></tr>
<%if Trim(request("hidHattyuCommentReportFlg")) = "1" then %>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center">有</font></td> 
 		<td nowrap align="left">発注コメントが登録されている納品日</td></tr>
<%end if%>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center"><font color="red">○</font></td> 
 		<td nowrap align="left">特殊カレンダで設定されたイレギュラー納品可能日(配送日)</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center"><font color="red">×</font></td> 
 		<td nowrap align="left">特殊カレンダ設定されたイレギュラー未配送日</td></tr>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
		<td nowrap align="center"><input type="checkbox" name="chkDemo"></td> 
 		<td nowrap align="left">チェックをいれて入力ボタンを押下すると複数の仕入先を切り替えながら発注入力ができます<br>
 								※ただし、背景がグレーの納品日のみ</td></tr>
    <tr height="22px" bgcolor="#ffccff">
		<td nowrap align="center">99:99</td> 
 		<td nowrap align="left">納品日当日の締時間『99:99』まで発注可能です(当日納品)</td></tr>
    <tr height="22px" bgcolor="PowderBlue">
    	<td nowrap align="center">(配送)＊＊</td> 
 		<td nowrap align="left">自社配送ｾﾝﾀｰ</td></tr>
<%if Trim(request("hidHattyuCommentReportFlg")) = "1" then %>
    <tr height="22px" bgcolor=<% = ORDER_TABLE_FIELD %>>
    	<td nowrap align="center"><input type="button" name="btnHattyuNyuryoku" value="入力" style="HEIGHT:23px;WIDTH:40px"></td> 
 		<td nowrap align="left">クリックをすると発注コメント入力画面が表示されます。</td></tr>
<%end if%>
	</table><br>
 	<input type="button" name="btnClose" onclick="parent.close();" value="閉じる">
	</center>
</BODY>
</HTML>
