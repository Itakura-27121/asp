<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　: 2010/04/16 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>
</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	'HTML作成
	call asMakeHTML

End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
	<body>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table ALIGN="center"><tr height="10px"><td></td></tr></table>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<!-- 
	    <tr>
		<td bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
			<font color="white">出力件数</font>
		</td>
		<td width="200" bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="selKensu">
				<option value="0"></option>
				<option value="10">10</option>
				<option value="20">20</option>
				<option value="30">30</option>
				<option value="40">40</option>
				<option value="99">ALL</option>
			</select>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 100px;align: center;" id="reset1" name="btnReset" 
				onclick="reset();">
		</td>
	</tr>
    <tr>
		<td WIDTH="65px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">出力順</font>
		</td>
		<td  WIDTH="300px" bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoSort" value="0" checked>氏名順
			<input type="radio" name="rdoSort" value="1">Ｒ順
			<input type="radio" name="rdoSort" value="2">Ｆ順
			<input type="radio" name="rdoSort" value="3">Ｍ順
			<input type="radio" name="rdoSort" value="4">総合順
		</td>	</tr>
    <tr>
		<td bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
			<font color="white">昇順降順</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoAsort" value="0" checked>昇順
			<input type="radio" name="rdoAsort" value="1">降順
		</td>
	</tr>
-->
	</table>		
	</form>
	</body>
	</html>
<%
End Sub
%>