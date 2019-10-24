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
'*  ファイル名	: search.asp
'*  版数		: 001
'*  機能概要	: コマンド画面を表示
'*  備考		:
'*  更新履歴	: 2006/11/15 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
// 入力リセットボタン押下処理
function ajReset()
{
	frmSearch.reset();
	var jKensu;
	jKensu=csGetCookie("DefaultKensu");
	if (jKensu==""){
		jKensu=10;}
	frmSearch.selKensu.value = jKensu;
}

function ajSetKensu()
{
	csSetCookie("DefaultKensu", frmSearch.selKensu.value);
}
//-->
</script>

<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー設定関数の呼び出し

	call Main
	
%>

<%
sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: メインHTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/11/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<body onload="ajReset();">

    <table cellPadding="1" cellSpacing="1" width="280px" border="1" borderColor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
    <form name="frmSearch" method="post" action="list.asp" target="fraList">
    <tr　HEIGHT="22px">
		<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="120px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				<option value="100">100</option>
			</select>件</td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" name="btnReset" onclick="ajReset()"></td></tr>
    <tr HEIGHT="22px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取扱終了日</font></td>
		<td NOWRAP  bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radToriDay" value="0" checked>設定分
			<input type="radio" name="radToriDay" value="1">未設定分
			<input type="radio" name="radToriDay" value="2">全て</td></tr>
    <tr HEIGHT="22px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">食材コード</font></td>
		<td NOWRAP  bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtSyokuzaiFrom" value="" maxlength="13" style="width:100px">～
			<input type="text" name="txtSyokuzaiTo" value="" maxlength="13" style="width:100px"></td></tr>
    <tr HEIGHT="22px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">食材名称</font></td>
		<td NOWRAP  bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			＊<input type="text" name="txtSyokuzaiNm" value="" maxlength="50" style="width:200px">＊</td></tr>
	</form>
	</table>
	
</body>

</html>
<%
end sub
%>

