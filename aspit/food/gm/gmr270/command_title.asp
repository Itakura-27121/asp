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
'*  ファイル名　  : command_title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/06/17 Ver 001 版数を001とする  by 山村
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

//コマンドボタン動作処理
function afKensakuimg1(){
	document.imgKensakuimg.src="../images/kensaku_on.gif";}
	
function afKensakuimg2(){
	document.imgKensakuimg.src="../images/kensaku.gif";}
	
function afShinkiimg1(){
	document.imgShinkiimg.src="../images/touroku_on.gif";}
	
function afShinkiimg2(){
	document.imgShinkiimg.src="../images/touroku.gif";}
	
function afTojiruimg1(){
	document.imgTojiru.src="../images/tojiru_on.gif";}
	
function afTojiruimg2(){
	document.imgTojiru.src="../images/tojiru.gif";}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "オーダブックタイトルマスタ" %>
	return true;
}
//-->
</script>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<!--新規登録ボタン(使用可)-->
		<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
			<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" 
			 onclick="frmShinki.submit();" border="0" width="90" height="18"></a></td></tr>
	<tr>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" 
			 onclick="frmKensaku.submit();" border="0" width="90" height="18"></a></td></tr>
	<tr>
		<!--閉じるボタン(使用可)-->
		<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTojiruimg1();" onMouseOut="afTojiruimg2()">
			<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる"
				onclick="JavaScript:if (afAskEnd()){top.window.close()};" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>

	<!--新規登録-->
	<form action="meisai_title.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="2"></form>
	<!--検索画面に戻る-->
	<form action="list_title.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>"></form>
</body>
</html>
