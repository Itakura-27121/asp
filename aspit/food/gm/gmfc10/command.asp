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
'*  更新履歴　　　: 2005/07/04 Ver 001 版数を001とする  by 安倍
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
	document.imgKensakuimg.src="../images/kensaku_on.gif";
}
	
function afKensakuimg2(){
	document.imgKensakuimg.src="../images/kensaku.gif";
}
	
function afShinkiimg1(){
	document.imgShinkiimg.src="../images/touroku_on.gif";
}
	
function afShinkiimg2(){
	document.imgShinkiimg.src="../images/touroku.gif";
}

function afBackMenu1() {
	document.imgBackMenu.src="../images/menu_on.gif";
}

function afBackMenu2() {
	document.imgBackMenu.src="../images/menu.gif";
}
	
function afBackTopMenu1(){
	document.imgBackTopMenu.src="../images/top_on.gif";
}
	
function afBackTopMenu2(){
	document.imgBackTopMenu.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "仕入先配送パターンマスタ" %>
	return true;
}
//-->
</script>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<!-- "新規登録"ボタン(使用可)-->
		<td NOWRAP ALIGN="center">
		<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
		<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18">
		</a>
		</td>
		<!-- "検索画面"ボタン(使用可)-->
		<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
		<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" width="90" height="18">
		</a>
		</td>
	</tr>
	<tr>
		<!-- "メニューに戻る"ボタン(使用可) -->
		<td NOWRAP ALIGN="center">
		<a href="#" target="_self" onMouseOver="afBackMenu1()" onMouseOut="afBackMenu2()">
		<img src="../images/menu.gif" name="imgBackMenu" alt="ﾒﾆｭｰに戻る"  
		onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18">
		</a>
		</td>
		<!-- "topに戻る"ボタン(使用可)-->
		<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afBackTopMenu1();" onMouseOut="afBackTopMenu2()">
		<img src="../images/top.gif" name="imgBackTopMenu" alt="topに戻る"  
		onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18">
		</a>
		</td>
	</tr>
	</table>

	<!-- 各メニューボタン選択イベント発生時の処理 -->
	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="2">
	</form>
	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("Wk_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>

</body>
</html>
