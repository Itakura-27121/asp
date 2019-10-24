<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2006/06/27 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
function afShinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function imgUpLoad1()
{
document.imgUpLoad.src="../images/upload_on.gif";
}
function imgUpLoad2()
{
document.imgUpLoad.src="../images/upload.gif";
}

function imgDownLoad1(){
	if (imgDownLoad.disabled==false){
		document.imgDownLoad.src="../images/download_on.gif";}
}
function imgDownLoad2(){
	if (imgDownLoad.disabled==false){
		document.imgDownLoad.src="../images/download.gif";}
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "基本食材マスタ" %>
	return true;
}


function asDownLoad()
{
	parent.fraList.frmKekka.DownLoadFlg.value=1;
	parent.fraList.frmKekka.hidKensakuHoukou.value = 0;
	parent.fraList.frmKekka.submit();
}

//-->
</script>

<body onload="frmKensaku.submit();frmKensaku.hidKensakuHoukou.value='';">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="1" CELLPADDING="1">
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<!--検索画面ボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<tr>
			<!--アップロードボタン(使用可)-->
				<td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgUpLoad1()" onMouseOut="imgUpLoad2()">
				<img SRC="../images/upload.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>	

			<!--ダウンロードボタン(使用可)-->
				<td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgDownLoad1()" onMouseOut="imgDownLoad2()">
				<img SRC="../images/download_disable.gif" name="imgDownLoad" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="asDownLoad();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>

		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="2">
		</form>
		<!--検索画面に戻る-->
		<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
			<input type="hidden" name="selHyoujiKensuList" value="<%=Request("hidHyoujiKensuList")%>">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="DownLoadFlg">
		</form>
		 
		 </table>
		</td></tr>
			<!--ｱｯﾌﾟﾛｰﾄﾞ-->
			<form action="meisai.asp?hidPhase=10" method="POST" name="frmUpLoad" target="fraMeisai">
			</form>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
			</form>	

 	</table>
</body>
</html>