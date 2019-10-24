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
'*  更新履歴　　　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*                : 2010/06/04 Rev 10.6.4 単価設定ｳｨﾝﾄﾞｳｸﾛｰｽﾞ関数呼出処理追加 by宮本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
	imgKensaku.src="../images/kensakukaishi_on.gif";}
}
	
function imgKensaku2(){
	if (imgKensaku.disabled==false){
	imgKensaku.src="../images/kensakukaishi.gif";}
}

function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
	
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
	
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";}
	
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";}
	
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";}
	
function imgTop2(){
	document.imgTop.src="../images/top.gif";}
	
function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "食材振替一括入力" %>
	return true;
}

//-->
</script>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">
<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18"
		 onclick="parent.fraKensaku.asSetDispCnt(parent.fraKensaku.frmKensaku.selKensu.value);
		          parent.fraKensaku.asSetDispSort(parent.fraKensaku.frmKensaku.hidSort.value);
		          parent.fraKensaku.afShokuzaiChk();parent.fraTitle.asWindowChk();"></a></td>
		</tr>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
		<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" disabled onclick="if (parent.fraMeisai.ChkKoushin()){parent.fraTitle.asWindowChk();parent.fraMeisai.frmMeisai.hidPhase.value=9;parent.fraMeisai.frmMeisai.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
	

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">

	</form>
	</table>

</body>
</html>
