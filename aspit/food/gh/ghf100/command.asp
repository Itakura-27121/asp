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
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2011/03/25 Rev 11.3.25 iPhone/iPad対応 by 神田
'*  　　　　　　　: Rev 12.12.18 明細ヘッダ固定化対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<%
	'Cookie使用
	Call csSetCookie()
%>
<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function kensakuimg1(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi_on.gif";}
}
function kensakuimg2(){
	if (kensakuimg.disabled==false){
		document.kensakuimg.src="../images/kensakukaishi.gif";}
}
function imgNyuryoku1(){
	if (imgNyuryoku.disabled==false){
		document.imgNyuryoku.src="images/nyuryoku_on.gif";}
}
function imgNyuryoku2(){
	if (imgNyuryoku.disabled==false){
		document.imgNyuryoku.src="images/nyuryoku.gif";}
}
function imgJokenshitei1(){
	document.imgJokenshitei.src="images/jokenshiteigamen_on.gif";
}
function imgJokenshitei2(){
	document.imgJokenshitei.src="images/jokenshiteigamen.gif";
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";
}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
	document.imgTop.src="../images/top.gif";
}
//プログラム終了確認
function afAskEnd(){
	<% csAskEnd "発注状況一覧" %>
	return true;
}
//発注入力へ
function HacchuNyuryoku(){		
	parent.fraMeisai.document.frmKoushin.hidPhase.value = 2;
	parent.fraMeisai.document.frmKoushin.submit();
}

//検索ボタン押下処理
function jfSearch(){

	//ｶﾚﾝﾀﾞｰ閉じる
	parent.fraKensaku.csCloseCalender();

	//入力ﾁｪｯｸ
	if (parent.fraKensaku.asChkDate() == true){
		csSetCookie("rdoFixHeader", ((parent.fraKensaku.document.getElementById("rdoFixHeader_1").checked) ? "1" : "0"));
		var xScrollHeight = (parent.fraMeisai.document.documentElement.clientHeight || parent.fraMeisai.document.body.clientHeight || parent.fraMeisai.document.body.scrollHeight) - 100;
		if (xScrollHeight < 30) {
			xScrollHeight = 30;
		}
		parent.fraKensaku.frmKensaku.hidScrollHeight.value = xScrollHeight;
		parent.fraKensaku.frmKensaku.submit();
		document.kensakuimg.disabled=true;
		document.kensakuimg.src="../images/kensakukaishi_disable.gif";
		document.imgNyuryoku.disabled=true;
		document.imgNyuryoku.src="images/nyuryoku_disable.gif";
	}
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body onload="jfSearch();">

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<!--検索ボタン(使用可)-->
	<tr><td NOWRAP ALIGN="center">
		<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
		<img SRC="../images/kensakukaishi_disable.gif" name="kensakuimg" alt="検索" 
		 onclick="jfSearch();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
	<!--入力ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgNyuryoku1()" onMouseOut="imgNyuryoku2()">
		<img SRC="images/nyuryoku_disable.gif" name="imgNyuryoku" alt="入力" 
		onclick="HacchuNyuryoku();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
	<!--条件設定画面ボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgJokenshitei1()" onMouseOut="imgJokenshitei2()">
		<img SRC="images/jokenshiteigamen.gif" name="imgJokenshitei" alt="条件設定画面" 
		onclick="if(afAskEnd()){frmHacchuShitei.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
		onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
		onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

		<!--発注条件指定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</table>

</body>
</html>
