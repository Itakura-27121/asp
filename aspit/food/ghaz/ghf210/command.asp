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
'*  更新履歴　　　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
Dim apintPhase
Dim xOnload

	apintPhase = Request("hidCommandPhase")
	if  Request("hidCommandPhase") = "" then
		apintPhase = 0
	else
		apintPhase = Request("hidCommandPhase")
	end if
	
	if Request("hidSyokiHyoji")="0" then
		xOnload="KensakuKaishi(0);"
	else
		xOnload=""
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";}
}
function imgHacchuzumiKensaku1(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi_on.gif";}
}
function imgHacchuzumiKensaku2(){
	if (imgHacchuzumiKensaku.disabled==false){
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi.gif";}
}
function imgKoushin1(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2(){
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgCalcset1(){
	if (imgCalcset.disabled==false){
		document.imgCalcset.src="images/calcset_on.gif";}
}
function imgCalcset2(){
	if (imgCalcset.disabled==false){
		document.imgCalcset.src="images/calcset.gif";}
}
function imgJisekiHyou1()
{
	if (imgJisekiHyou.disabled==false){
		document.imgJisekiHyou.src="images/JisekiHyou_on.gif";}
}
function imgJisekiHyou2()
{
	if (imgJisekiHyou.disabled==false){
		document.imgJisekiHyou.src="images/JisekiHyou.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function imgJokenshitei1()
{
document.imgJokenshitei.src="images/jokenshiteigamen_on.gif";
}
function imgJokenshitei2()
{
document.imgJokenshitei.src="images/jokenshiteigamen.gif";
}
function afCloseimg1(){
	document.imgClose.src="../images/tojiru_on.gif";
}
function afCloseimg2(){
	document.imgClose.src="../images/tojiru.gif";
}
//プログラム終了確認
function afAskEnd()
{
	//未更新確認
	if (parent.fraKensaku.frmKensaku.hidWkTime.value!=''){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
		return true;
	}
	<% csAskEnd "週間発注入力(ﾒﾆｭｰ計算)" %>
	return true;
}
//検索開始
function KensakuKaishi(xWhich)
{
	if ((parent.fraTitle.varPhase!=parent.fraKensaku.frmKensaku.hidPhase.value) ||
		(parent.fraTitle.varBaseDay!=parent.fraKensaku.frmKensaku.hidBaseDay.value)){
		if ((parent.fraTitle.varPhase!='' || parent.fraTitle.varBaseDay!='') && 
			(parent.fraTitle.varUpdFlg==true)){
			if (confirm("更新していませんがよろしいですか？")==false){
				return false;
			}
			parent.fraTitle.varUpdFlg=false;
		}
	}
	if (parent.fraKensaku.frmKensaku.hidWkTime.value!=''){
		if (parent.fraMeisai.ChkKoushin()==true){
			if (parent.fraTitle.varGamenFlg==true){
				parent.fraMeisai.frmKoushin.submit();}}
		else{
			return false;}
	}
	parent.fraKensaku.frmKensaku.hidZumi.value=xWhich;
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgHacchuzumiKensaku.disabled=true;
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
	document.imgCalcset.disabled=true;
	document.imgCalcset.src="images/calcset_disable.gif";

	//待ち画面ｳｨﾝﾄﾞｳ表示
	showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
	parent.fraKensaku.frmKensaku.submit();
}
//計算値ｾｯﾄ開始
function CalcSet(xWhich)
{
	if ((parent.fraTitle.varPhase!=parent.fraKensaku.frmKensaku.hidPhase.value) ||
		(parent.fraTitle.varBaseDay!=parent.fraKensaku.frmKensaku.hidBaseDay.value)){
		if ((parent.fraTitle.varPhase!='' || parent.fraTitle.varBaseDay!='') && 
			(parent.fraTitle.varUpdFlg==true)){
			if (confirm("更新していませんがよろしいですか？")==false){
				return false;
			}
			parent.fraTitle.varUpdFlg=false;
		}
	}
	if (parent.fraKensaku.frmKensaku.hidWkTime.value!=''){
		if (parent.fraMeisai.ChkKoushin()==true){
			if (parent.fraTitle.varGamenFlg==true){
				parent.fraMeisai.frmKoushin.submit();}}
		else{
			return false;}
	}
	parent.fraKensaku.frmKensaku.hidZumi.value=xWhich;
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgHacchuzumiKensaku.disabled=true;
	document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
	document.imgKoushin.disabled=true;
	document.imgKoushin.src="../images/koushin_disable.gif";
	document.imgCalcset.disabled==true;
	document.imgCalcset.src="images/calcset_disable.gif";

	//待ち画面ｳｨﾝﾄﾞｳ表示
	showModelessDialog("../wait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
	parent.fraKensaku.frmKensaku.submit();
}
//データ更新開始
function KoushinKaishi()
{
	if (parent.fraMeisai.ChkKoushin()==true){
		document.imgKensaku.disabled=true;
		document.imgKensaku.src="../images/kensakukaishi_disable.gif";
		document.imgHacchuzumiKensaku.disabled=true;
		document.imgHacchuzumiKensaku.src="../images/hacchuzumi_disable.gif";
		document.imgKoushin.disabled=true;
		document.imgKoushin.src="../images/koushin_disable.gif";
		document.imgCalcset.disabled==true;
		document.imgCalcset.src="images/calcset_disable.gif";
		//待ち画面ｳｨﾝﾄﾞｳ表示
		showModelessDialog("updwait.asp",window,"status:no;dialogWidth:600px;dialogHeight:40px;help:no;scroll:no;edge:sunken;unadorned:yes;");
		parent.fraMeisai.document.frmKoushin.hidPhase.value=3;
		parent.fraMeisai.document.frmKoushin.submit();
	}
}

history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body onload="<%=xOnload%>">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi(0);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--発注済検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgHacchuzumiKensaku1()" onMouseOut="imgHacchuzumiKensaku2()">
			<img SRC="../images/hacchuzumi.gif" name="imgHacchuzumiKensaku" alt="発注済検索" onclick="KensakuKaishi(1);" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--計算値セットボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgCalcset1()" onMouseOut="imgCalcset2()">
			<img SRC="images/calcset.gif" name="imgCalcset" alt="セット" onclick="if(confirm('ﾒﾆｭｰ計算値をｾｯﾄします。入力中のﾃﾞｰﾀがｸﾘｱされますがよろしいですか？')==true){KensakuKaishi(2);}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>

<%	'HTML文作成
	select case apintPhase
	Case "1"
	'検索後表示
%>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if(parent.fraMeisai.ChkKoushin()){KoushinKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
	case else
%>
		<!--更新ボタン(使用不可)-->
		<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
<%
	end select
%>
<%
'		<!--発注実績一覧ボタン(使用可)-->
'		<tr><td align="center" NOWRAP>
'			<a href="command.asp#" target="_self" onMouseOver="imgJisekiHyou1()" onMouseOut="imgJisekiHyou2()">
'			<img SRC="images/JisekiHyou.gif" name="imgJisekiHyou" alt="発注実績一覧" onclick="if(afAskEnd()){frmJisekiHyou.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
'		<!--発注条件設定ボタン(使用可)-->
'		<tr><td align="center" NOWRAP>
'			<a href="command.asp#" target="_self" onMouseOver="imgJokenshitei1()" onMouseOut="imgJokenshitei2()">
'			<img SRC="images/jokenshiteigamen.gif" name="imgJokenshitei" alt="発注条件設定" onclick="if(afAskEnd()){frmHacchuShitei.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
'		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
'		<tr><td align="center" NOWRAP>
'			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
'			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
'		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
'		<tr><td align="center" NOWRAP>
'			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
'			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
%>
	    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">
			<img src="../images/tojiru.gif" name="imgClose" alt="閉じる" onclick="if(afAskEnd()){parent.window.close();}" border="0" width="90px" height="18px"></td></a></tr>

		<!--発注実績一覧に戻る-->
		<form action="../ghr190/default.asp" method="POST" name="frmJisekiHyou" target="_parent"></form>
		<!--発注条件設定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		<form action="wait.asp" method="POST" name="frmWait" target="WaitWindow"></form>
	</table>
</body>
</html>
