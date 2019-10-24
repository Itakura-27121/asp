<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*                : 2005/07/08 Rev5.7.15 仕入先配送パターン追加対応 by 安倍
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2() {
	if(document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afMenuimg1() {
	if(document.imgMenu.disabled == false) {
		document.imgMenu.src="../images/menu_on.gif";
	}
}
function afMenuimg2() {
	if(document.imgMenu.disabled == false) {
		document.imgMenu.src="../images/menu.gif";
	}
}
function afTopimg1() {
	if(document.imgTop.disabled == false) {
		document.imgTop.src="../images/top_on.gif";
	}
}
function afTopimg2() {
	if(document.imgTop.disabled == false) {
		document.imgTop.src="../images/top.gif";
	}
}
function afCalendarimg1() {
	if(document.imgCalendar.disabled == false) {
		document.imgCalendar.src="../images/hibetusettei_on.gif";
	}
}
function afCalendarimg2()
{
	if(document.imgCalendar.disabled == false) {
		document.imgCalendar.src="../images/hibetusettei.gif";
	}
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "配送基本（締時間）マスタ" %>
	return true;
}

//検索開始
function KensakuKaishi()
{
	var apintCheck;
	var apintIdx;
	
	//配送
//	if (parent.fraList.document.frmSearch.selKigyo.value=="NOSELECT"){
	if((parent.fraList.document.frmSearch.selKigyo.value=="NOSELECT")
	|| (parent.fraList.document.frmSearch.selKigyo.value=="0")) {
		// 企業名選択なしの場合
		parent.fraList.document.frmSearch.hidSentaku.value="1";
		parent.fraList.document.frmSearch.action="meisai.asp";
	}else{
		// 企業名選択ありの場合
		apintIdx=0;
		while (apintIdx<=2){ 
			if(parent.fraList.document.frmSearch.chkSel[apintIdx].checked==true){
				apintCheck=parent.fraList.document.frmSearch.chkSel[apintIdx].value;
				break;
			}
			apintIdx++;
		}	
		parent.fraList.document.frmSearch.hidSentaku.value=apintCheck;
		parent.fraList.document.frmSearch.action="meisaiA.asp";
	}

	if(parent.fraList.document.frmSearch.rdoJoken[1].checked==true){ 
		//締時間
		parent.fraList.document.frmSearch.action="meisai_shime.asp";
	}
	parent.fraList.document.frmSearch.submit();
	parent.fraUpdate.location.href="../null.asp";
}

//表示件数セット
function asSetCookie()
{
	csSetCookie("DefaultKensu",parent.fraList.document.frmSearch.selKensu.value);
}
-->
</script>

<%
	call csSetCookie
%>
</head>
<body>
	<TABLE ALIGN="center" BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="100%">
	<TR><TD NOWRAP>
	<!--コマンドボタン-->
	<table  ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();asSetCookie();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
 		<tr>
			<!--新規ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afCalendarimg1()" onMouseOut="afCalendarimg2()">
			<img src="../images/hibetusettei.gif" name="imgCalendar" alt="仕入先ｶﾚﾝﾀﾞ" onclick="JavaScript:parent.fraTitle.asOpenWin();" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
			onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
			onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</TD></TR>
	</TABLE>



<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
