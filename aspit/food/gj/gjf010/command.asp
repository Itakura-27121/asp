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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by山本
'*              : 2009/02/20 Ver 002 初期表示時のバグ修正 by 大庭
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--
	history.forward(); 
//発注日妥当チェック(検索ボタン押下時)
function HattyubiChk()
{
	<% csChkDate "parent.fraKensaku.document.frmSearch.hidNen","parent.fraKensaku.document.frmSearch.hidTuki","parent.fraKensaku.document.frmSearch.hidHi" %>
	document.kensakuimg.setAttribute("disabled", true);
	document.kensakuimg.src="../images/kensakukaishi_disable.gif";
	document.download.setAttribute("disabled", true);
	document.download.src="../images/download_disable.gif";
	return true;
}
//確認ASPのデータを取得
function asGetdataFromKenskau()
{
    document.frmInfo.hidHyoujiKensu.value = parent.fraKensaku.document.frmSearch.hidHyoujiKensu.value;
    document.frmInfo.hidNen.value = parent.fraKensaku.document.frmSearch.hidNen.value;
    document.frmInfo.hidTuki.value = parent.fraKensaku.document.frmSearch.hidTuki.value;
    document.frmInfo.hidHi.value = parent.fraKensaku.document.frmSearch.hidHi.value;
}   

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function kensakuimg1(){
	if (afIsEnabled(document.kensakuimg)) {
	    document.kensakuimg.src="../images/kensakukaishi_on.gif";
	}
}
function kensakuimg2(){
	if (afIsEnabled(document.kensakuimg)) {
	    document.kensakuimg.src="../images/kensakukaishi.gif";
	}
}
function download1(){
	if (afIsEnabled(document.download)) {
	    document.download.src="../images/download_on.gif";
	}
}
function download2(){
	if (afIsEnabled(document.download)) {
	    document.download.src="../images/download.gif";
	}
}
function menuimg1()
{
	document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
	document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
	document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
	document.topimg.src="../images/top.gif";
}

function asOnClickKensaku() {
    if (afIsEnabled(document.kensakuimg)) {
        asGetdataFromKenskau();
        if (HattyubiChk()) {
            asGetdataFromKenskau();
            parent.fraKensaku.frmSearch.submit();
        }
    }
}

function asOnClickDownload() {
    if (afIsEnabled(document.download)) {
        document.download.src="../images/download_disable.gif";
        document.download.setAttribute("disabled", true);
        parent.fraMeisai.frmDownLoad.submit();
    }
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "受注照会(企業)" %>
	return true;
}
-->
</script>
</head>

<body >
<!--コマンドボタン-->
<table  width="100%" ALIGN="center" HEIGHT="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td>
		<table  width="110px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--検索ボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
						 onclick="asOnClickKensaku()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<%If (Trim(CStr(Request("hidPhase"))) = "1") Or (Trim(CStr(Request("hidPhase"))) = "") Then%>
		<!--ダウンロードボタン(使用不可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self">
					<img src="../images/download_disable.gif" name="download" alt="ダウンロード" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<%Else%>
		<!--ダウンロードボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="download1()" onMouseOut="download2()">
					<img src="../images/download.gif" name="download" alt="ダウンロード"
						 onclick="asOnClickDownload()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<%End If%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
					<img src="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る"  
						 onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
		<tr>
			<td NOWRAP ALIGN="center">
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
					<img src="../images/top.gif" name="topimg" alt="topに戻る"  
						 onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		</table>
	</td>
</tr>
</table>
<!--明細画面表示-->
<form action="meisai.asp" method="POST" name="frmInfo" target="fraMeisai">
    <input type="hidden" name="hidHyoujiKensu">
    <input type="hidden" name="hidNen">
    <input type="hidden" name="hidTuki">
    <input type="hidden" name="hidHi">
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>

