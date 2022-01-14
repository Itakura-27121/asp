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
'*  更新履歴    : 2004/01/23 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgKoushin1(){
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin_on.gif";
	}
}
function imgKoushin2(){
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/koushin.gif";
	}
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
function imgFukusya1(){
	if (afIsEnabled(document.imgFukusya)) {
		document.imgFukusya.src="../images/fukusya_on.gif";
	}
}
function imgFukusya2(){
	if (afIsEnabled(document.imgFukusya)) {
		document.imgFukusya.src="../images/fukusya.gif";
	}
}

function afAskEnd() {
	//プログラム終了確認
	<% csAskEnd "使用食材選択マスタ" %>
	return true;
}

function afFrmInfo(xFlg) {
    if (xFlg==0) {
        if (afIsEnabled(document.imgKensaku)==false){
            return;
        }
    }

	if (afIsEnabled(document.imgKoushin)) {
		if (parent.fraMeisai.frmMeisai.hidUpFlg.value==1){
			if (confirm("更新後検索実行しますが、よろしいですか？")){
			    parent.fraMeisai.frmMeisai.hidPhase.value=98;

			    imgKensaku.setAttribute("disabled", true);
			    imgKensaku.src="../images/kensakukaishi_disable.gif";

				parent.fraMeisai.frmMeisai.submit();
				return;}
		}
	}

	//選択日付の妥当性チェック  2001/11/19 追加 
	if(parent.fraKensaku.afTaisyobiChk()){}else{return false;}
	
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgKoushin.setAttribute("disabled", true);
	document.imgKoushin.src="../images/Koushin_disable.gif";
	document.imgFukusya.setAttribute("disabled", true);
	document.imgFukusya.src="../images/fukusya_disable.gif";
	
	parent.fraKensaku.document.frmKensaku.submit();

}

function ajChkCopy()
{
	parent.fraKensaku.frmCopy.submit();
}

function asOnClickKoushin() {
    if (afIsEnabled(document.imgKoushin)) {
        parent.fraMeisai.afUpdateMsg();
    }
}

//-->
</script>
</head>


<body>
	<table height="100%" width="100%">
	<tr>
		<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="{afFrmInfo(0)}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--複写登録ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgFukusya1()" onMouseOut="imgFukusya2()">
			<img SRC="../images/fukusya.gif" name="imgFukusya" alt="複写登録" onclick="ajChkCopy();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="asOnClickKoushin();" border="0" WIDTH="90" HEIGHT="18" disabled></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>

	</td></tr></table>	

</body>
</html>

