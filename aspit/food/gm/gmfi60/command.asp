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
'*  機能概要    : コマンドフレームを表示
'*  備考        :
'*  更新履歴    : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*              : Rev 12.12.14 店舗の選択に制限追加（５店舗以内） by 高木
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgMenu1() {
    document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2() {
    document.imgMenu.src="../images/menu.gif";
}
function imgTop1() {
    document.imgTop.src="../images/top_on.gif";
}
function imgTop2() {
    document.imgTop.src="../images/top.gif";
}
function imgMasterhaishin1() {
	if (afIsEnabled(document.imgMasterhaishin)) {
		document.imgMasterhaishin.src="../images/masterhaishin_on.gif";
	}
}
function imgMasterhaishin2() {
	if (afIsEnabled(document.imgMasterhaishin)) {
		document.imgMasterhaishin.src="../images/masterhaishin.gif";
	}
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "マスタ再配信" %>
	return true;
}

//マスタ配信処理
function afMasterHaishin()
{
	if (!afIsEnabled(document.imgMasterhaishin)) {
		return false;
	}

	//-- 未選択チェック
	if (parent.fraKensaku.frmKensaku.selTenpoList.value=="") {
		alert('店舗を選択してください')
		return false;
	} 
	//-- 選択店舗チェック
	var jIdx;
	var jTenpoCnt = 0;
	for (jIdx=0; jIdx<parent.fraKensaku.frmKensaku.selTenpoList.length; jIdx++){
		if (parent.fraKensaku.frmKensaku.selTenpoList[jIdx].selected){
			jTenpoCnt = jTenpoCnt + 1;
		}
	}
	if (jTenpoCnt > 5){
		alert("選択店舗数は５店舗以内に設定してください")
		return false;
	}

	imgMasterhaishin.setAttribute("disabled", true);
	imgMasterhaishin.src="../images/masterhaishin_disable.gif"
	
	parent.fraKensaku.afjWinClose();
	
	parent.fraKensaku.frmKensaku.submit();
	return true;
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--マスタ配信指示 -->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMasterhaishin1()" onMouseOut="imgMasterhaishin2()">
				<img SRC="../images/masterhaishin.gif" name="imgMasterhaishin" alt="マスタ配信" onclick="afMasterHaishin()" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
