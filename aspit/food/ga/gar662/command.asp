<%@ Language=VBScript %><% Option Explicit %>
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
'*  備考        : FCザー機能
'*  更新履歴    : 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreview1()
{
	<% '２重クリック防止 %>
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afPreview2()
{
	<% '２重クリック防止 %>
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview.gif";
	}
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
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "営業日報" %>
	// サブウィンドウを閉じる
	if (parent.fraKensaku != undefined) {
		parent.fraKensaku.asWindowChk();
	}
	return true;
}

function afPreview()
{
	if (parent.fraKensaku == undefined) {return}
	
	// 入力チェック
	if (parent.fraKensaku.afNengetuChk() == false) {
		return;
	}
	
	// サブウィンドウを閉じる
	parent.fraKensaku.asWindowChk();
	
	<% '２重クリック防止 %>
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/preview_disable.gif";
	parent.fraKensaku.asjSetCookie();
	parent.fraKensaku.frmKensaku.action='../gar660/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}
-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>

</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr><td nowrap align="center">
			<a href="command.asp#" target="_self" onMouseOver="afPreview1()" onMouseOut="afPreview2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="afPreview();" border="0" width="90" height="18"></a></td>
		</tr>

		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>

	</td>
	</tr>
	
</table>	


<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>

</body>
</html>
