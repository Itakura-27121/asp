<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*  更新履歴　	  : 2010/02/16 Rev 10.2.16 帳票SVF化、SVR対応 by大庭
'*  　　　　	  : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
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
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
    history.forward();

    //ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

	//コマンドボタン動作処理
function afKensakuimg1()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2()
{
    if (afIsEnabled(document.imgKensaku)){
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
//検索ボタン使用不可
function afDisabled()
{
    imgKensaku.setAttribute("disabled", true);
	imgKensaku.src="../images/preview_disable.gif";
}
//検索ボタン使用不可解除
function afDisabled_Off()
{
    imgKensaku.removeAttribute("disabled");
	imgKensaku.src="../images/preview.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "タイムカード" %>
	return true;
}
function afChk()
{

return true;
}
function afPreview()
{
    if (afIsEnabled(document.imgKensaku)) {
        afDisabled();
        parent.fraList.frmSearch.hidTenpo.value = parent.fraList.frmSearch.selTenpo.value;
        parent.fraList.asjSetCookie();
        parent.fraList.frmSearch.action='../gbr180/meisai.asp?hidPage=' + csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
        parent.fraList.frmSearch.submit();
    }
}
-->
</script>
</head>

<%
call csGetCookie	'クッキー取得関数の呼び出し
call csSetCookie	'クッキー取得関数の呼び出し
%>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="90%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="if(parent.fraList.afSearch()){afPreview()};" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>

</body>
</html>
