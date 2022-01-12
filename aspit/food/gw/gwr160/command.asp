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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴	 : 2007/12/20 Ver 001 版数を001とする  by 山村
'*                : Rev 22.1.6 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj)
{
return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afPreviewimg1()
{
    if (afIsEnabled(document.imgPreview)){
		document.imgPreview.src="../images/preview_on.gif";}
}
function afPreviewimg2()
{
    if (afIsEnabled(document.imgPreview)){
		document.imgPreview.src="../images/preview.gif";}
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

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "バーコード印刷" %>
	
	// サブウィンドウを閉じる
	parent.fraList.asWindowChk();
	
	return true;
}
function afPreview()
{
    if (afIsEnabled(document.imgPreview)) {
        if (parent.fraList.afChkSearch()){
            
            asDisablePreviewButton();

            // クッキー保存
            afSetCookie();
	
            // サブウィンドウを閉じる
            parent.fraList.asWindowChk();
	
            parent.fraList.document.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
            parent.fraList.document.frmSearch.submit();
        }
	}
}

// ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ使用可
function asEnablePreviewButton(){
    imgPreview.removeAttribute("disabled");
    imgPreview.src="../images/preview.gif";
}
// ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ使用不可
function asDisablePreviewButton(){
    imgPreview.setAttribute("disabled", true);
    imgPreview.src="../images/preview_disable.gif";
}

function afSetCookie() {
	// ﾊﾞｰｺｰﾄﾞ種類
	csSetCookie("gwr160_BarCodeKbn", parent.fraList.document.frmSearch.hidBarCodeKbn.value);
}

//-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
			<!--プレビューボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afPreviewimg1()" onMouseOut="afPreviewimg2()">
			<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" onclick="afPreview();" border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center">
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
