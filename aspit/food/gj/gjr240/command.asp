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
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/12 Rev 9.6.12 版数を001とする by 北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

// 検索ﾎﾞﾀﾝ
function kensakukaishiimg1()
{
	if (imgKensakukaishi.disabled == false) {document.imgKensakukaishi.src = "../images/kensakukaishi_on.gif";}
}
function kensakukaishiimg2()
{
	if (imgKensakukaishi.disabled == false) {document.imgKensakukaishi.src = "../images/kensakukaishi.gif";}
}
// ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ
function previewimg1()
{
	if (imgPreview.disabled == false) {document.imgPreview.src = "../images/preview_on.gif";}
}
function previewimg2()
{
	if (imgPreview.disabled == false) {document.imgPreview.src = "../images/preview.gif";}
}
// ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ
function downloadimg1()
{
	if (imgDownload.disabled == false) {document.imgDownload.src = "../images/download_on.gif";}
}
function downloadimg2()
{
	if (imgDownload.disabled == false) {document.imgDownload.src = "../images/download.gif";}
}
// ﾒﾆｭｰへ戻るボタン
function menuimg1()
{
	document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
	document.menuimg.src="../images/menu.gif";
}
// topへ戻るボタン
function topimg1()
{
	document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
	document.topimg.src="../images/top.gif";
}

// ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下時処理
function afExecute(xPhase){
	
	// ｸｯｷｰ保存
	parent.fraKensaku.asjSetCookie();
	
	// ｺﾏﾝﾄﾞﾎﾞﾀﾝ制御
	afDisOn();
	
	switch(xPhase) {
	case 0:
		// 検索押下 ⇒ 企業一覧の表示
		parent.fraKensaku.document.frmKensaku.hidPhase.value='0';
		parent.fraKensaku.document.frmKensaku.action='kensakujyouken.asp';
		parent.fraKensaku.document.frmKensaku.target='fraKensakuJouken';
		break;
	case 11:
		// ﾌﾟﾚﾋﾞｭｰ押下 ⇒ ﾌﾟﾚﾋﾞｭｰ画面の表示
		parent.fraKensaku.document.frmKensaku.hidPhase.value='11';
		parent.fraKensaku.document.frmKensaku.action='kensaku.asp';
		parent.fraKensaku.document.frmKensaku.target='_self';
		break;
	case 12:
		// ﾀﾞｳﾝﾛｰﾄﾞ押下 ⇒ ﾀﾞｳﾝﾛｰﾄﾞ画面の表示
		parent.fraKensaku.document.frmKensaku.hidPhase.value='12';
		parent.fraKensaku.document.frmKensaku.action='kensaku.asp';
		parent.fraKensaku.document.frmKensaku.target='_self';
		break;
	}
	parent.fraKensaku.document.frmKensaku.submit();
}

//ｺﾏﾝﾄﾞﾎﾞﾀﾝDisabled制御
function afDisOn(){

	imgKensakukaishi.disabled=true;
	imgKensakukaishi.src="../images/kensakukaishi_disable.gif";

	imgPreview.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	
	imgDownload.disabled=true;
	imgDownload.src="../images/download_disable.gif";
	
}

//ｺﾏﾝﾄﾞﾎﾞﾀﾝDisabled解除
function afDisOff(){

	imgKensakukaishi.disabled=false;
	imgKensakukaishi.src="../images/kensakukaishi.gif";
	
	imgPreview.disabled=false;
	imgPreview.src="../images/preview.gif";
	
	imgDownload.disabled=false;
	imgDownload.src="../images/download.gif";

}

//プログラム終了確認
function AskEnd()
{
	<% csAskEnd "受注予定照会" %>
	return true;
}
-->
</script>
</head>
<%
	Call csSetCookie
	Call csGetCookie
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td>
		<table border="0" cellspacing="0" cellpadding="0" align="center">
			<tr>
				<!--検索ﾎﾞﾀﾝ(使用可)-->
				<td nowrap><a href="command.asp#" target="_self" onMouseOver="kensakukaishiimg1()" onMouseOut="kensakukaishiimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensakukaishi" alt="検索" onclick="if(parent.fraKensaku.afChkData()) {afExecute(0);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ(使用可)-->
				<td nowrap><a href="command.asp#" target="_self" onMouseOver="previewimg1()" onMouseOut="previewimg2()">
				<img src="../images/preview.gif" name="imgPreview" alt="ﾌﾟﾚﾋﾞｭｰ" onclick="if(parent.fraKensaku.afChkData()) {afExecute(11);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ(使用可)-->
				<td nowrap><a href="command.asp#" target="_self" onMouseOver="downloadimg1()" onMouseOut="downloadimg2()">
				<img src="../images/download.gif" name="imgDownload" alt="ﾀﾞｳﾝﾛｰﾄﾞ" onclick="if(parent.fraKensaku.afChkData()) {afExecute(12);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(AskEnd()){menu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
				<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(AskEnd()){login.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
		</form>
	</td></tr>
	</table>
</body>
</html>
