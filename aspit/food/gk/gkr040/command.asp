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
'*  機能概要　　　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ部表示
'*  ?X?V???d?@?@?@: 2001/01/17 Ver 001 ?A???d001?A?・?e  by ?a?J
'*				 : 2001/03/28 Ver 002 ?a?E???C?A?E?g?I?I?X by ?R?o
'*  更新履歴　　　: 2005/06/23 Ver 001 2重起動制御  by yamamura
'*  更新履歴　　　: Rev 12.1.7 店舗絞込機能追加 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理
function afKensakuimg1(){
	if (document.imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2(){
	if (document.imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";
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
function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "買掛元帳" %>
	return true;
}

var apPopWindow;
function asOpenPopUpWindow(){

	var jOption
	jOption = ''
	jOption = jOption + ',left = 50'
	jOption = jOption + ',top = 50'
	jOption = jOption + ',menubar = no'
	jOption = jOption + ',toolbar = no'
	jOption = jOption + ',location = no'
	jOption = jOption + ',status = no'
	jOption = jOption + ',resizable = yes'
	jOption = jOption + ',scrollbars = no'

	apPopWindow = window.open('../null.asp', 'PopWindow', jOption);
	apPopWindow.focus();
}
function asClosePopUpWindow(){

	if (apPopWindow==null){
		return true;
	}else{
		if (apPopWindow.closed){
			return true;
		}else{
			apPopWindow.close();
		}
	}

}

function afPreview(){

	//クッキー値保存
	parent.fraKensaku.asSaveCookie();

	//ボタンの制御
	imgKensaku.disabled=true;
	imgKensaku.src="../images/preview_disable.gif";

	//実行処理
	if (parent.fraKensaku.frmKensaku.chkPopUp.checked==true){
		//ポップアップ
		asOpenPopUpWindow();
		parent.fraKensaku.frmKensaku.target = "PopWindow";
	}else{
		//通常
		parent.fraKensaku.frmKensaku.target = "fraPreview";
	}
	parent.fraKensaku.frmKensaku.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}

//-->
</script>
<%
	'クッキー取得関数の呼び出し
	Call csGetCookie
	Call csSetCookie
%>
</head>

<body onunload="asClosePopUpWindow();">
	<table height="100%" width="100%">
		<tr><td valign="middle" align="center">

		<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<%'検索ボタン(使用可)%>
 		<tr><td align="center" nowrap>
 			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" border="0" width="90" height="18"
			 onclick="if(parent.fraKensaku.afKensakuCheck()){afPreview();}"></a></td>
		</tr>
		<%'ﾒﾆｭｰに戻るボタン(使用可)%>
		<tr><td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		<%'ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)%>
		<tr><td align="center" nowrap>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></a></td>
		</tr>
		</table>

		<%'ﾒﾆｭｰ画面に戻る%>
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<%'ﾛｸﾞｲﾝID入力画面に戻る%>
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>

		</td></tr>
	</table>
</body>
</html>
