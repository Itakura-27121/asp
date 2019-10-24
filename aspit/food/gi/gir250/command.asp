<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script language=javascript>
<!--
//ブラウザの戻るボタンを無効化
	history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "顧客台帳" %>
	return true;
}
//コマンドボタン動作処理
function afPreview1()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afPreview2()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

var subWin
function asOpenFtpSubWin(){
	var url;
	var option;

	var geomX = (screen.width - 450) / 2;
	var geomY = (screen.height - 150) / 2;


	parent.fraCommand.imgKensaku.disabled=true;
	parent.fraCommand.imgKensaku.src="../images/preview_disable.gif";
	
	url = 'password.asp?kirikaeflag=0'

	option = 'width=450,height=150,left=' + geomX + ',top=' + geomY + ', scrollbars=no';

	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open(url,'subWindow',option);
}
-->
</script>
<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<!--プレビューボタン(使用可)-->
 		<tr><td nowrap align="center">
			<a href="command.asp#" target="_self" onMouseOver="afPreview1()" onMouseOut="afPreview2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" 
				onclick="javascript:if (parent.fraMeisai.afChkData()){asOpenFtpSubWin();}" border="0" width="90" height="18"></a></td></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:parent.fraCommand.asWindowChk();if(parent.fraCommand.afAskEnd()){parent.fraCommand.frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:parent.fraCommand.asWindowChk();if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmLogin.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>
