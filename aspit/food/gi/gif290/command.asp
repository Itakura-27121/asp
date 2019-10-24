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
'*  更新履歴　	  : 2007/12/07 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
function ajimgMenuOver(){
	menuimg.src="../images/menu_on.gif";}
	
function ajimgMenuOut(){
	menuimg.src="../images/menu.gif";}
	
function ajimgTopOver(){
	topimg.src="../images/top_on.gif";}
	
function ajimgTopOut(){
	topimg.src="../images/top.gif";}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "顧客実績ダウンロード" %>
	return true;
}


// サブウィンドウ
var subWin;
// サブウィンドウをポップアップで開く
function ajOpenWin(vjWidth,vjHeight)
{

	var url;
	var name;
	var style;
	
	url = '';
	
	name = 'StatusWin';
	
	var screenh=(parent.window.screen.height-vjHeight)/2;
	var screenw=(parent.window.screen.width-vjWidth)/2;
	
	style = 'width=' + vjWidth + ',height=' + vjHeight;
	style = style + ',left=' + screenw + ',top=' + screenh;
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',scrollbar=no,status=no,location=no,resizable=no';
	
	subWin = window.open(url, name, style);
}
// サブウィンドウを閉じる
function ajWindowClose()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}

//ﾀﾞｳﾝﾛｰﾄﾞ終了後処理
function ajDLend(){

	if (parent.fraMeisai.frmMeisai!=undefined){
		if (parent.fraMeisai.frmMeisai.hidPhase.value==1){
			parent.fraMeisai.frmMeisai.chkPatternToroku.checked=false;
			parent.fraKensaku.frmKensaku.action="kensaku.asp";
			parent.fraKensaku.frmKensaku.target="fraKensaku";
			parent.fraKensaku.frmKensaku.hidPhase.value=0
			parent.fraKensaku.frmKensaku.submit();	
		}
	}
}

//-->
</script>
</head>

<body onunload="ajWindowClose();">

	<table height="100%" width="100%">
	<tr><td valign="middle" align="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="ajimgMenuOver()" onMouseOut="ajimgMenuOut()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="ajimgTopOver()" onMouseOut="ajimgTopOut()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
		</table>
	</td></tr>
	</table>
</body>
</html>

