<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/17 Ver 001 新規作成  by 土井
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
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//コマンドボタン動作処理
function imgKensaku1(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview_on.gif";}
}
function imgKensaku2(){
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/preview.gif";}
}
function afKensakuimg1(){
	document.imgKensaku.src="../images/preview_on.gif";
}
function afKensakuimg2(){
	document.imgKensaku.src="../images/preview.gif";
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
function ajOnClose(){
	document.imgReturn.src="../images/tojiru_on.gif";
}
function ajOutClose(){
	document.imgReturn.src="../images/tojiru.gif";
}

function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "売掛一覧" %>
	return true;
}

function afPreview(){
	asCloseSubwin();
	document.imgKensaku.disabled=true;
	document.imgKensaku.src="../images/preview_disable.gif";
	parent.fraKensaku.frmKensaku.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}

var subWin;
function asCloseSubwin()
{
	if (parent.fraKensaku.subWin==null){
		return true;
	}
	if (parent.fraKensaku.subWin.closed){
		return true;
	}else{
		parent.fraKensaku.subWin.close();
	}
}

//-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
</head>
<body onunload="asCloseSubwin();">
	<table height="100%" width="100%">
	<tr><td valign="middle" ALIGN="center">

<%	'HTML文作成
	'初期表示
	%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--プレビューボタン(使用可)-->
 			<tr><td nowrap align="center">
 				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="parent.fraKensaku.asjSetCookie();afPreview();" border="0" width="90" height="18"></td></a></tr>
		<% if Request("hdnParFlg") <> "1" then %>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<% else %>
			<!--閉じるボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="ajOnClose()" onMouseOut="ajOutClose()">
				<img SRC="../images/tojiru.gif" name="imgReturn" alt="閉じる" onclick="top.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<% end if %>
		</table>
	<%
%>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</table>	

</body>
</html>
