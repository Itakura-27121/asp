<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数		: 002
'*  機能概要	: コマンドフレームを表示
'*  備考		:
'*  更新履歴	: 2001/08/09 Ver 001 版数を001とする  by 林田
'*				: 2010/03/11 Ver 002 構成比グラフ表示ボタンを追加 by 鈴木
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afGraphimg1()
{
	if (imgGraph.disabled==false){document.imgGraph.src="../images/Graph_on.gif";}
}
function afGraphimg2()
{
	if (imgGraph.disabled==false){document.imgGraph.src="../images/Graph.gif";}
}
//コマンドボタン動作処理
function afGraph2img1()
{
	if (imgGraph2.disabled==false){document.imgGraph2.src="../images/Graph2_on.gif";}
}
function afGraph2img2()
{
	if (imgGraph2.disabled==false){document.imgGraph2.src="../images/Graph2.gif";}
}
//コマンドボタン動作処理
function afKensakuimg1()
{
	if (imgPreview.disabled==false){document.imgPreview.src="../images/preview_on.gif";}
}
function afKensakuimg2()
{
	if (imgPreview.disabled==false){document.imgPreview.src="../images/preview.gif";}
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
	<% csAskEnd "時間別売上" %>
	return true;
}
function afPreview(apEditFlg)
{
	imgPreview.disabled=true;
	imgGraph.disabled=true;
	imgGraph2.disabled=true;
	imgPreview.src="../images/preview_disable.gif";
	imgGraph.src="../images/Graph_disable.gif";
	imgGraph2.src="../images/Graph2_disable.gif";
	if (apEditFlg!=0 && apEditFlg!=2){apEditFlg=1}
	parent.fraKensaku.document.frmKensaku.hidPrevFlg.value=apEditFlg;
	parent.fraKensaku.frmKensaku.action='../gar030/crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraKensaku.frmKensaku.submit();
}

-->
</script>
<% 
	'クッキー取得関数の呼び出し
	Call csGetCookie
	Call csSetCookie
%>
</head>
<body>
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--グラフボタン(金額・数量)(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afGraphimg1()" onMouseOut="afGraphimg2()">
					<img src="../images/Graph.gif" name="imgGraph" alt="グラフ(金額･数量)" 
						onclick="if(parent.fraKensaku.afTaisyobiChk()){afPreview(0);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<!--グラフボタン(構成比)(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afGraph2img1()" onMouseOut="afGraph2img2()">
					<img src="../images/Graph2.gif" name="imgGraph2" alt="グラフ(構成比)"
						onclick="if(parent.fraKensaku.afTaisyobiChk()){afPreview(2);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<!--プレビューボタン(使用可)-->
 		<tr>
			<td nowrap align="center">
				<a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/preview.gif" name="imgPreview" alt="プレビュー" 
						onclick="if(parent.fraKensaku.afTaisyobiChk()){afPreview(1);}" 
						border="0" width="90" height="18"></a></td>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						onclick="if(afAskEnd()){frmTop.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td>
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
