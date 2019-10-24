<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	  : command.asp
'*  版数			  : 001
'*  機能概要		  : コマンド画面を表示
'*  備考			  :
'*  更新履歴		  : 2006/01/26 Rev 6.1.28 新規作成 by Abe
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
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//コマンドボタン動作処理
function imgHakko1()
{
	if (imgHakko.disabled==false){
		document.imgHakko.src="images/preview_on.gif";}
}
function imgHakko2()
{
	if (imgHakko.disabled==false){
		document.imgHakko.src="images/preview.gif";}
}
//function imgSaihakko1()
//{
//	if (imgSaihakko.disabled==false){
//		document.imgSaihakko.src="images/saihakko_on.gif";}
//}
//function imgSaihakko2()
//{
//	if (imgSaihakko.disabled==false){
//		document.imgSaihakko.src="images/saihakko.gif";}
//}
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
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
	<% csAskEnd "納品明細書" %>
	return true;
}

var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

function afFrmInfo(xFlg)
{
	imgHakko.disabled=true;
	imgHakko.src="images/preview_disable.gif";
//	imgSaihakko.disabled=true;
//	imgSaihakko.src="images/saihakko_disable.gif";

	if (xFlg == 0){
	//発行
//		Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		parent.fraKensaku.document.frmKensaku.action = "crw.asp"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
//		parent.fraKensaku.document.frmKensaku.target = "RptFrame"
		parent.fraKensaku.document.frmKensaku.submit();
	}
//	else{
	//再発行
//		parent.fraKensaku.document.frmKensaku.action = "meisai.asp"
//		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
//		parent.fraKensaku.document.frmKensaku.submit();
//	}
}

-->
</script>
</head>
<body onUnload="asWindowChk();">
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
		%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--発行ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="command.asp#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
		<img SRC="images/preview.gif" name="imgHakko" alt="ﾌﾟﾚﾋﾞｭｰ" onclick="if(parent.fraKensaku.afTaishobiChk()){afFrmInfo(0);}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--再発行ボタン(使用可)-->
<!-- 		<tr><td align="center" NOWRAP> -->
<!-- 		<a href="command.asp#" target="_self" onMouseOver="imgSaihakko1()" onMouseOut="imgSaihakko2()"> -->
<!-- 		<img SRC="images/saihakko.gif" name="imgSaihakko" alt="再発行" onclick="if(parent.fraKensaku.afTaishobiChk()){afFrmInfo(1);}" border="0" WIDTH="90" HEIGHT="18"></a></td> -->
<!-- 		</tr> -->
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
	
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
		</form>
		<form action="kensaku.asp" name="frmKensaku" target="fraKensaku">
		</form>
	</table>	


</body>
</html>
