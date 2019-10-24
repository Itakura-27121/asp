<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名		: command.asp
'*  版数			: 001
'*  機能概要		: コマンド画面
'*  備考			:
'*  更新履歴		: 2009/02/09 Ver 001 版数を001とする  by 土井
'*				    : 2010/03/01 Rev 10.3.1 SVF化 by M.Iiduka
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

//コマンドボタン動作処理
//発行
function imgHakko1(){
	if (imgHakko.disabled==false){
		document.imgHakko.src="images/Hakko_on.gif";}
}
function imgHakko2(){
	if (imgHakko.disabled==false){
		document.imgHakko.src="images/Hakko.gif";}
}
//全件再発行
function imgAllSaihakko1(){
	if (imgAllSaihakko.disabled==false){
		document.imgAllSaihakko.src="images/allsaihakko_on.gif";}
}
function imgAllSaihakko2(){
	if (imgAllSaihakko.disabled==false){
		document.imgAllSaihakko.src="images/allsaihakko.gif";}
}
//再発行
function imgSaihakko1(){
	if (imgSaihakko.disabled==false){
		document.imgSaihakko.src="images/saihakko_on.gif";}
}
function imgSaihakko2(){
	if (imgSaihakko.disabled==false){
		document.imgSaihakko.src="images/saihakko.gif";}
}
//ﾒﾆｭｰに戻る
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";
}
//topに戻る
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
	document.imgTop.src="../images/top.gif";
}

//プログラム終了確認
function afAskEnd(){
	<% csAskEnd "納品明細書" %>
	return true;
}

var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

//コマンドボタン押下時
function afFrmInfo(xFlg){

	imgHakko.disabled=true;
	imgHakko.src="images/hakko_disable.gif";
	imgAllSaihakko.disabled=true;
	imgAllSaihakko.src="images/allsaihakko_disable.gif";
	imgSaihakko.disabled=true;
	imgSaihakko.src="images/saihakko_disable.gif";
	
	//ｸｯｷｰ保存
	parent.fraKensaku.asjSetCookie();

	if (xFlg == 0){
	//発行
		//Win = window.open("","RptFrame","width=1200,height=950,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		//parent.fraKensaku.document.frmKensaku.action = "crw.asp?hidCommand=1"
		//parent.fraKensaku.document.frmKensaku.target = "RptFrame"　//ここは考える必要あり
		//parent.fraKensaku.document.frmKensaku.submit();
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp?hidCommand=1"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
	else if (xFlg == 1) {
	//全件再発行
		//Win = window.open("","RptFrame","width=1200,height=950,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		//parent.fraKensaku.document.frmKensaku.action = "crw.asp?hidCommand=2"
		//parent.fraKensaku.document.frmKensaku.target = "RptFrame"　//ここは考える必要あり
		//parent.fraKensaku.document.frmKensaku.submit();
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp?hidCommand=2"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
	else{
	//再発行
		parent.fraKensaku.document.frmKensaku.action = "meisai.asp?hidCommand=3"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"
		parent.fraKensaku.document.frmKensaku.submit();
	}
}

//-->
</script>
</head>
<% 
	'クッキー取得関数の呼び出し
	call csGetCookie
	call csSetCookie
%>
<%	'HTML文作成	%>
<body onUnload="asWindowChk();">

	<table height="100%" width="100%">
	<tr><td valign="middle" ALIGN="center">

		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--発行ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
			<img SRC="images/Hakko.gif" name="imgHakko" alt="発行" onclick="if(parent.fraKensaku.afInputChk()){afFrmInfo(0);}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--全件再発行ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgAllSaihakko1()" onMouseOut="imgAllSaihakko2()">
			<img SRC="images/allsaihakko.gif" name="imgAllSaihakko" alt="全件再発行" onclick="if(parent.fraKensaku.afInputChk()){afFrmInfo(1);}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--再発行ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgSaihakko1()" onMouseOut="imgSaihakko2()">
			<img SRC="images/saihakko.gif" name="imgSaihakko" alt="再発行" onclick="if(parent.fraKensaku.afInputChk()){afFrmInfo(2);}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){parent.fraKensaku.asWindowClose();frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){parent.fraKensaku.asWindowClose();frmTop.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
		
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		<form action="kensaku.asp" name="frmKensaku" target="fraKensaku"></form>
		</td></tr>
		</table>	

</body>
</html>
