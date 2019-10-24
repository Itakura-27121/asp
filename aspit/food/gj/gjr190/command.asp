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
'*  更新履歴		: 2009/02/09 Ver 001 版数を001とする  by 東嶋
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
		document.imgHakko.src="../images/preview_on.gif";}
}
function imgHakko2(){
	if (imgHakko.disabled==false){
		document.imgHakko.src="../images/preview.gif";}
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
	<% csAskEnd "未受信リスト" %>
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
function afFrmInfo(){


	if(parent.fraKensaku.afInputChk()==false){
		return;
		}
	imgHakko.disabled=true;
	imgHakko.src="../images/preview_disable.gif";
	
	//ｸｯｷｰ保存
	parent.fraKensaku.asjSetCookie();

		parent.fraKensaku.asWindowClose();
		
		parent.fraKensaku.document.frmKensaku.action = "crw.asp?hidCommand=1"
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai"　
		parent.fraKensaku.document.frmKensaku.submit();


}

//-->
</script>
</head>

<%	'HTML文作成	

	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
%>
<body onUnload="asWindowChk();">

	<table height="100%" width="100%">
	<tr><td valign="middle" ALIGN="center">

		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--プレビューボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
			<img SRC="../images/preview.gif" name="imgHakko" alt="プレビュー" onclick="afFrmInfo();" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" 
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
