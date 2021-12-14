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
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 大谷
'*              : 2004/03/05 Ver 002 食材コード表示機能追加対応  by toho大森
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgPreview1(){
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview_on.gif";
	}
}
function imgPreview2(){
	if (afIsEnabled(document.imgPreview)) {
		document.imgPreview.src="../images/preview.gif";
	}
}
function imgShiiresakiPreview1(){
	if (afIsEnabled(document.imgShiiresakiPreview)) {
		document.imgShiiresakiPreview.src="images/shiiresakipreview_on.gif";
	}
}
function imgShiiresakiPreview2(){
	if (afIsEnabled(document.imgShiiresakiPreview)) {
		document.imgShiiresakiPreview.src="images/shiiresakipreview.gif";
	}
}
function imgMenu1() {
    document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2() {
    document.imgMenu.src="../images/menu.gif";
}
function imgTop1() {
    document.imgTop.src="../images/top_on.gif";
}
function imgTop2() {
    document.imgTop.src="../images/top.gif";
}
function imgTitle1() {
    document.imgTitle.src="images/Input_title_on.gif";
}
function imgTitle2() {
    document.imgTitle.src="images/Input_title.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "オーダブック印刷" %>
	return true;
}

var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}else{
		Win.close();
	}
}
function afDisable()
{
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	document.imgShiiresakiPreview.setAttribute("disabled", true);
	document.imgShiiresakiPreview.src="images/shiiresakipreview_disable.gif";
	document.imgPreview.setAttribute("disabled", true);
	document.imgPreview.src="../images/preview_disable.gif";
}
function afFrmInfo(xFlg)
{
    afDisable();
	if (xFlg == 0){
	//■検索
		parent.fraKensaku.document.frmKensaku.action = "../gmr270/meisai.asp";
		parent.fraKensaku.document.frmKensaku.target = "fraMeisai";
		parent.fraKensaku.asSetDispCnt();
		parent.fraKensaku.document.frmKensaku.submit();
	}else if (xFlg == 1){
	//■仕入先プレビュー
		//更新あり
			parent.fraKensaku.document.frmKensaku.action = "../gmr270/crw.asp?hidPhase=<%=Request("hidPhase")%>&hidPage=" + csGetCookie("hidPage") + "&hidDate=" + csGetCookie("hidDate") + "&hidTime=" + csGetCookie("hidTime") + "&xFlg=" + xFlg;
//			parent.fraKensaku.document.frmKensaku.target = "RptFrame";
			parent.fraKensaku.document.frmKensaku.target = "frmRpt";
			parent.fraKensaku.document.frmKensaku.hidHakkoKbn.value = 0;
			//crw.aspへ渡すコード出力区分は、検索押下時のコード出力区分とする → 追加
			parent.fraKensaku.document.frmKensaku.hidCodePrn2.value = document.frmPre.hidCodePrn.value;
//			Win = window.open("","RptFrame","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
			Win = window.open("","frmRpt","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
			parent.fraMeisai.document.frmMeisai.hidUpFlg.value = 2
			parent.fraMeisai.document.frmMeisai.submit();	
	}else{
		parent.fraMeisai.document.frmMeisai.hidUpFlg.value = 2
	//■プレビュー
		parent.fraKensaku.document.frmKensaku.action = "../gmr270/crw.asp?hidPhase=<%=Request("hidPhase")%>&hidPage=" + csGetCookie("hidPage") + "&hidDate=" + csGetCookie("hidDate") + "&hidTime=" + csGetCookie("hidTime") + "&xFlg=" + xFlg;
		parent.fraKensaku.document.frmKensaku.target = "RptFrame";
		parent.fraKensaku.document.frmKensaku.hidHakkoKbn.value = 1;
		//crw.aspへ渡すコード出力区分は、検索押下時のコード出力区分とする → 追加
		parent.fraKensaku.document.frmKensaku.hidCodePrn2.value = document.frmPre.hidCodePrn.value;
		Win = window.open("","RptFrame","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		parent.fraMeisai.document.frmMeisai.submit();
	}
}

function ajInputTitle()
{
	asWindowChk();
	Win = window.open("../gmr270/default_title.asp","RptFrame","width=800,height=400,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");

}
//-->
</script>
<%
call csGetCookie	'クッキー取得関数の呼び出し
Call csSetCookie
%>
</head>
<body onUnload="asWindowChk();">

<table  height="100%" width="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr ALIGN="center"><td>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
		<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if (parent.fraKensaku.afSetselHacchu()){afFrmInfo(0);}" border="0" WIDTH="90" HEIGHT="18"></a></td>

		</tr>
<%
		if Request("hidCommandPhase")="1" or Request("hidCommandPhase")="3" then
		'検索結果表示後	
%>
			<!--仕入先プレビューボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgShiiresakiPreview1()" onMouseOut="imgShiiresakiPreview2()">
			<img SRC="images/shiiresakipreview.gif" name="imgShiiresakiPreview" alt="仕入先プレビュー" 
			onclick="asWindowChk();afFrmInfo(1);" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%	
		else
		'初期表示	
%>
			<!--仕入先プレビューボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="images/shiiresakipreview_disable.gif" name="imgShiiresakiPreview" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%
		end if
%>
<%
		if Request("hidCommandPhase")="1" then
		'検索結果表示後	
%>
			<!--プレビューボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgPreview1()" onMouseOut="imgPreview2()">
			<img SRC="../images/preview.gif" name="imgPreview" alt="プレビュー" border="0" WIDTH="90" HEIGHT="18"
				onclick="asWindowChk();afFrmInfo(2);"></a></td>
			</tr>
<%	
		else
		'初期表示	
%>
			<!--プレビューボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/preview_disable.gif" name="imgPreview" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%
		end if
	if cstr(Session("WK_ComType"))<> cstr(CON_SIIRE) then 

%>
		<!--ﾀｲﾄﾙ登録ﾎﾞﾀﾝ-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTitle1()" onMouseOut="imgTitle2()">
		<img SRC="images/Input_title.gif" name="imgTitle" alt="ﾀｲﾄﾙ登録" border="0" WIDTH="90" HEIGHT="18"
			onclick="ajInputTitle();"></a></td>
		</tr>
<%	end if %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
		<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
		<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>

<!--プレビューボタン-->	<%'検索押下時のコード出力区分 → 追加%>
<form method="POST" name="frmPre">
	<INPUT type="hidden" name="hidCodePrn" value="<%=Request("hidCodePrn")%>">
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
	</table>	

</body>
</html>
<%
	call csGetCookie	'クッキー取得関数の呼び出し
%>
