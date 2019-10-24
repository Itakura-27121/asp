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
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/05/18 Ver 002 部門／科目対応  by toho大森
'*  更新履歴　　　: 2005/06/08 Ver 003 計算結果クリア機能追加  by toho大森
'*  更新履歴　　　: 2005/06/22 Ver 004 計算結果削除機能追加  by toho大森
'*  更新履歴　　　: 2005/06/29 Ver 005 計算結果クリア機能隠蔽  by toho大森
'*  更新履歴　　　: 2005/09/22 Ver 006 終了時の文言修正  by toho大森
'*				  : 2011/04/27 Ver 11.4.27 検索条件「ﾒﾆｭｰ分類1・2」の追加 by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function imgKensaku1()
{
	if (imgSearch.disabled==false){
		document.imgSearch.src="images/kensaku_on.gif";}
}
function imgKensaku2()
{
	if (imgSearch.disabled==false){
		document.imgSearch.src="images/kensaku.gif";}
}
function imgDel1()
{
	if (imgDel.disabled==false){
		document.imgDel.src="images/calcdatadel_on.gif";}
}
function imgDel2()
{
	if (imgDel.disabled==false){
		document.imgDel.src="images/calcdatadel.gif";}
}
function imgClear1()
{
document.imgClear.src="images/clear_on.gif";
}
function imgClear2()
{
document.imgClear.src="images/clear.gif";
}
function imgKeisan1()
{
	if (imgKeisan.disabled==false){
		document.imgKeisan.src="images/keisankaishi_on.gif";}
}
function imgKeisan2()
{
	if (imgKeisan.disabled==false){
		document.imgKeisan.src="images/keisankaishi.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgPrev1()
{
	if (imgPrev.disabled==false){
		document.imgPrev.src="images/keisankakka_on.gif";}
}
function imgPrev2()
{
	if (imgPrev.disabled==false){
		document.imgPrev.src="images/keisankekka.gif";}
}
function imgInput1()
{
	if (imgInput.disabled==false){
		document.imgInput.src="images/input_on.gif";}
}
function imgInput2()
{
	if (imgInput.disabled==false){
		document.imgInput.src="images/input.gif";}
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function imgJokenshitei1()
{
document.imgJokenshitei.src="images/jokenshiteigamen_on.gif";
}
function imgJokenshitei2()
{
document.imgJokenshitei.src="images/jokenshiteigamen.gif";
}
//プログラム終了確認
function afAskEnd()
{
	//未更新確認
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
		return true;
	}
	<%' csAskEnd "ﾒﾆｭｰ別発注入力" %>
	<% csAskEnd "ﾒﾆｭｰ食材計算" %>
	return true;
}
//計算開始
function KeisanKaishi()
{
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	if (parent.fraMeisai.ChkKoushin()== false){
		return false;
	}
	parent.fraMeisai.document.frmKoushin.hidPhase.value = 2;
	//ﾒﾆｭｰ分類1／ﾒﾆｭｰ分類2
//	var xSelIdx = parent.fraKensaku.document.frmKensaku.hidMenuBunrui1.selectedIndex
//	parent.fraMeisai.document.frmKoushin.hidMenuBunrui1.value = parent.fraKensaku.document.frmKensaku.hidMenuBunrui1.options[xSelIdx].value;
//	var xSelIdx = parent.fraKensaku.document.frmKensaku.hidMenuBunrui2.selectedIndex
//	parent.fraMeisai.document.frmKoushin.hidMenuBunrui2.value = parent.fraKensaku.document.frmKensaku.hidMenuBunrui2.options[xSelIdx].value;
		
	parent.fraMeisai.document.frmKoushin.submit();
	DisabledSet();
}
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新していませんがよろしいですか？")==false){
			return false;
		}
	}
	return true;
}

var PrevWin;
//週間発注入力(メニュー計算)起動
function ajPopInput(){
//	PrevWin = window.open("../ghf210/default.asp","InputWin","width=970,height=600,toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
	parent.fraKensaku.ajPopInput();

}
//メニュー計算結果起動
function ajPopPrev(){
//	PrevWin = window.open("../ghr200/default.asp?hidPhase=1","PrevWin","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,statusbar=no,locationbar=no,resizable=yes");
	parent.fraKensaku.ajPopPrev();

}
function ajSearch(){
	if (AskNoKoushin()) {
	
		parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
		parent.fraKensaku.frmKensaku.submit();
		DisabledSet();
	}
}
//削除 ⇒ 既に初期起動時に一回検索が動作してるので直接meisai.aspをsubmit
function ajDel()
{
	if (confirm("表示中の店舗・部門・科目・ﾒﾆｭｰ分類の入力データと計算結果データを削除します。よろしいですか？")==false){
		return false;
	}

	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	parent.fraMeisai.document.frmKoushin.hidPhase.value = 4;	
	
	
	//ﾒﾆｭｰ分類1／ﾒﾆｭｰ分類2
//	var xSelIdx = parent.fraKensaku.document.frmKensaku.hidMenuBunrui1.selectedIndex
//	parent.fraMeisai.document.frmKoushin.hidMenuBunrui1.value = parent.fraKensaku.document.frmKensaku.hidMenuBunrui1.options[xSelIdx].value;
//	var xSelIdx = parent.fraKensaku.document.frmKensaku.hidMenuBunrui2.selectedIndex
//	parent.fraMeisai.document.frmKoushin.hidMenuBunrui2.value = parent.fraKensaku.document.frmKensaku.hidMenuBunrui2.options[xSelIdx].value;

	parent.fraMeisai.document.frmKoushin.submit();
	DisabledSet();
}
//クリア ⇒ 既に初期起動時に一回検索が動作してるので直接meisai.aspをsubmit
function ajClear()
{
	if (confirm("画面表示中の店舗・部門・科目での入力数をクリアします。よろしいですか？")==false){
		return false;
	}
	parent.fraMeisai.document.frmKoushin.hidPhase.value = 3;
	parent.fraMeisai.document.frmKoushin.submit();
}
//DISABLED設定
function DisabledSet(){
	document.imgSearch.disabled=true;
	document.imgSearch.src="../images/kensaku_disable.gif";
	document.imgDel.disabled=true;
	document.imgDel.src="images/calcdatadel_disable.gif";
	document.imgKeisan.disabled=true;
	document.imgKeisan.src="images/keisankaishi_disable.gif";
	document.imgPrev.disabled=true;
	document.imgPrev.src="images/keisankekka_disable.gif";
	document.imgInput.disabled=true;
	document.imgInput.src="images/input_disable.gif";
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<body>

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="images/kensaku.gif" name="imgSearch" alt="再検索" 
			onclick="ajSearch();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%	'HTML文作成
	select case Request("hidCommandPhase")
	Case "1"
	'検索後表示
%>
	<!--計算結果削除ボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgDel1()" onMouseOut="imgDel2()">
			<img SRC="images/calcdatadel.gif" name="imgDel" alt="計算結果削除" 
			onclick="ajDel();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--クリアボタン(使用可)-->
<!--	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgClear1()" onMouseOut="imgClear2()">
			<img SRC="images/clear.gif" name="imgClear" alt="クリア" 
			onclick="ajClear();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>	-->
	<!--計算開始ボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKeisan1()" onMouseOut="imgKeisan2()">
			<img SRC="images/keisankaishi.gif" name="imgKeisan" alt="計算開始" 
			onclick="if(parent.fraMeisai.ChkKoushin()){KeisanKaishi();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--計算結果表示ボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgPrev1()" onMouseOut="imgPrev2()">
			<img SRC="images/keisankekka.gif" name="imgPrev" alt="計算結果表示" 
			onclick="ajPopPrev();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--発注入力ボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgInput1()" onMouseOut="imgInput2()">
			<img SRC="images/input.gif" name="imgInput" alt="発注入力" 
			onclick="ajPopInput();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%
	Case else
	'初期表示
%>
	<!--計算結果削除ボタン(使用不可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<img SRC="images/calcdatadel_disable.gif" name="imgDel" alt="計算結果削除" border="0" WIDTH="90" HEIGHT="18"></td></tr>
	<!--クリアボタン(使用不可)-->
<!--	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<img SRC="images/clear_disable.gif" name="imgClear" alt="クリア" border="0" WIDTH="90" HEIGHT="18"></td></tr>	-->
	<!--計算開始ボタン(使用不可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<img SRC="images/keisankaishi_disable.gif" name="imgKeisan" alt="計算開始" border="0" WIDTH="90" HEIGHT="18"></td></tr>
	<!--計算結果表示ボタン(使用不可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<img SRC="images/keisankekka_disable.gif" name="imgPrev" alt="計算結果表示" border="0" WIDTH="90" HEIGHT="18"></td></tr>
	<!--発注入力ボタン(使用不可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<img SRC="images/input_disable.gif" name="imgInput" alt="発注入力" border="0" WIDTH="90" HEIGHT="18"></td></tr>
<%
	end select
%>
	<!--条件設定画面ボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgJokenshitei1()" onMouseOut="imgJokenshitei2()">
			<img SRC="images/jokenshiteigamen.gif" name="imgJokenshitei" alt="条件設定画面" 
			onclick="if(afAskEnd()){frmHacchuShitei.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾒﾆｭｰに戻るボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
			onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
	<tr HEIGHT="18">
		<td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
			onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--発注条件設定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</table>

</body>
</html>
