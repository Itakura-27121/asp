<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : 画面表示
'*  備考        :
'*  更新履歴    : 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'*              : 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensaku1()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensaku2()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afKoushin1()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/Koushin_on.gif";
	}
}
function afKoushin2()
{
	if (afIsEnabled(document.imgKoushin)) {
		document.imgKoushin.src="../images/Koushin.gif";
	}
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
	<% csAskEnd "売上分類別入力" %>
	return true;
}


//検索押下時
function afClkKensaku(){
	
	//売上日チェック：システム日付以降はエラー
	if (afSysDateCompare(parent.fraKensaku.frmKensaku.selUriageYear,parent.fraKensaku.frmKensaku.selUriageMonth,parent.fraKensaku.frmKensaku.selUriageDay)==false){return false};
	<%csChkDate "parent.fraKensaku.frmKensaku.selUriageYear","parent.fraKensaku.frmKensaku.selUriageMonth","parent.fraKensaku.frmKensaku.selUriageDay"%>

	//部門有無フラグ設定
	if (parent.fraKensaku.frmKensaku.selBumonList.disabled==true){
		parent.fraKensaku.frmKensaku.hidTBunruiFlg.value="1";
	}else{
		parent.fraKensaku.frmKensaku.hidTBunruiFlg.value="0";
	}
	
	//部門入力チェック
	if (parent.fraKensaku.frmKensaku.selBumonList.disabled==false){
		if (parent.fraKensaku.frmKensaku.selBumonList.selectedIndex == -1){
			alert("部門名が選択されていません")
			return false;
		}
	}
	
	//2重クリック防止
	afDisable();
	
	parent.fraKensaku.frmKensaku.submit();
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = parent.fraKensaku.frmKensaku.hidSysYear.value;
	var xSysMonth = parent.fraKensaku.frmKensaku.hidSysMonth.value;
	var xSysDay = parent.fraKensaku.frmKensaku.hidSysDay.value;
	var xSysDate;
	var xUriageDate;
	
	//システム日付のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}

	//売上日のフォーマット
	xUriageDate = xYear.value;
	if (xMonth.value.length == 1){
		xUriageDate = xUriageDate + "0" + xMonth.value;
	}else{
		xUriageDate = xUriageDate + xMonth.value;
	}
	if (xDay.value.length == 1){
		xUriageDate = xUriageDate + "0" + xDay.value;
	}else{
		xUriageDate = xUriageDate + xDay.value;
	}

	//大小比較
	if (eval(xUriageDate) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		parent.fraKensaku.frmKensaku.selUriageYear.focus();
		return false;
	}

	return true;
}

//更新押下時
function afClkKoushin(){
		
	if (confirm("更新してもよろしいですか？")){
		
		//2重クリック防止
		afDisable();	
		
		//入力ﾁｪｯｸ　& 数値化
		parent.fraMeisai.afChkKoushin();
	
		parent.fraMeisai.frmMeisai.hidPhase.value = 1;
		parent.fraMeisai.frmMeisai.submit();
	}
	
}

//2重クリック防止
function afDisable(){

	imgKensaku.src="../images/kensakukaishi_disable.gif"
	imgKensaku.setAttribute("disabled", true);
	imgKoushin.src="../images/koushin_disable.gif"
	imgKoushin.setAttribute("disabled", true);
}
//2重クリック解除
function afDisableOff(){

	imgKensaku.src="../images/kensakukaishi.gif"
	imgKensaku.removeAttribute("disabled");
	imgKoushin.src="../images/koushin.gif"
	imgKoushin.removeAttribute("disabled");
}

-->
</script>
</head>
<body>

<%	'HTML文作成

	%>
	<table ALIGN="center" valign="middle" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" >
		<!--検索ボタン-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="afKensaku1()" onMouseOut="afKensaku2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afClkKensaku();" border="0" width="90px" height="18px"></a></td>
		</tr>
		
		<!--更新ボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="afKoushin1()" onMouseOut="afKoushin2()">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新" onclick="afClkKoushin();" border="0" width="90px" height="18px" disabled></a></td>
		</tr>
	
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90px" HEIGHT="18px"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center">
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<% End If %>

	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	

</body>
</html>
