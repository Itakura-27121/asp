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
'*  更新履歴    : 2001/02/06 Ver 001 版数を001とする  by 林田
'*              : 2011/01/06 Rev 11.1.6 一括承認ﾎﾞﾀﾝ押下後制御追加 by 神田
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//全件検索
function afZenKensakuimg1() {
	if (afIsEnabled(document.imgZenKensaku)) {
		document.imgZenKensaku.src="images/zenkenkensaku_on.gif";
	}
}
function afZenKensakuimg2() {
	if (afIsEnabled(document.imgZenKensaku)) {
		document.imgZenKensaku.src="images/zenkenkensaku.gif";
	}
}

//新規分検索
function afSinkiKensakuimg1() {
	if (afIsEnabled(document.imgSinkiKensaku)) {
		document.imgSinkiKensaku.src="images/shinkibunkensaku_on.gif";
	}
}
function afSinkiKensakuimg2() {
	if (afIsEnabled(document.imgSinkiKensaku)) {
		document.imgSinkiKensaku.src="images/shinkibunkensaku.gif";
	}
}

//更新分検索
function afKousinKensakuimg1() {
	if (afIsEnabled(document.imgKousinKensaku)) {
		document.imgKousinKensaku.src="images/koushinbunkensaku_on.gif";
	}
}
function afKousinKensakuimg2() {
	if (afIsEnabled(document.imgKousinKensaku)) {
		document.imgKousinKensaku.src="images/koushinbunkensaku.gif";
	}
}

//未更新分検索
function afMiKousinKensakuimg1() {
	if (afIsEnabled(document.imgMiKousinKensaku)) {
		document.imgMiKousinKensaku.src="images/misyoribun_on.gif";
	}
}
function afMiKousinKensakuimg2() {
	if (afIsEnabled(document.imgMiKousinKensaku)) {
		document.imgMiKousinKensaku.src="images/misyoribun.gif";
	}
}

//一括承認
function afIkkatsuSyoninimg1() {
	if (afIsEnabled(document.imgIkkatsuSyonin)) {
		document.imgIkkatsuSyonin.src="../images/ikkatusyonin_on.gif";
	}
}
function afIkkatsuSyoninimg2() {
	if (afIsEnabled(document.imgIkkatsuSyonin)) {
		document.imgIkkatsuSyonin.src="../images/ikkatusyonin.gif";
	}
}

//メニューへ戻る
function afMenuimg1() {
    document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2() {
    document.imgMenu.src="../images/menu.gif";
}

//トップに戻る
function afTopimg1() {
    document.imgTop.src="../images/top_on.gif";
}
function afTopimg2() {
    document.imgTop.src="../images/top.gif";
}

//エラーチェック
//対象日チェック(検索ボタン押下時)
function afErrChk()
{
	//妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.TaishoFrom_Year", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Month", _
			     "parent.fraList.document.frmSearch.TaishoFrom_Day" %>
			     
	<% csChkDate "parent.fraList.document.frmSearch.TaishoTo_Year", _
			     "parent.fraList.document.frmSearch.TaishoTo_Month", _
			     "parent.fraList.document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "parent.fraList.document.frmSearch.TaishoFrom_Year", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Month", _
					 "parent.fraList.document.frmSearch.TaishoFrom_Day", _
					 "parent.fraList.document.frmSearch.TaishoTo_Year", _
					 "parent.fraList.document.frmSearch.TaishoTo_Month", _
					 "parent.fraList.document.frmSearch.TaishoTo_Day" %>

	//ﾎﾞﾀﾝ使用不可
	asjBtnDisabled();
	//Cookie保存
	parent.fraList.asjSetKensuCookie(parent.fraList.frmSearch.selHyoujiKensuList.value);

	return true;
}

//ﾎﾞﾀﾝ使用不可
function asjBtnDisabled(){

	document.imgZenKensaku.setAttribute("disabled", true);
	document.imgZenKensaku.src = "images/zenkenkensaku_disable.gif";
	document.imgSinkiKensaku.setAttribute("disabled", true);
	document.imgSinkiKensaku.src = "images/shinkibunkensaku_disable.gif";
	document.imgKousinKensaku.setAttribute("disabled", true);
	document.imgKousinKensaku.src = "images/koushinbunkensaku_disable.gif";
	document.imgMiKousinKensaku.setAttribute("disabled", true);
	document.imgMiKousinKensaku.src = "images/misyoribun_disable.gif";
	document.imgIkkatsuSyonin.setAttribute("disabled", true);
	document.imgIkkatsuSyonin.src = "../images/ikkatusyonin_disable.gif";
}

//明細画面ﾎﾞﾀﾝ使用不可
function asjMeisaiBtnDisabled(){

	parent.fraMeisai.frmKousin.btnChecked_All.setAttribute("disabled", true);	
	parent.fraMeisai.frmKousin.btnChecked_None.setAttribute("disabled", true);
	if (parent.fraMeisai.frmKousin.btnBefore){
		parent.fraMeisai.frmKousin.btnBefore.setAttribute("disabled", true);
	}
	if (parent.fraMeisai.frmKousin.btnAfter){
		parent.fraMeisai.frmKousin.btnAfter.setAttribute("disabled", true);
	}
	parent.fraMeisai.frmKousin.btnUp.setAttribute("disabled", true);
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "食材承認一覧" %>
	return true;
}

//一括承認の確認メッセージ
function afIkkatsuMsg()
{
	if (confirm("一括して承認します、よろしいですか？")==false){
		return false;
	}
	return true;
}

-->
</script>

<body onunload="parent.fraList.asjSetKensuCookie(parent.fraList.frmSearch.selHyoujiKensuList.value);">
	<center>
	<!--コマンドボタン-->
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr><!--全件検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afZenKensakuimg1()" 
													  onMouseOut="afZenKensakuimg2()">
				<img SRC="images/zenkenkensaku.gif" name="imgZenKensaku" alt="全件検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=1;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--新規分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afSinkiKensakuimg1()" 
													  onMouseOut="afSinkiKensakuimg2()">
				<img SRC="images/shinkibunkensaku.gif" name="imgSinkiKensaku" alt="新規分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=2;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--更新分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afKousinKensakuimg1()" 
													  onMouseOut="afKousinKensakuimg2()">
				<img SRC="images/koushinbunkensaku.gif" name="imgKousinKensaku" alt="更新分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=3;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
				<!--未更新分検索ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMiKousinKensakuimg1()" 
													  onMouseOut="afMiKousinKensakuimg2()">
				<img SRC="images/misyoribun.gif" name="imgMiKousinKensaku" alt="未処理分検索" 
													   onclick="if(afErrChk()){parent.fraList.document.frmSearch.hidPhase.value=4;
																	parent.fraList.document.frmSearch.submit();}"
													   border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%	if Request("hidCommandPhase")=1 then	%>
			<tr>
				<!--一括承認ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afIkkatsuSyoninimg1()" 
													  onMouseOut="afIkkatsuSyoninimg2()">
				<img SRC="../images/ikkatusyonin.gif" name="imgIkkatsuSyonin" alt="一括承認" 
													   onclick="if(afIkkatsuMsg())
																{asjBtnDisabled();asjMeisaiBtnDisabled();
																parent.fraMeisai.document.frmKousin.hidIkkatu.value=1;
																parent.fraMeisai.document.frmKousin.submit();}"
																border="0" WIDTH="90" HEIGHT="18"></a></td>
<%	else	%>
			<tr>
				<!--一括承認ボタン(使用可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/ikkatusyonin_disable.gif" name="imgIkkatsuSyonin" alt="一括承認"
																border="0" WIDTH="90" HEIGHT="18"></td>
<%	end if	%>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afMenuimg1()" 
													  onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" 
													  onMouseOver="afTopimg1()" 
													  onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
			</form>
		</table></center>


</body>
</html>

