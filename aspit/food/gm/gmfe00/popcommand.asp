<%@ Language=VBScript %><% Option Explicit %>
<%
'*******************************************************************************
'	ファイル名		: popcommand.asp
'	版数			: 1.0.0
'	機能概要		: 初期画面を表示
'	備考			:
'	更新履歴		: 2007/01/10 Rev6.12.27 新規作成 by 安倍
'*******************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック作成支援</title>

<script Language="JavaScript">
<!--
	history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
	if(document.imgKensakuimg.disabled == false) {
		document.imgKensakuimg.src="./images/tsuikakensaku_on.gif";
	}
}
function afKensakuimg2()
{
	if(document.imgKensakuimg.disabled == false) {
		document.imgKensakuimg.src="./images/tsuikakensaku.gif";
	}
}
function afReflectOBImg1() {
	if(document.imgPopReflectOB.disabled == false) {
		document.imgPopReflectOB.src = "./images/obhanei_on.gif";
	}
}
function afReflectOBImg2() {
	if(document.imgPopReflectOB.disabled == false) {
		document.imgPopReflectOB.src = "./images/obhanei.gif";
	}
}
function afCloseimg1()
{
	if(document.imgCloseimg.disabled == false) {
		document.imgCloseimg.src="../images/tojiru_on.gif";
	}
}
function afCloseimg2()
{
	if(document.imgCloseimg.disabled == false) {
		document.imgCloseimg.src="../images/tojiru.gif";
	}
}

// Cookieから初期値を取得
//function asGetCookie() {
//	var apTemp;
//
//	// 表示件数
//	apTemp = csGetCookie("DefaultPopKensu");
//	if(apTemp == ""){apTemp = 10;};
//	parent.fraPopSearch.document.frmPopSearch.selPopHyoujiKensu.value = apTemp;
//
//	return false;
//}
//検索押下時の処理
function afKensaku()
{
	var	apIdx;
	var apTemp;
	var apSyokuzai;

	// 検索条件項目の入力値チェック
	apSyokuzai = 0
	// 選択が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkSentaku.checked == true){apSyokuzai = 1;};
	// 未選択が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkNoSentaku.checked == true){apSyokuzai = 1;};
	// 新規追加が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkShinki.checked == true){apSyokuzai = 1;};
	// 変更無が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkNoModify.checked == true){apSyokuzai = 1;};
	// 	削除が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkDelete.checked == true){apSyokuzai = 1;};
	// 未設定が選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkNone.checked == true){apSyokuzai = 1;};
	// 全てが選ばれているか
	if(parent.fraPopSearch.document.frmPopSearch.chkAll.checked == true){apSyokuzai = 1;};
	if(apSyokuzai == 0) {
		alert("表示食材を選択してください");
		return false;
	}

	// 仕入先セレクトボックス
	if(parent.fraPopSearch.document.frmPopSearch.selShiiresaki.selectedIndex < 0) {
		alert("仕入先を選択してください");
		parent.fraPopSearch.document.frmPopSearch.selShiiresaki.focus();
		return false;
	}
	// 食材大分類
	if(parent.fraPopSearch.document.frmPopSearch.selDaibunrui.selectedIndex < 0) {
		alert("食材大分類を選択してください");
		parent.fraPopSearch.document.frmPopSearch.selDaibunrui.focus();
		return false;
	}
	// 食材中分類
	if(parent.fraPopSearch.document.frmPopSearch.selTyubunrui.selectedIndex < 0) {
		alert("食材中分類を選択してください");
		parent.fraPopSearch.document.frmPopSearch.selTyubunrui.focus();
		return false;
	}

	// ﾒﾆｭｰ名称の桁数チェック
	if(csFuncChkLength(parent.fraPopSearch.document.frmPopSearch.txtSyokuzaiNm, 50) == false){return false;};

	// 表示件数をCookieに保存
	csSetCookie("DefaultPopHyoujiKensu", parent.fraPopSearch.document.frmPopSearch.selPopHyoujiKensu.value);


	// 表示件数を設定
	frmPopMeisai.selPopHyoujiKensu.value = parent.fraPopSearch.document.frmPopSearch.selPopHyoujiKensu.value;
	frmPopMeisai.hidKensakuHoukou.value = 0;
	frmPopMeisai.hidRcdNum.value = 0;
	// 表示食材チェックボックスの選択状態を設定
	frmPopMeisai.chkSentaku.value = parent.fraPopSearch.document.frmPopSearch.chkSentaku.checked ? 1 : 0;
	frmPopMeisai.chkNoSentaku.value = parent.fraPopSearch.document.frmPopSearch.chkNoSentaku.checked ? 1 : 0;
	frmPopMeisai.chkShinki.value = parent.fraPopSearch.document.frmPopSearch.chkShinki.checked  ? 1 : 0;
	frmPopMeisai.chkNoModify.value = parent.fraPopSearch.document.frmPopSearch.chkNoModify.checked ? 1 : 0;
	frmPopMeisai.chkDelete.value = parent.fraPopSearch.document.frmPopSearch.chkDelete.checked ? 1 : 0;
	frmPopMeisai.chkNone.value = parent.fraPopSearch.document.frmPopSearch.chkNone.checked ? 1 : 0;
	frmPopMeisai.chkAll.value = parent.fraPopSearch.document.frmPopSearch.chkAll.checked ? 1 : 0;
	// 仕入先セレクトボックス
	apTemp = ''
	for(apIdx = 0 ; apIdx < parent.fraPopSearch.document.frmPopSearch.selShiiresaki.length ; apIdx++) {
		if(parent.fraPopSearch.document.frmPopSearch.selShiiresaki.options[apIdx].selected == true) {
			if(apTemp != ''){apTemp += ',';};
			apTemp += parent.fraPopSearch.document.frmPopSearch.selShiiresaki.options[apIdx].value;
		}
	}
	frmPopMeisai.selShiiresaki.value = apTemp;
	// 食材大分類
	apTemp = ''
	for(apIdx = 0 ; apIdx < parent.fraPopSearch.document.frmPopSearch.selDaibunrui.length ; apIdx++) {
		if(parent.fraPopSearch.document.frmPopSearch.selDaibunrui.options[apIdx].selected == true) {
			if(apTemp != ''){apTemp += ',';};
			apTemp += parent.fraPopSearch.document.frmPopSearch.selDaibunrui.options[apIdx].value;
		}
	}
	frmPopMeisai.selDaibunrui.value = apTemp;
	// 食材中分類
	apTemp = ''
	for(apIdx = 0 ; apIdx < parent.fraPopSearch.document.frmPopSearch.selTyubunrui.length ; apIdx++) {
		if(parent.fraPopSearch.document.frmPopSearch.selTyubunrui.options[apIdx].selected == true) {
			if(apTemp != ''){apTemp += ',';};
			apTemp += parent.fraPopSearch.document.frmPopSearch.selTyubunrui.options[apIdx].value;
		}
	}
	frmPopMeisai.selTyubunrui.value = apTemp;
	// 食材CDFrom
	frmPopMeisai.txtSyokuzaiCdFrom.value = parent.fraPopSearch.document.frmPopSearch.txtSyokuzaiCdFrom.value;
	// 食材CDTo
	frmPopMeisai.txtSyokuzaiCdTo.value = parent.fraPopSearch.document.frmPopSearch.txtSyokuzaiCdTo.value;
	// 食材名称
	frmPopMeisai.txtSyokuzaiNm.value = parent.fraPopSearch.document.frmPopSearch.txtSyokuzaiNm.value;

	frmPopMeisai.hidScreenPhase.value = 3;
	frmPopMeisai.submit();
	return true;
}
// OB反映
function afReflect() {
	parent.fraPopMeisai.afUpdateWk();
//	frmPopMeisai.hidScreenPhase.value = 4;
//	frmPopMeisai.submit();

	top.window.opener.frmMeisai.hidScreenPhase.value = 4;
	top.window.opener.frmMeisai.hidKensakuHoukou.value = 1;
	top.window.opener.frmMeisai.hidRcdNum.value = top.window.opener.frmMeisai.selHyoujiKensu.value * (top.window.opener.frmMeisai.selPage.selectedIndex - 1);
	top.window.opener.frmMeisai.submit();
//	return true;
}
// 閉じる
function afClose() {
	frmClose.submit();
}
// 親ウィンドウへのDisable制御
function afParentDisabled(bMode) {
	if(bMode == true) {
		top.window.opener.parent.fraCommand.document.imgKensakuimg.disabled = true;
		top.window.opener.parent.fraCommand.document.imgKensakuimg.src = "./images/kensakujikkou_disable.gif";
		top.window.opener.parent.fraCommand.document.imgPrintOB.disabled = true;
		top.window.opener.parent.fraCommand.document.imgPrintOB.src="./images/obprint_disable.gif"
		top.window.opener.parent.fraCommand.document.imgReflectOB.disabled = true;
		top.window.opener.parent.fraCommand.document.imgReflectOB.src="./images/obhanei_disable.gif"
	} else {
		top.window.opener.parent.fraCommand.document.imgKensakuimg.disabled = false;
		top.window.opener.parent.fraCommand.document.imgKensakuimg.src="./images/kensakujikkou.gif"
		top.window.opener.parent.fraCommand.document.imgPrintOB.disabled = false;
		top.window.opener.parent.fraCommand.document.imgPrintOB.src="./images/obprint.gif"
		top.window.opener.parent.fraCommand.document.imgReflectOB.disabled = false;
		top.window.opener.parent.fraCommand.document.imgReflectOB.src="./images/obhanei.gif"
	}

}
<%
Call csFuncIsNumeric()
Call csFuncNumcompare()
Call csFuncChkLength()
%>
// 入力項目のチェック処理
function afCheckInputValue(){
	var apIdx;
	var apForm;

	return true;
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "オーダブック反映詳細" %>
	return true;
}
-->
</script>
<%
	Call csSetCookie
	Call csGetCookie
%>
</head>

<body onload="afParentDisabled(true);" onunload="afParentDisabled(false);">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--検索実行ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="./images/tsuikakensaku.gif" name="imgKensakuimg" alt="検索実行"
				onclick="afKensaku();return false;" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!-- OB反映 -->
	<tr>
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afReflectOBImg1()" onMouseOut="afReflectOBImg2()">
				<img src="images/obhanei_disable.gif" disabled name="imgPopReflectOB" alt="OB反映"
					onclick="afReflect();" border="0" width="90px" height="18px"></a></td></tr>
	<tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">
			<img src="../images/tojiru.gif" name="imgCloseimg" alt="閉じる"
				onclick="afClose();return false;" border="0" width="90" height="18"></a></td></tr>
	</table>
	<form action="JavaScript:window.close();" method="post" name="frmClose" target="_parent" onsubmit="return false;"></form>
	<form action="popmeisai.asp" method="post" name="frmPopMeisai" target="fraPopMeisai" onsubmit="return false">
		<input type="hidden" name="hidScreenPhase">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNum">
		<input type="hidden" name="selPopHyoujiKensu">
		<input type="hidden" name="selShiiresaki">
		<input type="hidden" name="selDaibunrui">
		<input type="hidden" name="selTyubunrui">
		<input type="hidden" name="txtSyokuzaiCdFrom">
		<input type="hidden" name="txtSyokuzaiCdTo">
		<input type="hidden" name="txtSyokuzaiNm">

		<input type="hidden" name="chkSentaku">
		<input type="hidden" name="chkNoSentaku">
		<input type="hidden" name="chkShinki">
		<input type="hidden" name="chkNoModify">
		<input type="hidden" name="chkDelete">
		<input type="hidden" name="chkNone">
		<input type="hidden" name="chkAll">

		<input type="hidden" name="hidSakuseiJikan" value="<%=Request("hidSakuseiJikan")%>">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKensakuJyouken" value="<%=Request("hidKensakuJyouken")%>">
		<input type="hidden" name="hidKeyCd" value="<%=Request("hidKeyCd")%>">
		<input type="hidden" name="hidKeyNm" value="<%=Request("hidKeyNm")%>">
		<input type="hidden" name="hidHattyuBunruiCd" value="<%=Request("hidHattyuBunruiCd")%>">
		<input type="hidden" name="hidHattyuBunruiNm" value="<%=Request("hidHattyuBunruiNm")%>">
		<input type="hidden" name="hidSyokuzaiKensu" value="<%=Request("hidSyokuzaiKensu")%>">
		<input type="hidden" name="hidMeisaiCnt">
	</form>
	<form action="popsearch.asp" method="post" name="frmPopSearch" target="fraPopSearch" onsubmit="return false">
		<input type="hidden" name="selPopHyoujiKensu">
	</form>
</body>
</html>

