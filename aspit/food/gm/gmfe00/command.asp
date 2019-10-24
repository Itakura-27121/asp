<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2006/12/26 Rev 6.12.27 新規作成 by 安倍
'*          　　　　: 2010/05/24 Rev10.5.24 ﾒﾆｭｰ分類1・2の選択状態チェック処理追加 by 宮本
'*          　　    : 2012/06/05 Rev 12.6.5 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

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
		document.imgKensakuimg.src="./images/kensakujikkou_on.gif";
	}
}
function afKensakuimg2()
{
	if(document.imgKensakuimg.disabled == false) {
		document.imgKensakuimg.src="./images/kensakujikkou.gif";
	}
}
function afPrintOBImg1() {
	if(document.imgPrintOB.disabled == false) {
		document.imgPrintOB.src = "./images/obprint_on.gif";
	}
}
function afPrintOBImg2() {
	if(document.imgPrintOB.disabled == false) {
		document.imgPrintOB.src = "./images/obprint.gif";
	}
}
function afReflectOBImg1() {
	if(document.imgReflectOB.disabled == false) {
		document.imgReflectOB.src = "./images/obhanei_on.gif";
	}
}
function afReflectOBImg2() {
	if(document.imgReflectOB.disabled == false) {
		document.imgReflectOB.src = "./images/obhanei.gif";
	}
}
function afMenuimg1()
{
	if(document.imgMenuimg.disabled == false) {
		document.imgMenuimg.src="../images/menu_on.gif";
	}
}
function afMenuimg2()
{
	if(document.imgMenuimg.disabled == false) {
		document.imgMenuimg.src="../images/menu.gif";
	}
}
function afTopimg1()
{
	if(document.imgTopimg.disabled == false) {
		document.imgTopimg.src="../images/top_on.gif";
	}
}
function afTopimg2()
{
	if(document.imgTopimg.disabled == false) {
		document.imgTopimg.src="../images/top.gif";
	}
}
function asDisalbed(apMode){
	if(apMode == true) {
		document.imgKensakuimg.disabled = true;
		document.imgKensakuimg.src="./images/kensakujikkou_disable.gif"
		document.imgPrintOB.disabled = true;
		document.imgPrintOB.src="./images/obprint_disable.gif"
		document.imgReflectOB.disabled = true;
		document.imgReflectOB.src="./images/obhanei_disable.gif"
	} else {
		document.imgKensakuimg.disabled = false;
		document.imgKensakuimg.src="./images/kensakujikkou.gif"
		document.imgPrintOB.disabled = false;
		document.imgPrintOB.src="./images/obprint.gif"
		document.imgReflectOB.disabled = false;
		document.imgReflectOB.src="./images/obhanei.gif"
	}
}
var PopPrint;
// OB印刷
function afPrintOB() {
	var	apIdx;
	var apChecked;

	// 表示中画面で選択されている項目を反映
	parent.fraMeisai.document.frmMeisai.hidScreenPhase.value = 2;
	parent.fraMeisai.document.frmMeisai.hidKensakuHoukou.value = 1;
	parent.fraMeisai.document.frmMeisai.hidRcdNum.value = parent.fraMeisai.document.frmMeisai.selHyoujiKensu.value * (parent.fraMeisai.document.frmMeisai.selPage.selectedIndex - 1);
	parent.fraMeisai.document.frmMeisai.submit();

	// OB印刷画面をポップアップ
	PopPrint = window.open("", "PopPrint", "width=750px,height=500px,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	PopPrint.moveTo(0, 0);
	frmPopPrint.hidPhase.value = <%=Request("hidPhase")%>;
	frmPopPrint.hidScreenPhase.value = "";
	frmPopPrint.hidSakuseiJikan.value = parent.fraMeisai.document.frmMeisai.hidSakuseiJikan.value;
	frmPopPrint.hidKensakuJyouken.value = frmMeisai.hidKensakuJyouken.value;
	frmPopPrint.hidKeyCd.value = frmMeisai.hidKeyCd.value;
	frmPopPrint.hidHattyuBunruiCd.value = frmMeisai.hidHattyuBunruiCd.value;
	frmPopPrint.submit();
	return true;
}
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (PopPrint==null){
		return true;
	}else{
		PopPrint.close();
	}
}
// Cookieから初期値を取得
function asGetCookie() {
	var apTemp;
	var	apForm;

	// フォームオブジェクトをコピー
//	apForm = parent.fraSearch.document.frmSearch;
	apForm = frmSearch;

	// 支援条件
	apTemp = csGetCookie("DefaultShienJyouken");
	if(apTemp == ""){apTemp = 0;};
//	apForm.rdoSakuseiShienJyouken[apTemp].checked = true;
	apForm.rdoSakuseiShienJyouken.value = apTemp;

	// ﾒﾆｭｰ区分
	apTemp = csGetCookie("DefaultMenuKubun");
	if(apTemp == ""){apTemp = 0;};
	apForm.hidMenuKubun.value = apTemp;

	// 検索条件
	apTemp = csGetCookie("DefaultKensakuJyouken");
	if(apTemp == ""){apTemp = 0;};
//	apForm.rdoKensakuJyoken[apTemp].checked = true;
	apForm.rdoKensakuJyoken.value = apTemp;

	// 表示件数
	apTemp = csGetCookie("DefaultKensu");
	if(apTemp == ""){apTemp = 15;};
	apForm.selHyoujiKensu.value = apTemp;

	apForm.hidPhase.value = <%=Request("hidPhase")%>;

	apForm.submit();
	return true;
}
//検索押下時の処理
function afKensaku()
{
	var	apIdx;
	var	apForm;
	var apShienJyouken;

	// ポップアップ画面が開いていたら閉じる
	asWindowChk();

	// フォームオブジェクトをコピー
	apForm = parent.fraSearch.document.frmSearch;

	// 入力項目チェック
	if(afCheckInputValue() == false){return false;};

	// 支援条件をCookieに保存
	for(apIdx = 0 ; apIdx < 4 ; apIdx++) {
		if(apForm.rdoSakuseiShienJyouken[apIdx].checked == true){break;};
	}
	if(apIdx > 3){apIdx = 0;};
	apShienJyouken = apIdx;
	csSetCookie("DefaultShienJyouken", apShienJyouken);

	// ﾒﾆｭｰ区分をCookieに保存
	csSetCookie("DefaultMenuKubun", apForm.hidMenuKubun.value);

	// 検索条件をCookieに保存
	for(apIdx = 0 ; apIdx < 2 ; apIdx++) {
		if(apForm.rdoKensakuJyoken[apIdx].checked == true) {break;};
	}
	if(apIdx > 1){apIdx = 0;};
	csSetCookie("DefaultKensakuJyouken", apIdx);

	// 表示件数をCookieに保存
	csSetCookie("DefaultKensu", apForm.selHyoujiKensu.value);

	// 検索条件を明細画面用のFormに設定
	afSetMeisaiValue(apShienJyouken, apIdx);

	// ボタン制御
	asDisalbed(true);
	// 検索処理を実行
	frmMeisai.submit();
	return true;
}
<%
Call csFuncChkDate()
Call csFuncDatecompare()
Call csFuncIsNumeric()
Call csFuncNumcompare()
Call csFuncChkLength()
%>
// 入力項目のチェック処理
function afCheckInputValue(){
	var apIdx;
	var apForm;

	// Formオブジェクトの実体をコピー
	apForm = parent.fraSearch.document.frmSearch;

	// 期間(開始年月日の妥当性チェック)
	if(csFuncChkDate(apForm.selYearFrom, apForm.selMonthFrom, apForm.selDayFrom) == false){
		apForm.selYearFrom.focus();
		return false;
	}
	// 期間(終了年月日の妥当性チェック)
	if(csFuncChkDate(apForm.selYearTo, apForm.selMonthTo, apForm.selDayTo) == false){
		apForm.selYearTo.focus();
		return false;
	}
	// 期間(FROM-To)の大小比較
	if(csFuncDatecompare(apForm.selYearFrom, apForm.selMonthFrom, apForm.selDayFrom
						, apForm.selYearTo, apForm.selMonthTo, apForm.selDayTo) == false) {
		apForm.selYearFrom.focus();
		return false;
	}

	// 支援条件の選択状態を取得
	for(apIdx = 0 ; apIdx < 4 ; apIdx++){
		if(apForm.rdoSakuseiShienJyouken[apIdx].checked == true){break;};
	}
	if(apIdx > 3){apIdx = 0;};

	// ﾒﾆｭｰ情報
	if(apIdx > 1){
		// ﾒﾆｭｰｸﾞﾙｰﾌﾟの選択状態チェック
		if(apForm.selMenuGroup.selectedIndex < 0){
			alert("メニューグループを選択してください");
			apForm.selMenuGroup.focus();
			return false;
		}
		// ﾒﾆｭｰ部門の選択状態チェック
		if(apForm.selMenuBumon.selectedIndex < 0){
			alert("メニュー部門を選択してください");
			apForm.selMenuBumon.focus();
			return false;
		}
		// ﾒﾆｭｰ分類1の選択状態チェック
		if(apForm.selMenuBunrui1.selectedIndex < 0){
			alert("メニュー分類1を選択してください");
			apForm.selMenuBunrui1.focus();
			return false;
		}
		// ﾒﾆｭｰ分類2の選択状態チェック
		if(apForm.selMenuBunrui2.selectedIndex < 0){
			alert("メニュー分類2を選択してください");
			apForm.selMenuBunrui2.focus();
			return false;
		}
		// 支援条件が【ﾚｼﾋﾟ登録食材】の場合、以降の処理を実施
		if(apForm.rdoSakuseiShienJyouken[2].checked == true){
			// ﾒﾆｭｰ分類1・2の選択状態チェック処理追加：どちらも【選択なし】の場合は警告アラートを表示させる
			if(apForm.selMenuBunrui1.selectedIndex == "0" && apForm.selMenuBunrui2.selectedIndex == "0"){
				if (confirm("ﾒﾆｭｰ分類が未選択です。データ量が多いと正しく表示されない場合があります。処理を続行しますか？")==false){
					return false;
				}
			}
		}
		
		//全角から半角へ変更(txtMenuCodeFrom)
		<% csToHankaku "parent.fraSearch.document.frmSearch.txtMenuCodeFrom" %>
		if (parent.fraSearch.document.frmSearch.txtMenuCodeFrom.value != ""){
			<% csChkMenuCd "parent.fraSearch.document.frmSearch.txtMenuCodeFrom","コード検索(From)" %>
		}
		//全角から半角へ変更(txtMenuCodeTo)
		<% csToHankaku "parent.fraSearch.document.frmSearch.txtMenuCodeTo" %>	
		if (parent.fraSearch.document.frmSearch.txtMenuCodeTo.value != ""){
			<% csChkMenuCd "parent.fraSearch.document.frmSearch.txtMenuCodeTo","コード検索(To)" %>
		}

		//大小比較チェック
		<% csStrcompare "parent.fraSearch.document.frmSearch.txtMenuCodeFrom","parent.fraSearch.document.frmSearch.txtMenuCodeTo" %>

		// ﾒﾆｭｰ名称の入力値チェック
		// 桁数チェック
		if(csFuncChkLength(apForm.txtMenuMeisyo, 50) == false){
			return false;
		}
	}

	// 実績情報:部門の選択状態チェック
	if(apForm.selBumon.selectedIndex < 0){
		alert("部門を選択してください");
		apForm.selBumon.focus();
		return false;
	}
	// 実績情報:仕入先の選択状態チェック
	if(apForm.selShiiresaki.selectedIndex < 0){
		alert("仕入先を選択してください");
		apForm.selShiiresaki.focus();
		return false;
	}
	// 食材情報:食材大分類の選択状態チェック
	if(apForm.selSyokuzaiDaibunrui.selectedIndex < 0){
		alert("食材大分類を選択してください");
		apForm.selSyokuzaiDaibunrui.focus();
		return false;
	}
	// 食材情報:食材中分類の選択状態チェック
	if(apForm.selSyokuzaiTyubunrui.selectedIndex < 0){
		alert("食材中分類を選択してください");
		apForm.selSyokuzaiTyubunrui.focus();
		return false;
	}
	// 発注分類選択状態チェック
	if(apForm.selHattyuBunrui.options[apForm.selHattyuBunrui.selectedIndex].text == "") {
		alert("発注分類が選択されていません");
		apForm.selHattyuBunrui.focus();
		return false;
	}

	return true;
}
// 明細Formに値を設定
function afSetMeisaiValue(apShienJyouken, apKensakuJyouken) {
	var apForm;
	var apIdx;
	var apTemp;

	// 検索条件指定画面Formオブジェクトをコピー
	apForm = parent.fraSearch.document.frmSearch;

	// 支援条件
	frmMeisai.hidShienJyouken.value = apShienJyouken;
	// 期間From
	frmMeisai.hidKikanFrom.value = apForm.selYearFrom.value + '/' + apForm.selMonthFrom.value + '/' + apForm.selDayFrom.value;
	// 期間To
	frmMeisai.hidKikanTo.value = apForm.selYearTo.value + '/' + apForm.selMonthTo.value + '/' + apForm.selDayTo.value;
	if(apShienJyouken > 1) {
		// ﾒﾆｭｰ区分
		frmMeisai.hidMenuKubun.value = apForm.hidMenuKubun.value;
		// ﾒﾆｭｰｸﾞﾙｰﾌﾟ
		apTemp = '';
		for(apIdx = 0 ; apIdx < apForm.selMenuGroup.length ; apIdx++) {
			if(apForm.selMenuGroup.options[apIdx].selected == true) {
				if(apTemp != '') {apTemp += ',';};
				apTemp += apForm.selMenuGroup.options[apIdx].value;
			}
		}
		frmMeisai.hidMenuGroup.value = apTemp;
		// ﾒﾆｭｰ部門
		apTemp = '';
		for(apIdx = 0 ; apIdx < apForm.selMenuBumon.length ; apIdx++) {
			if(apForm.selMenuBumon.options[apIdx].selected == true) {
				if(apTemp != ''){apTemp += ',';};
				apTemp += apForm.selMenuBumon.options[apIdx].value;
			}
		}
		frmMeisai.hidMenuBumon.value = apTemp;
		// ﾒﾆｭｰ分類1
		apTemp = '';
		for(apIdx = 0 ; apIdx < apForm.selMenuBunrui1.length ; apIdx++) {
			if(apForm.selMenuBunrui1.options[apIdx].selected == true) {
				if(apTemp != ''){apTemp += ',';};
				apTemp += apForm.selMenuBunrui1.options[apIdx].value;
			}
		}
		frmMeisai.hidMenuBunrui1.value = apTemp;
		// ﾒﾆｭｰ分類2
		apTemp = '';
		for(apIdx = 0 ; apIdx < apForm.selMenuBunrui2.length ; apIdx++) {
			if(apForm.selMenuBunrui2.options[apIdx].selected == true) {
				if(apTemp != ''){apTemp += ',';};
				apTemp += apForm.selMenuBunrui2.options[apIdx].value;
			}
		}
		frmMeisai.hidMenuBunrui2.value = apTemp;
		// ﾒﾆｭｰｺｰﾄﾞFrom
//		if(apForm.txtMenuCodeFrom.value == '') {
//			apTemp = '0';
//		} else {
			apTemp = apForm.txtMenuCodeFrom.value;
//		}
		frmMeisai.hidMenuCdFrom.value = apTemp;
		// ﾒﾆｭｰｺｰﾄﾞTo
//		if(apForm.txtMenuCodeTo.value == '') {
//			apTemp = '99999999';
//		} else {
			apTemp = apForm.txtMenuCodeTo.value;
//		}
		frmMeisai.hidMenuCdTo.value = apTemp;
		// ﾒﾆｭｰ名称
		frmMeisai.hidMenuNm.value = apForm.txtMenuMeisyo.value;
	} else {
		frmMeisai.hidMenuKubun.value = '';
		frmMeisai.hidMenuGroup.value = '';
		frmMeisai.hidMenuBumon.value = '';
		frmMeisai.hidMenuBunrui1.value = '';
		frmMeisai.hidMenuBunrui2.value = '';
		frmMeisai.hidMenuCdFrom.value = '';
		frmMeisai.hidMenuCdTo.value = '';
		frmMeisai.hidMenuNm.value = '';
	}
	// 部門
	apTemp = ''
	for(apIdx = 0 ; apIdx < apForm.selBumon.length ; apIdx++) {
		if(apForm.selBumon.options[apIdx].selected == true) {
			if(apTemp != '') {apTemp += ',';};
			apTemp += apForm.selBumon.options[apIdx].value;
		}
	}
	frmMeisai.hidBumon.value = apTemp;
	// 仕入先
	apTemp = '';
	for(apIdx = 0 ; apIdx < apForm.selShiiresaki.length ; apIdx++) {
		if(apForm.selShiiresaki.options[apIdx].selected == true) {
			if(apTemp != '') {apTemp += ',';};
			apTemp += apForm.selShiiresaki.options[apIdx].value;
		}
	}
	frmMeisai.hidShiiresaki.value = apTemp;
	// 食材大分類
	apTemp = '';
	for(apIdx = 0 ; apIdx < apForm.selSyokuzaiDaibunrui.length ; apIdx++) {
		if(apForm.selSyokuzaiDaibunrui.options[apIdx].selected == true) {
			if(apTemp != '') {apTemp += ',';};
			apTemp += apForm.selSyokuzaiDaibunrui.options[apIdx].value;
		}
	}
	frmMeisai.hidSyokuzaiDaibunrui.value = apTemp;
	// 食材中分類
	apTemp = '';
	for(apIdx = 0 ; apIdx < apForm.selSyokuzaiTyubunrui.length ; apIdx++) {
		if(apForm.selSyokuzaiTyubunrui.options[apIdx].selected == true) {
			if(apTemp != '') {apTemp += ',';};
			apTemp += apForm.selSyokuzaiTyubunrui.options[apIdx].value;
		}
	}
	frmMeisai.hidSyokuzaiTyubunrui.value = apTemp;
	// 検索条件
	frmMeisai.hidKensakuJyouken.value = apKensakuJyouken;
	// 表示件数
	frmMeisai.selHyoujiKensu.value = apForm.selHyoujiKensu.value;
	// 業態CD or 店舗CD
	frmMeisai.hidKeyCd.value = apForm.selGyotaiTenpo.options[apForm.selGyotaiTenpo.selectedIndex].value;
	// 発注分類CD
	frmMeisai.hidHattyuBunruiCd.value = apForm.selHattyuBunrui.options[apForm.selHattyuBunrui.selectedIndex].value;

	return true;
}
// OB反映
function afReflectOB() {
	// ポップアップ画面が開いていたら閉じる
	asWindowChk();

	parent.fraMeisai.document.frmMeisai.hidKensakuHoukou.value = 1;
	parent.fraMeisai.document.frmMeisai.hidRcdNum.value = parent.fraMeisai.document.frmMeisai.selHyoujiKensu.value * (parent.fraMeisai.document.frmMeisai.selPage.selectedIndex - 1);
	parent.fraMeisai.document.frmMeisai.hidScreenPhase.value = 3;
	parent.fraMeisai.document.frmMeisai.submit();
	return true;
}
function afAskEnd()
{
	// ポップアップ画面が開いていたら閉じる
	asWindowChk();

	//プログラム終了確認
	<% csAskEnd "オーダブック作成支援" %>
	return true;
}
-->
</script>
<%
	Call csSetCookie
	Call csGetCookie
%>
</head>

<!-- <body onload="afInitialize()"> -->
<body onload="asGetCookie();">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--検索実行ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="./images/kensakujikkou.gif" name="imgKensakuimg" alt="検索実行"
			 onclick="afKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	<!-- OB印刷 -->
	<tr>
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afPrintOBImg1()" onMouseOut="afPrintOBImg2()">
				<img src="./images/obprint_disable.gif" disabled name="imgPrintOB" alt="OB印刷" onclick="afPrintOB();"
					border="0" width="90px" height="18px"></a></td></tr>
	<!-- OB反映 -->
	<tr>
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afReflectOBImg1()" onMouseOut="afReflectOBImg2()">
				<img src="./images/obhanei_disable.gif" disabled name="imgReflectOB" alt="OB反映" onclick="afReflectOB();"
					border="0" width="90px" height="18px"></a></td></tr>
	<tr>
		<!--メニューに戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenuimg" alt="メニューに戻る"
			 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td></tr>
	<tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTopimg" alt="topに戻る"  
			 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a></td></tr>
	</table>
	<!--fraList初期ロードの処理-->
	<form action="./search.asp" method="POST" name="frmSearch" target="fraSearch" onsubmit="return false">
		<input type="hidden" name="rdoSakuseiShienJyouken">
		<input type="hidden" name="hidMenuKubun">
		<input type="hidden" name="rdoKensakuJyoken">
		<input type="hidden" name="selHyoujiKensu">
		<input type="hidden" name="hidPhase">
	</form>
	<!-- fraMeisai用 -->
	<form action="./meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidScreenPhase" value="1">
		<input type="hidden" name="hidSakuseiJikan">
		<input type="hidden" name="hidShienJyouken">
		<input type="hidden" name="hidKikanFrom">
		<input type="hidden" name="hidKikanTo">
		<input type="hidden" name="hidMenuKubun">
		<input type="hidden" name="hidMenuGroup">
		<input type="hidden" name="hidMenuBumon">
		<input type="hidden" name="hidMenuBunrui1">
		<input type="hidden" name="hidMenuBunrui2">
		<input type="hidden" name="hidMenuCdFrom">
		<input type="hidden" name="hidMenuCdTo">
		<input type="hidden" name="hidMenuNm">
		<input type="hidden" name="hidBumon">
		<input type="hidden" name="hidShiiresaki">
		<input type="hidden" name="hidSyokuzaiDaibunrui">
		<input type="hidden" name="hidSyokuzaiTyubunrui">
		<input type="hidden" name="hidKensakuJyouken">
		<input type="hidden" name="hidKeyCd">		<!-- 業態CD or 店舗CD -->
		<input type="hidden" name="hidHattyuBunruiCd">
		<input type="hidden" name="selHyoujiKensu">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNum">
	</form>
	<form name="frmPopPrint" method="post" action="poplist.asp" target="PopPrint">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidScreenPhase">
		<input type="hidden" name="hidSakuseiJikan" value="<%=Request("hidSakuseiJikan")%>">
		<input type="hidden" name="hidKensakuJyouken" value="<%=Request("hidKensakuJyouken")%>">
		<input type="hidden" name="hidKeyCd" value="<%=Request("hidKeyCd")%>">
		<input type="hidden" name="hidHattyuBunruiCd" value="<%=Request("hidHattyuBunruiCd")%>">
	</form>
	<!--メニュー画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ログインID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>

