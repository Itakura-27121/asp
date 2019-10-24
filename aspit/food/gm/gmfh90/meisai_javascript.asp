<%
'************************************************************************
'*	ファイル名		: meisai_javascript.asp
'*	版数			: 001
'*	機能概要		: 明細画面関連のjavaScript定義
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Sub as_asjOnloadMeisai()
'/************************************************************************
'*	関数名		: function asjOnloadMeisai()
'*	版数		: 001
'*	機能概要	: Onload処理（明細画面）
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
	If agstrShowMessage = "" Then
		'明細画面
%>
function asjOnloadMeisai() {
var xIdx;
	_fraCommand.asjEnableImage(_fraCommand.document.getElementById("imgKensaku"));
	_fraCommand.asjEnableImage(_fraCommand.document.getElementById("imgKoushin"));
	
	for (xIdx = 0; xIdx < frmMeisai.hidRowCount.value ;xIdx++) {
		asjSetWeekdayNameZakikoKikanFrom(xIdx);
		asjSetWeekdayNameZakikoKikanTo(xIdx);
	}
	frmMeisai.hidUpdateWork.value = false;
}
<%
	Else
		'メッセージ画面
%>
function asjOnloadMeisai() {
	_fraCommand.asjEnableImage(_fraCommand.document.getElementById("imgKensaku"));
	_fraCommand.asjDisableImage(_fraCommand.document.getElementById("imgKoushin"));
}
<%
	End if
End Sub
%>

<%
Sub as_asjResetMeisai()
'/************************************************************************
'*	関数名		: function asjResetMeisai()
'*	版数		: 001
'*	機能概要	: 入力リセット処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjResetMeisai() {
var xIdx;
	frmMeisai.reset();
	
	for (xIdx = 0; xIdx < frmMeisai.hidRowCount.value ;xIdx++) {
		asjSetWeekdayNameZakikoKikanFrom(xIdx);
		asjSetWeekdayNameZakikoKikanTo(xIdx);
		asjChangeZaikoKanriTani(xIdx, $("#selZaikoKanriTani_" + xIdx).val());
	}
	frmMeisai.hidUpdateWork.value = false;
}
<%
End Sub
%>

<%
Sub as_asjSetUpdateWork()
'/************************************************************************
'*	関数名		: function asjSetUpdateWork()
'*	版数		: 001
'*	機能概要	: 編集フラグ設定処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetUpdateWork() {
	frmMeisai.hidUpdateWork.value = true;
}
<%
End Sub
%>

<%
Sub as_asjChangeZaikoKanriTani()
'/************************************************************************
'*	関数名		: function asjChangeZaikoKanriTani()
'*	版数		: 001
'*	機能概要	: 在庫管理単位変更処理
'*	引数		: xRow：行番号
'*				: xValue：在庫管理単位(0:発注単位,1:単価単位)
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjChangeZaikoKanriTani(xRow, xValue) {
	switch (Number(xValue)) {
	case 0:
		$("#lblHacchuTani_" + xRow).toggle(true);
		$("#lblTankaTani_" + xRow).toggle(false);
		break;
	case 1:
		$("#lblHacchuTani_" + xRow).toggle(false);
		$("#lblTankaTani_" + xRow).toggle(true);
		break;
	}
	asjSetUpdateWork();
}
<%
End Sub
%>

<%
Sub as_asjSetWeekdayNameZakikoKikanFrom()
'/************************************************************************
'*	関数名		: function asjSetWeekdayNameZakikoKikanFrom()
'*	版数		: 001
'*	機能概要	: 曜日設定処理（在庫期間From）
'*	引数		: xRow：行番号
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetWeekdayNameZakikoKikanFrom(xRow) {
//曜日設定廃止
// 	if (xRow == null || xRow == undefined) {
//		xRow = currentRow;
//	}
//	var xYear  = document.getElementById("txtZakikoKikanFromYear_" + xRow).value;
//	var xMonth = document.getElementById("selZakikoKikanFromMonth_" + xRow).value;
//	var xDate  = document.getElementById("selZakikoKikanFromDay_" + xRow).value;
//	cfSetCalenderDayName(xYear, xMonth, xDate, "lblZakikoKikanFromWeekday_" + xRow);
	//編集フラグ設定
	asjSetUpdateWork();
}
<%
End Sub
%>

<%
Sub as_asjSetWeekdayNameZakikoKikanTo()
'/************************************************************************
'*	関数名		: function asjSetWeekdayNameZakikoKikanTo()
'*	版数		: 001
'*	機能概要	: 曜日設定処理（在庫期間To）
'*	引数		: xRow：行番号
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetWeekdayNameZakikoKikanTo(xRow) {
//曜日設定廃止
// 	if (xRow == null || xRow == undefined) {
//		xRow = currentRow;
//	}
//	var xYear  = document.getElementById("txtZakikoKikanToYear_" + xRow).value;
//	var xMonth = document.getElementById("selZakikoKikanToMonth_" + xRow).value;
//	var xDate  = document.getElementById("selZakikoKikanToDay_" + xRow).value;
//	cfSetCalenderDayName(xYear, xMonth, xDate, "lblZakikoKikanToWeekday_" + xRow);
	//編集フラグ設定
	asjSetUpdateWork();
}
<%
End Sub
%>

<%
Sub as_asjSetCalenderZakikoKikanFrom()
'/************************************************************************
'*	関数名		: function asjSetCalenderZakikoKikanFrom()
'*	版数		: 001
'*	機能概要	: カレンダーボタン押下処理（在庫期間From）
'*	引数		: xRow：行番号
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetCalenderZakikoKikanFrom(xRow) {
	var vSelYear  = "txtZakikoKikanFromYear_" + xRow;
	var vSelMonth = "selZakikoKikanFromMonth_" + xRow;
	var vSelDate  = "selZakikoKikanFromDay_" + xRow;
	var vTitle = "在庫管理期間(From)";
	var vDefaultDate = null;
	var vCallBackFnc = asjSetWeekdayNameZakikoKikanFrom;
	var vStartDate = null;
	var vEndDate = null;
	var vTop = (xRow * 28) + "px";
	var vLeft = "520px";
	currentRow = xRow;
	csSetCalender(vSelYear, vSelMonth, vSelDate, vTitle, vDefaultDate, vCallBackFnc, vStartDate, vEndDate, vTop, vLeft);
}
<%
End Sub
%>

<%
Sub as_asjSetCalenderZakikoKikanTo()
'/************************************************************************
'*	関数名		: function asjSetCalenderZakikoKikanFrom()
'*	版数		: 001
'*	機能概要	: カレンダーボタン押下処理（在庫期間To）
'*	引数		: xRow：行番号
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetCalenderZakikoKikanTo(xRow) {
	var vSelYear  = "txtZakikoKikanToYear_" + xRow;
	var vSelMonth = "selZakikoKikanToMonth_" + xRow;
	var vSelDate  = "selZakikoKikanToDay_" + xRow;
	var vTitle = "在庫管理期間(To)";
	var vDefaultDate = null;
	var vCallBackFnc = asjSetWeekdayNameZakikoKikanTo;
	var vStartDate = null;
	var vEndDate = null;
	var vTop = (xRow * 28) + "px";
	var vLeft = "720px";
	currentRow = xRow;
	csSetCalender(vSelYear, vSelMonth, vSelDate, vTitle, vDefaultDate, vCallBackFnc, vStartDate, vEndDate, vTop, vLeft);
}
<%
End Sub
%>

<%
Sub as_asjMovePrevPage()
'/************************************************************************
'*	関数名		: function asjMovePrevPage()
'*	版数		: 001
'*	機能概要	: ページ遷移処理（前のデータ）
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjMovePrevPage() {
	if (asjCheckInput()){
		frmMeisai.hidPageHoukou.value = 2;
		frmMeisai.submit();
	}
}
<%
End Sub
%>

<%
Sub as_asjMoveNextPage()
'/************************************************************************
'*	関数名		: function asjMoveNextPage()
'*	版数		: 001
'*	機能概要	: ページ遷移処理（次のデータ）
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjMoveNextPage() {
	if (asjCheckInput()){
		frmMeisai.hidPageHoukou.value = 1;
		frmMeisai.submit();
	}
}
<%
End Sub
%>

<%
Sub as_asjMovePage()
'/************************************************************************
'*	関数名		: function asjMovePage()
'*	版数		: 001
'*	機能概要	: ページ遷移処理（指定ページ）
'*	引数		: xPage：ページ番号
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjMovePage(xPage) {
	if (asjCheckInput()) {
		frmMeisai.hidPageHoukou.value = 1;
		frmMeisai.hidRcdNumber.value = frmMeisai.selKensu.value * (xPage - 2);
		frmMeisai.submit();
	}
}
<%
End Sub
%>

<%
Sub as_asjCheckInput()
'/************************************************************************
'*	関数名		: function asjCheckInput()
'*	版数		: 001
'*	機能概要	: 入力チェック処理
'*	引数		: 無し
'*	戻り値		: true:チェックOK、false:チェックNG
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*	更新履歴	: 2011/09/15 Rev 11.9.15 賞味期限自動ｾｯﾄﾁｪｯｸ追加 by 酒匂
'************************************************************************/
%>
function asjCheckInput() {
var xTxtBox
var xTxtBox2
var xIdx;
	for (xIdx = 0; xIdx < frmMeisai.hidRowCount.value; xIdx++) {
		xTxtBox = document.getElementById("txtKeikokuSu_" + xIdx);
		if (xTxtBox == undefined) {
			continue;
		}
		// 数値チェック&桁数チェック(警告数)
		if (!csFuncIsNumeric2(xTxtBox, 6, 0)) {
			return false;
		}
		// マイナスチェック(警告数)
		if (xTxtBox.value < 0) {
			alert("マイナスの数値を入力しています");
			if(xTxtBox.disabled == false){
				xTxtBox.focus();
			}
			return false;
		}
		
		xTxtBox = document.getElementById("txtSyomikigenNissu_" + xIdx);
		// 数値チェック&桁数チェック(賞味期限(日))
		if (!csFuncIsNumeric2(xTxtBox, 4, 0)) {
			return false;
		}
		// マイナスチェック(賞味期限(日))
		if (xTxtBox.value < 0) {
			alert("マイナスの数値を入力しています");
			if(xTxtBox.disabled == false){
				xTxtBox.focus();
			}
			return false;
		}
		// 賞味期限=0 で自動セットにチェックONは付加とする　Rev 11.9.15
		xTxtBox2 = document.getElementById("chkSyomikigenFlag_" + xIdx);
		//alert(xTxtBox2.value);
		if ((xTxtBox.value == 0) && (xTxtBox2.checked == true)) {
			alert("賞味期限が0日の場合、賞味期限の自動セット設定は行えません");
			if(xTxtBox.disabled == false){
				xTxtBox.focus();
			}
			return false;		
		}
		
		xTxtBox = document.getElementById("txtSyukkaKanouNissu_" + xIdx);
		// 数値チェック&桁数チェック(出荷可能期限(日))
		if (!csFuncIsNumeric2(xTxtBox, 4, 0)) {
			return false;
		}
		// マイナスチェック(出荷可能期限(日))
		if (xTxtBox.value < 0) {
			alert("マイナスの数値を入力しています");
			if(xTxtBox.disabled == false){
				xTxtBox.focus();
			}
			return false;
		}
		
		// 日付チェック(在庫管理期間)
		xFromYear = document.getElementById("txtZakikoKikanFromYear_" + xIdx);
		xFromMonth = document.getElementById("selZakikoKikanFromMonth_" + xIdx);
		xFromDay = document.getElementById("selZakikoKikanFromDay_" + xIdx);
		xToYear = document.getElementById("txtZakikoKikanToYear_" + xIdx);
		xToMonth = document.getElementById("selZakikoKikanToMonth_" + xIdx);
		xToDay = document.getElementById("selZakikoKikanToDay_" + xIdx);
		if (xFromYear.value == "" && xFromMonth.value == 0 && xFromDay.value == 0) {
			// 全部未入力はOK(From)
		} else {
			if (xFromYear.value == "" || isNaN(xFromYear.value) || xFromYear.value < 1000) {
				alert("日付の設定が誤っています");
				xFromYear.focus();
				return false;
			}
			if (xFromMonth.value == 0) {
				alert("日付の設定が誤っています");
				xFromMonth.focus();
				return false;
			}
			if (xFromDay.value == 0) {
				alert("日付の設定が誤っています");
				xFromDay.focus();
				return false;
			}
			if (!csFuncChkDate(xFromYear, xFromMonth, xFromDay)) {
				xFromYear.focus();
				return false;
			}
		}
		if (xToYear.value == "" && xToMonth.value == 0 && xToDay.value == 0) {
			// 全部未入力はOK(To)
		} else {
			if (xToYear.value == "" || isNaN(xToYear.value) || xToYear.value < 1000) {
				alert("日付の設定が誤っています");
				xToYear.focus();
				return false;
			}
			if (xToMonth.value == 0) {
				alert("日付の設定が誤っています");
				xToMonth.focus();
				return false;
			}
			if (xToDay.value == 0) {
				alert("日付の設定が誤っています");
				xToDay.focus();
				return false;
			}
			if (!csFuncChkDate(xToYear, xToMonth, xToDay)) {
				xToYear.focus();
				return false;
			}
		}
		if (xFromYear.value != "" && xToYear.value != "") {
			// 大小比較チェック(在庫管理期間)
			if (!csFuncDatecompare(xFromYear, xFromMonth, xFromDay, xToYear, xToMonth, xToDay)) {
				 return false;
			}
		}
	}
	return true;
}
<%
End Sub
%>
