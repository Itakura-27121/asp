<%
'************************************************************************
'*	ファイル名		: kensaku_javascript.asp
'*	版数			: 001
'*	機能概要		: 検索画面のjavaScript定義
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************

Sub as_asjOnloadKensaku()
'/************************************************************************
'*	関数名		: function asjOnloadKensaku()
'*	版数		: 001
'*	機能概要	: 検索画面のOnload処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjOnloadKensaku() {
	asjInitializeKensaku();
}
<%
End Sub

Sub as_asjResetKensaku()
'/************************************************************************
'*	関数名		: function asjResetKensaku()
'*	版数		: 001
'*	機能概要	: 検索画面のリセットボタン押下処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjResetKensaku() {
	frmKensaku.reset();
	asjInitializeKensaku();
}
<%
End Sub

Sub as_asjInitializeKensaku()
'/************************************************************************
'*	関数名		: function asjInitializeKensaku()
'*	版数		: 001
'*	機能概要	: 検索画面の初期化処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjInitializeKensaku() {
	asjLoadCookieData();
	asjSetWeekdayName();
<%	If Not(afIsKigyoLogin()) Then %>
	csChgSecondListValue(frmKensaku.selDaibunrui, frmKensaku.selKigyo.selectedIndex, null, true, true, valDaibunrui, txtDaibunrui, cntDaibunrui, null);
	asjOnChangeControlTani();
<%	End If %>
}
<%
End Sub

Sub as_asjLoadCookieData()
'/************************************************************************
'*	関数名		: function asjLoadCookieData()
'*	版数		: 001
'*	機能概要	: クッキーから値を取得して画面に設定する処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjLoadCookieData() {
	// 表示件数
	var xintKensu = csGetCookie("DefaultKensu");
	if (xintKensu == "") {
		xintKensu = 15;
	}
	for (var xIdx = 0; xIdx < frmKensaku.selKensu.length; xIdx++) {
		if (frmKensaku.selKensu[xIdx].value == xintKensu) {
			frmKensaku.selKensu[xIdx].selected = true;
		} else {
			frmKensaku.selKensu[xIdx].selected = false;
		}
	}
	
	// 管理単位
	if (frmKensaku.rdoControlTani) {
		var xintControlTani = csGetCookie("DefaultControlTani");
		if (xintControlTani == "") {
			xintControlTani = 1;
		}
		for (var xIdx = 0; xIdx < frmKensaku.rdoControlTani.length; xIdx++) {
			frmKensaku.rdoControlTani[xIdx].checked = (frmKensaku.rdoControlTani[xIdx].value == xintControlTani);
		}
	}
	
	// 在庫管理対象
	var xintZaikoKanriTaisho = csGetCookie("DefaultZaikoKanriTaisho");
	if (xintZaikoKanriTaisho == "") {
		xintZaikoKanriTaisho = 0;
	}
	for (var xIdx = 0; xIdx < frmKensaku.rdoZaikoKanriTaisho.length; xIdx++) {
		frmKensaku.rdoZaikoKanriTaisho[xIdx].checked = (frmKensaku.rdoZaikoKanriTaisho[xIdx].value == xintZaikoKanriTaisho);
	}
	
	// 警告数
	var xintKeikokuNum = csGetCookie("DefaultKeikokuNum");
	if (xintKeikokuNum == "") {
		xintKeikokuNum = 0;
	}
	for (var xIdx = 0; xIdx < frmKensaku.rdoKeikokuNum.length; xIdx++) {
		frmKensaku.rdoKeikokuNum[xIdx].checked = (frmKensaku.rdoKeikokuNum[xIdx].value == xintKeikokuNum);
	}
}
<%
End Sub

Sub as_asjSaveCookieData()
'/************************************************************************
'*	関数名		: function asjSaveCookieData()
'*	版数		: 001
'*	機能概要	: 画面の値をクッキーに保存する処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSaveCookieData() {
	// 表示件数
	var xintKensu = frmKensaku.selKensu[frmKensaku.selKensu.selectedIndex].value;
	csSetCookie("DefaultKensu", xintKensu);
	
	// 管理単位
	if (frmKensaku.rdoControlTani) {
		for (var xIdx = 0; xIdx < frmKensaku.rdoControlTani.length; xIdx++) {
			if (frmKensaku.rdoControlTani[xIdx].checked) {
				var xintControlTani = frmKensaku.rdoControlTani[xIdx].value
				csSetCookie("DefaultControlTani", xintControlTani);
			}
		}
	}
	
	// 在庫管理対象
	for (var xIdx = 0; xIdx < frmKensaku.rdoZaikoKanriTaisho.length; xIdx++) {
		if (frmKensaku.rdoZaikoKanriTaisho[xIdx].checked) {
			var xintZaikoKanriTaisho = frmKensaku.rdoZaikoKanriTaisho[xIdx].value
			csSetCookie("DefaultZaikoKanriTaisho", xintZaikoKanriTaisho);
		}
	}
	
	// 警告数
	for (var xIdx = 0; xIdx < frmKensaku.rdoKeikokuNum.length; xIdx++) {
		if (frmKensaku.rdoKeikokuNum[xIdx].checked) {
			var xintKeikokuNum = frmKensaku.rdoKeikokuNum[xIdx].value
			csSetCookie("DefaultKeikokuNum", xintKeikokuNum);
		}
	}
}
<%
End Sub

Sub as_asjSetWeekdayName()
'/************************************************************************
'*	関数名		: function asjSetWeekdayName()
'*	版数		: 001
'*	機能概要	: 曜日設定処理（最終更新日）
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetWeekdayName() {
	var xYear  = frmKensaku.selUpdateYear.value;
	var xMonth = frmKensaku.selUpdateMonth.value;
	var xDate  = frmKensaku.selUpdateDay.value;
	cfSetCalenderDayName(xYear, xMonth, xDate, "lblUpdateWeekday");
}
<%
End Sub

Sub as_asjOnChangeControlTani()
'/************************************************************************
'*	関数名		: function asjOnChangeControlTani()
'*	版数		: 001
'*	機能概要	: 管理単位変更処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjOnChangeControlTani() {
<%	If Not(afIsKigyoLogin()) Then %>
	if (document.getElementById("rdoControlTani_2").checked) {
		frmKensaku.selKigyo.disabled = true;
		frmKensaku.selKigyo.selectedIndex = 0;
		frmKensaku.selDaibunrui.disabled = true;
		frmKensaku.selDaibunrui.selectedIndex = 0;
		csChgSecondListValue(frmKensaku.selDaibunrui, frmKensaku.selKigyo.selectedIndex, null, true, true, valDaibunrui, txtDaibunrui, cntDaibunrui, null)
	} else {
		frmKensaku.selKigyo.disabled = false;
		frmKensaku.selDaibunrui.disabled = false;
	}
<%	End If %>
}
<%
End Sub

Sub as_asjSetCalender()
'/************************************************************************
'*	関数名		: function asjSetCalender()
'*	版数		: 001
'*	機能概要	: カレンダーボタン押下処理（最終更新日）
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjSetCalender() {
	var vSelYear  = "selUpdateYear";
	var vSelMonth = "selUpdateMonth";
	var vSelDate  = "selUpdateDay";
	var vTitle = "最終更新日";
	var vDefaultDate = null;
	var vCallBackFnc = asjSetWeekdayName;
	var vStartDate = <% = Year(Now) - 2 %>;
	var vEndDate = <% = Year(Now) %>;
	var vTop = "10px";
	var vLeft = "10px";
	csSetCalender(vSelYear, vSelMonth, vSelDate, vTitle, vDefaultDate, vCallBackFnc, vStartDate, vEndDate, vTop, vLeft);
}
<%
End Sub

Sub as_asjClearDate()
'/************************************************************************
'*	関数名		: function asjClearDate()
'*	版数		: 001
'*	機能概要	: 日付のクリア
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjClearDate() {
	frmKensaku.selUpdateYear.value = "";
	frmKensaku.selUpdateMonth.value = 0;
	frmKensaku.selUpdateDay.value = 0;
	asjSetWeekdayName();
}
<%
End Sub
%>
