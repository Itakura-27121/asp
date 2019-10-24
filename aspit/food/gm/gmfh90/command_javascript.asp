<%
'************************************************************************
'*	ファイル名		: command_javascript.asp
'*	版数			: 001
'*	機能概要		: コマンド画面のjavaScript定義
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Sub as_asjAskEnd()
'/************************************************************************
'*	関数名		: function asjAskEnd()
'*	版数		: 001
'*	機能概要	: プログラム終了確認
'*	引数		: 無し
'*	戻り値		: ユーザ応答でtrue/falseを返却
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjAskEnd() {
	<% csAskEnd "食材在庫情報管理マスタ" %>
	return true;
}
<%
End Sub
%>

<%
Sub as_asjOnclick_Kensaku()
'/************************************************************************
'*	関数名		: function asjOnclick_Kensaku()
'*	版数		: 001
'*	機能概要	: 検索ボタン押下時の処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjOnclick_Kensaku() {
	if (imageDisabled[imgKensaku.id]) {
		// 検索不可
		return;
	}
	// 日付チェック(食材更新登録日)
	xYear = _fraKensaku.frmKensaku.selUpdateYear;
	xMonth = _fraKensaku.frmKensaku.selUpdateMonth;
	xDay = _fraKensaku.frmKensaku.selUpdateDay;
	if (xYear.value != "" && xMonth.value != 0 && xDay.value != 0) {
		if (!csFuncChkDate(xYear, xMonth, xDay)) {
			 return;
		}
	}
	// 食材コードチェック(txtCodeFrom)
	if (!csFuncChkSyokuzaiCd(_fraKensaku.frmKensaku.txtCodeFrom, "コード(From)", true)) {
		return;
	}
	// 食材コードチェック(txtCodeTo)
	if (!csFuncChkSyokuzaiCd(_fraKensaku.frmKensaku.txtCodeTo, "コード(To)", true)) {
		return;
	}
	// 大小比較チェック(txtCodeFrom/txtCodeTo)
//	if (!csFuncNumcompare(_fraKensaku.frmKensaku.txtCodeFrom, _fraKensaku.frmKensaku.txtCodeTo)) {
//		return;
//	}
	if (_fraKensaku.frmKensaku.txtCodeFrom.value!='' && _fraKensaku.frmKensaku.txtCodeTo.value!=''){
		if (_fraKensaku.frmKensaku.txtCodeFrom.value>_fraKensaku.frmKensaku.txtCodeTo.value){
			alert("範囲指定が誤っています");
			_fraKensaku.frmKensaku.txtCodeFrom.focus();
			return false;}
	}
	
	
	// Byteチェック(食材名)
	if (!csFuncChkLength(_fraKensaku.frmKensaku.txtName, 50)) {
		return;
	}
	// Sqlチェック(食材名)
	csFuncChkSQL(_fraKensaku.frmKensaku.txtName)
	
	asjDisableImage(imgKensaku);
	asjDisableImage(imgKoushin);
	_fraKensaku.asjSaveCookieData();
	_fraKensaku.frmKensaku.submit();
}
<%
End Sub
%>

<%
Sub as_asjOnclick_Koushin()
'/************************************************************************
'*	関数名		: function asjOnclick_Koushin()
'*	版数		: 001
'*	機能概要	: 更新ボタン押下時の処理
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjOnclick_Koushin() {
	if (imageDisabled[imgKoushin.id]) {
		// 更新不可
		return;
	}
	if (!_fraMeisai.asjCheckInput()) {
		// 更新不可
		return;
	}
	if (confirm("更新しますか？")) {
		asjDisableImage(imgKensaku);
		asjDisableImage(imgKoushin);
		_fraMeisai.frmMeisai.hidUpdateMeisai.value = true;
		_fraMeisai.frmMeisai.submit();
	}
}
<%
End Sub
%>

<%
Sub as_asjChangeImage()
'/************************************************************************
'*	関数名		: function asjChangeImage()
'*	版数		: 001
'*	機能概要	: コマンド画像の変更処理
'*	引数		: imgId：コマンド画像のId
'*				: onOff：true:OnMouseOver,false:onMouseOut
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjChangeImage(imgId, onOff) {
	if (imageDisabled[imgId.id]) {
		imgId.src = disableImage[imgId.id];
	} else {
		if (onOff) {
			imgId.src = onMouseImage[imgId.id];
		} else {
			imgId.src = normalImage[imgId.id];
		}
	}
}
<%
End Sub
%>

<%
Sub as_asjEnableImage()
'/************************************************************************
'*	関数名		: function asjEnableImage()
'*	版数		: 001
'*	機能概要	: コマンドボタンの有効化処理
'*	引数		: imgId：コマンド画像のId
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjEnableImage(imgId) {
	imageDisabled[imgId.id] = false;
	imgKoushin.setAttribute("alt", normalAlt[imgId.id]);
	asjChangeImage(imgId, false);
}
<%
End Sub
%>

<%
Sub as_asjDisableImage()
'/************************************************************************
'*	関数名		: function asjDisableImage()
'*	版数		: 001
'*	機能概要	: コマンドボタンの無効化処理
'*	引数		: imgId：コマンド画像のId
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************/
%>
function asjDisableImage(imgId) {
	imageDisabled[imgId.id] = true;
	imgKoushin.setAttribute("alt", disableAlt[imgId.id]);
	asjChangeImage(imgId, false);
}
<%
End Sub
%>
