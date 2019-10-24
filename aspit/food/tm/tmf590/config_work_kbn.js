/*************************************************************************
 *	ファイル名		: config_work_kbn.js
 *	版数			: 001
 *	機能概要		: 勤務区分設定画面のJavaScript関数定義
 *	備考			: 
 *	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
 *					: Rev 15.6.8   No.15_019 従業員マスタ(応援交通費) 更新前確認メッセージを追加 by 吉村
 ************************************************************************/

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
	
	// 削除ボタン押下時処理(削除ボタンは隠してあるが機能残しておく)
	$("#imgDelete").click(function(){
		asjDelete();
	});
})

/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
	// Byteチェック(勤務区分名称7)
	if (!csFuncChkLength(frmMain.txtWorkKbnNm_7, 20)) {
		return;
	}
	// Sqlチェック(勤務区分名称7)
	csFuncChkSQL(frmMain.txtWorkKbnNm_7)
	
	// Byteチェック(勤務区分名称8)
	if (!csFuncChkLength(frmMain.txtWorkKbnNm_8, 20)) {
		return;
	}
	// Sqlチェック(勤務区分名称8)
	csFuncChkSQL(frmMain.txtWorkKbnNm_8)
	
	// Byteチェック(勤務区分名称9)
	if (!csFuncChkLength(frmMain.txtWorkKbnNm_9, 20)) {
		return;
	}
	// Sqlチェック(勤務区分名称9)
	csFuncChkSQL(frmMain.txtWorkKbnNm_9)
	
	// 更新前確認
	if (!confirm(MSG_COMF003)) {
		return;
	}
	
	frmMain.hidUpdate.value = true;
	frmMain.submit();
	return true;
}

/**
 *機能概要：設定値をクリアして更新処理呼び出し
 */
function asjDelete() {
	frmMain.txtWorkKbnNm_7.value = "";
	frmMain.txtWorkKbnNm_8.value = "";
	frmMain.txtWorkKbnNm_9.value = "";
	asjUpdate();
	return true;
}
