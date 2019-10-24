<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　  : meisai_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {

	//textのdisabled制御
	var jIdx;
	for (var jIdx=0; jIdx < $("#idhidMeisaiRowIdx").val(); jIdx++){
		asjOnChangeHacchuShienKbn(jIdx);
	}

})

// ==========================================
// 機能概要: 発注支援区分切替
// ==========================================
function asjOnChangeHacchuShienKbn(vid) {

	var xShienKbn = $("#idselHacchuShienKbn_" + vid).val();
	//いったん全てdisabledにしておく
	$("#idtxtHacchuTen_" + vid).attr("disabled","disabled");
	$("#idtxtHacchuTen_" + vid).addClass("txtDisabled");
	$("#idtxtTeiryosu_" + vid).attr("disabled","disabled");
	$("#idtxtTeiryosu_" + vid).addClass("txtDisabled");
	$("#idtxtTekiseiZaikoSu_" + vid).attr("disabled","disabled");
	$("#idtxtTekiseiZaikoSu_" + vid).addClass("txtDisabled");
	$("#idtxtTeiryoNissu_" + vid).attr("disabled","disabled");
	$("#idtxtTeiryoNissu_" + vid).addClass("txtDisabled");

	//disabled解除
	switch (String(xShienKbn)){
		case '1':
		//定量
			$("#idtxtTeiryosu_" + vid).removeAttr("disabled");
			$("#idtxtTeiryosu_" + vid).removeClass("txtDisabled");
			$("#idtxtTeiryoNissu_" + vid).removeAttr("disabled");
			$("#idtxtTeiryoNissu_" + vid).removeClass("txtDisabled");
			break;
		case '3':
		//適正(発注点)
			$("#idtxtHacchuTen_" + vid).removeAttr("disabled");
			$("#idtxtHacchuTen_" + vid).removeClass("txtDisabled");
			$("#idtxtTekiseiZaikoSu_" + vid).removeAttr("disabled");
			$("#idtxtTekiseiZaikoSu_" + vid).removeClass("txtDisabled");
			break;
		case '4':
		//定量(発注点)
			$("#idtxtHacchuTen_" + vid).removeAttr("disabled");
			$("#idtxtHacchuTen_" + vid).removeClass("txtDisabled");
			$("#idtxtTeiryosu_" + vid).removeAttr("disabled");
			$("#idtxtTeiryosu_" + vid).removeClass("txtDisabled");
			break;
		default:
			break;
	}
}

// ==========================================
// 機能概要: ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjselPageChange(vValue){

    // 明細画面の入力内容チェック
	if (!asjCheckInput()) {
		var jpage = parseInt($("#idhidPageIndex").val()) + 1;
		$("#selPage").val(jpage);
		return;
	}

	// Wait画像表示
	$("#Ajax_divWait").show();

	// 現ﾍﾟｰｼﾞの次(前)の値を隠し項目にセット
	frmKensaku.hidPageIndex.value = (vValue -1);
		
	// 検索実行ﾎﾞﾀﾝ押下時のシステム日付を隠し項目にセット
	frmKensaku.hidKensakuSearchTime.value = frmMeisai.hidSearchTime.value;
	
	// 更新対象データを隠し項目にセット
	asjWorkSetData();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(3, 2);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(vHoukou){
	// vHoukou:0 前へ
	// vHoukou:1 次へ
	
	var jSelIdx;

    // 明細画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}

	// Wait画像表示
	$("#Ajax_divWait").show();

	jSelIdx  = frmMeisai.hidPageIndex.value;
	
	if(vHoukou == 0) {
		jSelIdx = parseInt(jSelIdx) - 1;
	} else {
		jSelIdx = parseInt(jSelIdx) + 1;
	}

	// 現ﾍﾟｰｼﾞの次(前)の値を隠し項目にセット
	frmKensaku.hidPageIndex.value = jSelIdx;
	
	// 検索実行ﾎﾞﾀﾝ押下時のシステム日付を隠し項目にセット
	frmKensaku.hidKensakuSearchTime.value = frmMeisai.hidSearchTime.value;
	
	// 更新対象データを隠し項目にセット
	asjWorkSetData();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(3, 2);
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(vFlg)
{
	asjSetImgKensakuDisplay(vFlg);  // 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(vFlg);		// 複写登録ﾎﾞﾀﾝ
	asjSetImgUpdateDisplay(vFlg);   // 更新ﾎﾞﾀﾝ
}

// ==========================================
// 機能概要: コマンドボタン押下
//			（更新）
// ==========================================
function asjUpdate() {
    
	//コマンドボタン非表示
	asjAllCommandButtonDispChange(0);

    // 明細画面の入力内容チェック
	if (!asjCheckInput()) {
		//コマンドボタン表示
		asjAllCommandButtonDispChange(1);
		return;
	}
	
	// 確認メッセージ
	if (!confirm(MSG_COMF003)) {
		//コマンドボタン表示
		asjAllCommandButtonDispChange(1);
		return;
	}
	
	// 検索実行ﾎﾞﾀﾝ押下時のシステム日付を隠し項目にセット
	frmKensaku.hidKensakuSearchTime.value = frmMeisai.hidSearchTime.value;
	
	// 更新対象データをセット
	asjWorkSetData();

	// 更新処理呼び出し
	frmMeisai.hidPhase.value = 1;
	frmMeisai.submit();
	return true;
	
}

// ==========================================
// 機能概要: ワークテーブル更新対象データ抽出
// ==========================================
function asjWorkSetData() {

	var jCnt = 0;
	var jMax;
			
	if ($("#idhidMeisaiRowIdx").val() < $("#idhidHyojiKensu").val()){
		jMax = $("#idhidMeisaiRowIdx").val();
	} else {
		jMax = $("#idhidHyojiKensu").val();
	}
	
	var jCnt = 0;
	for (var jIdx=0; jIdx < jMax; jIdx++){

		//各textbosがdisabledのときは0をセットする
		if ( $("#idtxtHacchuTen_"      + jIdx).is(":disabled")==true ){$("#idtxtHacchuTen_"      + jIdx).val(0);}
		if ( $("#idtxtTeiryosu_"       + jIdx).is(":disabled")==true ){$("#idtxtTeiryosu_"       + jIdx).val(0);}
		if ( $("#idtxtTekiseiZaikoSu_" + jIdx).is(":disabled")==true ){$("#idtxtTekiseiZaikoSu_" + jIdx).val(0);}
		if ( $("#idtxtTeiryoNissu_"    + jIdx).is(":disabled")==true ){$("#idtxtTeiryoNissu_"    + jIdx).val(0);}

		//変更があった場合のみ、更新対象データをセット
		if (   ($("#idselHacchuShienKbn_" + jIdx).val() != $("#idhidHacchuShienKbn_" + jIdx).val())
			|| ($("#idtxtHacchuTen_"      + jIdx).val() != $("#idhidHacchuTen_"      + jIdx).val())
			|| ($("#idtxtTeiryosu_"       + jIdx).val() != $("#idhidTeiryosu_"       + jIdx).val())
			|| ($("#idtxtTekiseiZaikoSu_" + jIdx).val() != $("#idhidTekiseiZaikoSu_" + jIdx).val())
			|| ($("#idtxtTeiryoNissu_"    + jIdx).val() != $("#idhidTeiryoNissu_"    + jIdx).val()) ){
				//更新対象データをセット
				$("#idhidUpdCode_" + jCnt).val($("#idhidCode_" + jIdx).val());
				$("#idhidUpdHacchuShienKbn_" + jCnt).val($("#idselHacchuShienKbn_" + jIdx).val());
				$("#idhidUpdHacchuTen_"      + jCnt).val($("#idtxtHacchuTen_"      + jIdx).val());
				$("#idhidUpdTeiryosu_"       + jCnt).val($("#idtxtTeiryosu_"       + jIdx).val());
				$("#idhidUpdTekiseiZaikoSu_" + jCnt).val($("#idtxtTekiseiZaikoSu_" + jIdx).val());
				$("#idhidUpdTeiryoNissu_"    + jCnt).val($("#idtxtTeiryoNissu_"    + jIdx).val());
				jCnt = jCnt + 1;
		}
	}
	//更新対象データの件数をセット
	$("#idhidUpdCnt").val(jCnt);
}

// ==========================================
// 機能概要: 明細画面入力チェック
// ==========================================
function asjCheckInput() {
    
	var jMax = $("#idhidMeisaiRowIdx").val();	//--- 明細件数
	var jIdx;
	var jHacchuShienKbn;

	for (var jIdx=0; jIdx < jMax; jIdx++){
	
		jHacchuShienKbn = $("#idselHacchuShienKbn_" + jIdx).val();
		switch (String(jHacchuShienKbn)){
			case '1':
			//定量
				if (asjNumCheck('idtxtTeiryosu_' + jIdx, 6)==false){return false;}
				if (asjNumCheck('idtxtTeiryoNissu_' + jIdx, 2)==false){return false;}
				break;
			case '3':
			//適正(発注点)
				if (asjNumCheck('idtxtHacchuTen_' + jIdx, 6)==false){return false;}
				if (asjNumCheck('idtxtTekiseiZaikoSu_' + jIdx, 6)==false){return false;}
				if ( parseInt($('#idtxtHacchuTen_' + jIdx).val()) >= parseInt($('#idtxtTekiseiZaikoSu_' + jIdx).val()) ){
					alert('発注点は適正在庫数より小さい値を入力してください。');
					$('#idtxtHacchuTen_' + jIdx).focus();
					return false;
				}
				break;
			case '4':
			//定量(発注点)
				if (asjNumCheck('idtxtHacchuTen_' + jIdx, 6)==false){return false;}
				if (asjNumCheck('idtxtTeiryosu_' + jIdx, 6)==false){return false;}
				break;
			default:
				break;
		}
	}

	return true;
}

// ==========================================
// 機能概要: 数値項目入力チェック
// ==========================================
function asjNumCheck(vIdName , vKeta) {
    
	//入力が無い場合、0をｾｯﾄ
	if ($('#' + vIdName).val() == ''){$('#' + vIdName).val(0);}
	//全角→半角へ
	cfConvertToHankaku_ById(vIdName);

	//数値ﾁｪｯｸ
	if (cfValidateIsNumeric2_ById(vIdName , vKeta , 0)==false){
		return false;
	}

	//正数ﾁｪｯｸ
	if (asjPluschk(vIdName)==false){
		return false;
	}
	return true;
}

// ==========================================
// 機能概要: マイナスチェック
// ==========================================
function asjPluschk(vIdName){

	if( $('#' + vIdName).val() < 0){
		alert("0以上を入力して下さい");
		if ( $('#' + vIdName).is(":disabled") == false ){
			$('#' + vIdName).focus();
		}
		return false;
	}
	return true;
}

-->
</script>
<%
End Sub
%>