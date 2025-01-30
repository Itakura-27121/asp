<!-- update_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: update_js.asp
'*  機能概要　　　: 更新画面部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*                : Rev 22.5.10 【保守対応】V2A9-373_小口現金伝票入力の挙動について(help-7636)  by 川上
'*                : Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asJavaScript_Update()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Update()
'*  機能概要　　: 更新画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

    if ('<%=apstrPhase%>'=='<%=P_CON_PHASE_NEW%>') {
		//新規作成時、Cookie取得
		asGetCookieData();
	}

	//曜日設定
	afGetUpdYoubi();

	//出力条件画像の非表示
	$('#imgSearchLayer').hide();

	//ボタンの表示
	$('#imgInsert').show();
	$('#imgReSearch').show();
	if ('<%=CStr(apstrDenpyoHeaderData(P_CON_DEN_HEADER_KAKUTEI, 0))%>'!='1'){
		$('#imgUpdate').show();
	}
<%	If apblnhidBackFlag = True Then%>
	$('#imgBack').show();
<%	End If%>

	//残高取得処理
	asGetZandakaOnChangeTenpo();

	//カンマ編集する
	$('input[name=txtUpdAmount]').each(function(i, elem){
		elem.value = cfNumericToCommaString(elem.value);
	})
	$('input[name=txtUpdMoney]').each(function(i, elem){
		elem.value = cfNumericToCommaString(elem.value);
	})
	$('#idUpdKounyuKingakuSum').html(cfNumericToCommaString($('#idUpdKounyuKingakuSum').html()));

	//明細追加ボタン表示非表示処理
	asDisabledMeisaiAddButton();

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑

//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓

	//更新ボタン押下時
	$("#imgUpdate").click(function () {
		asExecuteKoushin();
	});

	//明細追加ボタン押下時
	$("#imgAddRow").click(function () {
		asAddMeisaiRow();
	});

//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑

})

//対象年月日の曜日取得
function afGetUpdYoubi(){

var jDate = $('#idUpdYear').val() + '/' + $('#idUpdMonth').val() + '/' + $('#idUpdDate').val();

	$('#idhidDateFrom').val(jDate);
	cfSetWeekdayName_ById('idUpdYear','idUpdMonth','idUpdDate','idUpdYoubi');

	return true;
}

//店舗変更時、残高取得
function asGetZandakaOnChangeTenpo(){

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $('#divForZandaka').load("../tff130/zandaka.asp"
	, {
	 hidZanKigyo  : '<%= aplngLogonKigyoCd %>'
	,hidZanTenpo  : $('#idTenpoSelector').val()	//選択店舗INDEX
	,hidZanDenpyo : '<%= apstrhidDenpyoNum %>'
	,hidZanDate   : '<%= apstrhidKounyuDate %>'
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})
}

//明細追加ボタン押下処理
function asAddMeisaiRow(){

var jMaxRow = $("[name=trMeisaiRow]").length;
	jMaxRow = Number(jMaxRow);

	//行を追加
	$('#idTblMeisai').append(''
		+ '<tr name="trMeisaiRow">'
		+ '	<td class="cell_field cell_left">'
		+ '		<select name="selKamoku" id="idselKamoku_' + jMaxRow + '" class="sel_100per">'
		+			$('#idKamokuOptionHtml').val()
		+ '		</select>'
		+ '	</td>'
		+ '	<td class="cell_field cell_left">'
		+ '		<input type="text" name="txtUpdItemName" id="idtxtUpdItemName_' + jMaxRow + '" value="" class="imeActive txt_100per" maxlength="100">'
		+ '	</td>'
		+ '	<td class="cell_field cell_left">'
		+ '		<input type="text" name="txtUpdAmount"   id="idtxtUpdAmount_' + jMaxRow + '"   value="" class="txt_100per imeDisabled txt_right" maxlength="7" onblur="afCheckInputAmountSingle(this);">'
		+ '	</td>'
		+ '	<td class="cell_field cell_left">'
		+ '		<input type="text" name="txtUpdMoney"    id="idtxtUpdMoney_' + jMaxRow + '"    value="" class="txt_100per imeDisabled txt_right" maxlength="10" onblur="if (afCheckInputKingakuSingle(this)==true){asCalculationKingakuSum();};">'
		+ '	</td>'
		+ ' <td class="cell_field cell_left">'
		+ '     <input type="radio" name="rdoUpdTaxRate_' + jMaxRow + '" id="idrdoUpdTaxRate_' + jMaxRow + '_1" value="1" checked>'
		+ '	    <label for="idrdoUpdTaxRate_' + jMaxRow + '_1">標準</label>'
		+ '	    <input type="radio" name="rdoUpdTaxRate_' + jMaxRow + '" id="idrdoUpdTaxRate_' + jMaxRow + '_2" value="2">'
		+ '	    <label for="idrdoUpdTaxRate_' + jMaxRow + '_2">軽減</label>'
		+ '	    <input type="radio" name="rdoUpdTaxRate_' + jMaxRow + '" id="idrdoUpdTaxRate_' + jMaxRow + '_3" value="3">'
		+ '	    <label for="idrdoUpdTaxRate_' + jMaxRow + '_3">その他</label>'
		+ '	    <input type="radio" name="rdoUpdTaxRate_' + jMaxRow + '" id="idrdoUpdTaxRate_' + jMaxRow + '_0" value="0">'
		+ '	    <label for="idrdoUpdTaxRate_' + jMaxRow + '_0">選択無し</label>'
		+ ' </td>'
		+ '	<td class="cell_field cell_center">'
		+ '		<input type="checkbox" name="chkDelete"  id="idchkDelete_' + jMaxRow + '"      value="1" onclick="asClickDeleteCheckBox(' + jMaxRow + ');">'
		+ '	</td>'
		+ '</tr>'
	);
	
	//明細追加ボタン表示非表示処理
	asDisabledMeisaiAddButton();
}

//99行ある場合は、明細追加ボタン非表示
function asDisabledMeisaiAddButton(){

	if ( $('input[name=txtUpdMoney]').length >= 99 ){
		$('#imgAddRow').hide();
	}
}

//削除チェッククリック処理
function asClickDeleteCheckBox(vIdx){

	if ($('#idchkDelete_' + vIdx).attr('checked')==true){
		//チェックされている⇒disabled
		$('#idselKamoku_' + vIdx).attr('disabled','disabled');
		$('#idtxtUpdItemName_' + vIdx).attr('disabled','disabled');
		$('#idtxtUpdAmount_' + vIdx).attr('disabled','disabled');
		$('#idtxtUpdMoney_' + vIdx).attr('disabled','disabled');
		$('[id^=idrdoUpdTaxRate_' + vIdx + ']' ).attr('disabled','disabled');
	}else{
		//チェックされていない⇒disabled解除
		$('#idselKamoku_' + vIdx).attr('disabled','');
		$('#idtxtUpdItemName_' + vIdx).attr('disabled','');
		$('#idtxtUpdAmount_' + vIdx).attr('disabled','');
		$('#idtxtUpdMoney_' + vIdx).attr('disabled','');
		$('[id^=idrdoUpdTaxRate_' + vIdx + ']' ).attr('disabled','');
	}
	//購入金額計を再計算
	asCalculationKingakuSum();
}

//現在残高計算処理
function asCalculateZandaka(){

	//購入金額計
	var jKingakuSum = $('#idUpdKounyuKingakuSum').html();
	jKingakuSum = String(jKingakuSum).split(",").join("");
	if (jKingakuSum==''){jKingakuSum = 0;}
	jKingakuSum = Number(jKingakuSum);
	//締済の場合は、購入金額計を"0"として計算すること
	if ( $('#idShimeZumiFlag').val()=='1' ){
		jKingakuSum = 0;
	}
	
	//残高金額(計算用)を計算
	var jZandaka = Number($('#idhidZandakaValue').val()) - jKingakuSum;

	//残高金額(画面表示用)をセット
	$('#idUpdGenzaiZandaka').html(cfNumericToCommaString(jZandaka));

	if (jZandaka < 0){
		//マイナスの場合は文字色:赤
		$('#idUpdGenzaiZandaka').addClass('font_red');
	}else{
		//正数の場合は文字色:黒(通常)
		$('#idUpdGenzaiZandaka').removeClass('font_red');
	}

}

//購入金額計を算出処理
function asCalculationKingakuSum(){

	var jSum = 0;
	var jErrFlag = true;

	$('input[name=txtUpdMoney]').each(function(i, elem){

		//選択したオブジェクトのIndex取得
		var jIdName = elem.id;
		var jIdx = jIdName.replace("idtxtUpdMoney_","");

		//カンマをはずす
		if (cfValidateComma(elem)==false){return false;}
		//金額の計算
		if ( isNaN(elem.value)==true ){jErrFlag=false; return false;}
		if ( $('#idchkDelete_' + jIdx).attr('checked')!=true ){
			//削除チェックがされていない場合、金額を足す
			jSum += Number(elem.value);
		}
		//カンマ編集する
		elem.value = cfNumericToCommaString(elem.value);
	})
	//エラー数値が存在する場合は、処理終了
	if (jErrFlag==false){return false;}

	//購入金額計をセット
	$('#idUpdKounyuKingakuSum').html(cfNumericToCommaString(jSum));

	//現在残高を再計算
	asCalculateZandaka();
}

//購入金額入力チェック処理(全項目)
function afCheckInputKingakuAll(){

	var jFlag = true;

	$('input[name=txtUpdMoney]').each(function(i, elem){
		if (afCheckInputKingakuSingle(elem)==false){
			jFlag = false;
			return false;
		}
	})
	return jFlag;
}

//購入金額入力チェック処置(一項目ごと)
function afCheckInputKingakuSingle(vElement){
//入力チェック
	//カンマをはずす
	if (cfValidateComma(vElement)==false){return false;}
	//数値チェック
	if (cfValidateIsNumeric2(vElement, 8, 0)==false){vElement.value = '';return false;}
	//マイナスチェック
	if (cfValidateMinus(vElement)==false){vElement.value = '';return false;}
//カンマ編集する
	vElement.value = cfNumericToCommaString(vElement.value);

	return true;
}

//数量入力チェック処理(全項目)
function afCheckInputAmountAll(){

	var jFlag = true;

	$('input[name=txtUpdAmount]').each(function(i, elem){
		if (afCheckInputAmountSingle(elem)==false){
			jFlag = false;
			return false;
		}
	})
	return jFlag;
}

//数量入力チェック処理(一項目ごと)
function afCheckInputAmountSingle(vElement){
//入力チェック
	//カンマをはずす
    if (cfValidateComma(vElement)==false){return false;}
	//数値チェック
	if (cfValidateIsNumeric2(vElement, 6, 0)==false){vElement.value = '';return false;}
	//マイナスチェック
	if (cfValidateMinus(vElement)==false){vElement.value = '';return false;}
//カンマ編集する
	vElement.value = cfNumericToCommaString(vElement.value);

	return true;
}

//品目入力チェック処理(全項目)
function afCheckInputItemNameAll(){

	var jFlag = true;

	$('input[name=txtUpdItemName]').each(function(i, elem){
		//SQL文字チェック
		cfValidateSQL(elem);
		//桁数チェック
		if (cfValidateZenkakuLength(elem, 100)==false){
			jFlag = false;
			return false;
		}
	})
	return jFlag;
}

//更新時の入力チェック処理
function asCheckKoushin(){

//購入先名
	//SQL文字＆ブランクチェック
	if (cfValidateIsBlank_ById('idtxtUpdKounyuSaki', '購入先名')==false){return false;}
	//桁数チェック
	if (cfValidateZenkakuLength_ById("idtxtUpdKounyuSaki", 100)==false){return false;}

//購入日
	//日付妥当性チェック
	if (cfValidateIsDate_ById('idUpdYear', 'idUpdMonth', 'idUpdDate')==false){return false;}

//品目
	if (afCheckInputItemNameAll()==false){return false;}

//数量
	if (afCheckInputAmountAll()==false){return false;}

//購入金額
	if (afCheckInputKingakuAll()==false){return false;}

//削除チェックボックス
	var jAllDelFlg = true;
	var jCheckFlg  = true;
	$('input[name=chkDelete]').each(function(i, elem){
		if (elem.checked==true){
			//削除する
		}else{
			//削除しない⇒必須チェック
			if (cfValidateIsBlank_ById('idtxtUpdItemName_' + i, '品目')==false) {jCheckFlg=false; return false;}
			if (cfValidateIsBlank_ById('idtxtUpdAmount_' + i, '数量')==false)   {jCheckFlg=false; return false;}
			if (cfValidateIsBlank_ById('idtxtUpdMoney_' + i, '購入金額')==false){jCheckFlg=false; return false;}
			//削除フラグをセット
			jAllDelFlg = false;
		}
	})
	//必須チェックNG
	if (jCheckFlg==false){return false;}
	//全削除チェック
	if (jAllDelFlg==true && '<%=apstrPhase%>'=='<%=P_CON_PHASE_NEW%>'){
		//新規作成で、全て削除チェックがついている場合
		alert('登録対象の明細がありません');
		return false;
	}

	return true;
}

//更新処理
function asExecuteKoushin(){

	//入力チェック
	if (asCheckKoushin()==false){return false;}

	//更新時メッセージ
	if (confirm(MSG_COMF003)==false){
		return false;
	}
	
	if ('<%=apstrPhase%>'=='<%=P_CON_PHASE_NEW%>') {
		//新規作成時、Cookie保存
	    asSetCookieData();
	}

	//コマンドボタン非表示
	$('.img_tff130').hide();

	//現在のフェーズをセット
	$('#idNowPhase').val('<%=P_CON_PHASE_KOUSHIN%>');

	//更新時キー項目
	var jKigyo  = '<%= apstrhidKigyoCode %>';
	var jTenpo  = $('#idTenpoSelector').val();
	var jDenpyo = '<%= apstrhidDenpyoNum %>';
	var jDate   = $('#idUpdYear').val() + '/' + $('#idUpdMonth').val() + '/' + $('#idUpdDate').val();
	if (jKigyo==''){
	//新規作成時キー項目
		jKigyo  = '<%= aplngLogonKigyoCd %>';
		jDenpyo = '';
	}

	//Ajax初期処理
	asExecute_Start();

	//Ajax処理
	$("#divKoushinForTouroku").load("../tff130/koushin.asp"
		, {
		 processing       : '<%=P_CON_PHASE_KOUSHIN%>'
		//キー項目
		,hidUpdKigyoCode  : jKigyo	//企業CD
		,hidUpdTenpoCode  : jTenpo	//店舗CD
		,hidUpdDenpyoCode : jDenpyo	//伝票番号
		,hidUpdKounyuDate : jDate	//購入日
		//ヘッダ項目
		,hidKounyuName : EscapeSJIS($('#idtxtUpdKounyuSaki').val())	//購入先名
		,hidKakuteiFlg : '<%=CStr(apstrDenpyoHeaderData(P_CON_DEN_HEADER_KAKUTEI, 0))%>'
		,hidJigyosha   : $('#idFrmUpdate input[name=rdoJigyosha]:checked').val()
		//明細項目(CSV編集)
		,hidKamoku : $('select[name=selKamoku]'    ).map(function(){return $(this).val();}).get().join(',')
		,hidItem   : EscapeSJIS($('input[name=txtUpdItemName]').map(function(){return $(this).val();}).get().join(','))
		,hidAmount : $('input[name=txtUpdAmount]'  ).map(function(){return $(this).val().split(',').join('');}).get().join(',')
		,hidMoney  : $('input[name=txtUpdMoney]'   ).map(function(){return $(this).val().split(',').join('');}).get().join(',')
		,hidDelFlg : $('input[name=chkDelete]'     ).map(function(){if ($(this).attr("checked")==true){return 1}else{return 0}}).get().join(',')
		,hidTaxRate : $('input[name^=rdoUpdTaxRate_]:checked').map(function(){return $(this).val();}).get().join(',')
		//戻るボタン
		,hidBackFlag : document.frmCommon.hidBackFlag.value
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			//ボタンの表示
			$('#imgInsert').show();
			$('#imgReSearch').show();
			if (document.frmCommon.hidBackFlag.value=='True'){
				$('#imgBack').show();
			}
		}
	})
}

//Cookie関連関数

//Cookie保存
function asSetCookieData(){

	//検索条件[事業者情報]
	csSetCookie("rdoUpdateJigyosha",$('#idFrmUpdate input[name=rdoJigyosha]:checked').val());
}

//Cookie取得
function asGetCookieData(){
var jValue

	//検索条件[事業者情報]
	jValue = csGetCookie("rdoUpdateJigyosha");
	if (jValue==""){jValue = 9}
	$('#idFrmUpdate input[name=rdoJigyosha]').val([jValue]);
}

//-->
</script>
<%
End Sub
%>