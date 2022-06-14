<!-- SenpouHutanTesuryoSettei_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: SenpouHutanTesuryoSettei_js.asp
'*	機能概要		: 会計連携ダウンロード：先方負担手数料設定JavaScript
'*	備考			: 
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************

Sub asCreateSenpouHutanTesuryoSetteiJavascript()
'************************************************************************
'*	関数名			: Sub asCreateSenpouHutanTesuryoSetteiJavascript
'*	機能概要		: 先方負担手数料設定のJavaScript定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
	'ブランクチェック及びSQL文チェック
	Call csFuncIsBlank()
	'SQL文チェック
	Call csFuncChkSQL()
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength()
	'全角のチェックを行う
	Call csFuncChkZenkaku()

%>
$(function() {
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
})
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate()) {
		return false;
	}
	
	frmMain.hidShoriMode.value = 1;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
%>
function asjCheckUpdate() {
	var xSenpouHutanTesuryoSetteiKbnArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCount").val(); xIdx++) {
		<%'変換区分名のSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtSenpouHutanTesuryoSetteiKbnName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtSenpouHutanTesuryoSetteiKbnName_" + xIdx).get()[0], 30)) {
			return false;
		}
		xSenpouHutanTesuryoSetteiKbnArray.push($("#hidSenpouHutanTesuryoSetteiKbn_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		<%'変換区分のSQLチェック・全角チェック%>
		if (!csFuncChkSQL($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkZenkaku($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).get()[0])) {
			return false;
		}
		<%'変換区分名のSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddSenpouHutanTesuryoSetteiKbnName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddSenpouHutanTesuryoSetteiKbnName_" + xIdx).get()[0], 30)) {
			return false;
		}
		if ($("#txtAddSenpouHutanTesuryoSetteiKbnName_" + xIdx).val().length > 0) {
			<%'変換区分の必須チェック%>
			if (!csFuncIsBlank($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).get()[0], "変換区分")) {
				return false;
			}
		}
		if ($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).val().length > 0) {
			<%'変換区分の重複チェック%>
			for (i in xSenpouHutanTesuryoSetteiKbnArray) {
				if ($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).val() == xSenpouHutanTesuryoSetteiKbnArray[i]) {
					<%'変換区分が重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "変換区分"));
					$("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).get()[0].focus();
					return false;
				}
			}
			xSenpouHutanTesuryoSetteiKbnArray.push($("#txtAddSenpouHutanTesuryoSetteiKbn_" + xIdx).val());
		}
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjAddRow
'*	機能概要		: 行追加処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
%>
function asjAddRow() {
	var xAddCount = $("#hidAddCount").val() - 0;
	var xClone = $("#tbodyAddBase > *").clone();
	xClone.find(".txtKijunHurikomiKingaku").removeAttr("disabled");
	xClone.find(".txtKijunHurikomiKingaku").attr("name","txtKijunHurikomiKingaku_"+xAddCount);
	xClone.find(".txtKijunHurikomiKingaku").attr("id","txtKijunHurikomiKingaku_"+xAddCount);
	xClone.find(".txtKijunHurikomiKingaku").val("");
    xClone.find(".lblKijunHurikomiKingakuTo").removeAttr("disabled");
	xClone.find(".lblKijunHurikomiKingakuTo").attr("name","lblKijunHurikomiKingakuTo_"+xAddCount);
	xClone.find(".lblKijunHurikomiKingakuTo").attr("id","lblKijunHurikomiKingakuTo_"+xAddCount);
	xClone.find(".lblKijunHurikomiKingakuTo").val("");
	xClone.find(".txtDenshinDouten").removeAttr("disabled");
	xClone.find(".txtDenshinDouten").attr("name","txtDenshinDouten_"+xAddCount);
	xClone.find(".txtDenshinDouten").attr("id","txtDenshinDouten_"+xAddCount);
	xClone.find(".txtDenshinDouten").val("0");
	xClone.find(".txtDenshinDoukou").removeAttr("disabled");
	xClone.find(".txtDenshinDoukou").attr("name","txtDenshinDoukou_"+xAddCount);
	xClone.find(".txtDenshinDoukou").attr("id","txtDenshinDoukou_"+xAddCount);
	xClone.find(".txtDenshinDoukou").val("0");
	xClone.find(".txtDenshinTakou").removeAttr("disabled");
	xClone.find(".txtDenshinTakou").attr("name","txtDenshinTakou_"+xAddCount);
	xClone.find(".txtDenshinTakou").attr("id","txtDenshinTakou_"+xAddCount);
	xClone.find(".txtDenshinTakou").val("0");
	xClone.find(".txtBunsyoDouten").removeAttr("disabled");
	xClone.find(".txtBunsyoDouten").attr("name","txtBunsyoDouten_"+xAddCount);
	xClone.find(".txtBunsyoDouten").attr("id","txtBunsyoDouten_"+xAddCount);
	xClone.find(".txtBunsyoDouten").val("0");
	xClone.find(".txtBunsyoDoukou").removeAttr("disabled");
	xClone.find(".txtBunsyoDoukou").attr("name","txtBunsyoDoukou_"+xAddCount);
	xClone.find(".txtBunsyoDoukou").attr("id","txtBunsyoDoukou_"+xAddCount);
	xClone.find(".txtBunsyoDoukou").val("0");
	xClone.find(".txtBunsyoTakou").removeAttr("disabled");
	xClone.find(".txtBunsyoTakou").attr("name","txtBunsyoTakou_"+xAddCount);
	xClone.find(".txtBunsyoTakou").attr("id","txtBunsyoTakou_"+xAddCount);
	xClone.find(".txtBunsyoTakou").val("0");
    xClone.find(".hidIndex").removeAttr("disabled");
	xClone.find(".hidIndex").attr("name","hidIndex_"+xAddCount);
	xClone.find(".hidIndex").attr("id","hidIndex_"+xAddCount);
	xClone.find(".hidIndex").val(xAddCount);
	xClone.find(".hoge").val(xAddCount);

	$("#tbodySenpouHutanTesuryoSetteiDefine").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: afCanmaFormat
'*	機能概要		: 入力値のカンマ編集処理
'*	引数			: 入力値
'*	戻り値			: 編集結果
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
'    if (afDeleteCanma(vObjct)==false){return false;}
'        if (cfEqDeviceType(G_CON_DEVICE_PC)) {
'            vObjct.value = cfChgNumToStr(vObjct.value , 1);
'        } else {
'            $("#lbl" + vObjct.id.substring(3)).text(cfNumericToCommaString(vObjct.value));
'        }
%>
function afCanmaFormat(vObjct){

        vObjct.value = cfChgNumToStr(vObjct.value , 1);

}
<%
'************************************************************************
'*	Javascript関数名: afToOutput
'*	機能概要		: 基準振込金額Toに設定
'*	引数			: 入力値
'*	戻り値			: 
'*	備考			:
'*	更新履歴		: Rev 22.5.26  新規作成 by 川上
'************************************************************************
%>
function afToOutput(vObjct,vIdx){
    xIdx = vIdx - 1;
    if(vObjct.value.length > 0){
        document.getElementById("lblKijunHurikomiKingakuTo_" + xIdx).innerText = vObjct.value + '未満';
    }else {
        document.getElementById("lblKijunHurikomiKingakuTo_" + xIdx).innerText = vObjct.value;
    }
}
<%
End Sub
%>