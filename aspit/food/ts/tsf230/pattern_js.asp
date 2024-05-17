<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_js.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定JavaScript
'*  備考        : 
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張、ボタン押下不可制御を追加 by 岩武
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************

Sub asCreatePatternJavascript(ByVal vStep)
'************************************************************************
'*  関数名      : Sub asCreatePatternJavascript
'*  機能概要    : 会計連携パターン設定のJavaScript定義
'*  引数        : ByVal vStep：ステップ1～5の区分
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'************************************************************************
	'ブランクチェック及びSQL文チェック
	Call csFuncIsBlank()
	'SQL文チェック
	Call csFuncChkSQL()
	'カンマチェック
	Call csFuncChkComma()
	'中括弧有無チェック
	Call csFuncChkBracket()
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength()
	'数値チェック
	Call csFuncIsNumeric()
	Call csFuncIsNumeric2()

	If vStep = 1 Then
'************************************************************************
'*	Javascript関数名: asjToggleTree
'*	機能概要		: ツリーのトグル処理
'*	引数			: vKey：グループ特定用キー
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjToggleTree(vKey) {
	$(".group_"+vKey).toggle();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternEdit
'*	機能概要		: 編集開始ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjPatternEdit(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidShoriMode.value = 1;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternCopy
'*	機能概要		: 複写開始ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjPatternCopy(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidShoriMode.value = 2;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjPatternDelete
'*	機能概要		: 削除ボタン押下時の処理
'*	引数			: vKigyoCd：企業CD
'*					: vPatternCd：パターンCD
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjPatternDelete(vKigyoCd, vPatternCd) {
	if (!confirm(MSG_COMF004)) {
		return;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 1;
	frmMain.hidShoriMode.value = 3;
	frmMain.hidKigyoCd.value = vKigyoCd;
	frmMain.hidPatternCd.value = vPatternCd;
	frmMain.submit();
}
<%
	End If
	If vStep = 2 Then
'************************************************************************
'*	機能概要		: 初期処理
'*	更新履歴		: Rev 12.5.9  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加に対応（商奉行対応） by 吉村
'************************************************************************
%>
$(function(){
	asjChangeHeaderData($("#hidHeaderData").val() - 0);
})
<%
'************************************************************************
'*  関数名      : asjChangeHeaderData
'*  機能概要    : 選択中のﾍｯﾀﾞﾃﾞｰﾀ区分に応じた表示切替
'*  引数        : xValue:4(ファイルヘッダ),1(伝票ヘッダ),0(明細),-4(ファイルフッタ),-5(ファイルエンド)
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'************************************************************************
%>
function asjChangeHeaderData(xValue) {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!csFuncIsNumeric($("#txtOrder_" + xIdx).get()[0])) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!csFuncIsNumeric($("#txtAddOrder_" + xIdx).get()[0])) {
					return false;
				}
			}
		}
	}
	$("#hidHeaderData").val(xValue)
	$("#imgSelectFileHeader").attr("src", "<% = G_CON_IMG_BTN_FILE_HEADER_OFF %>");
	$("#imgSelectDataHeader").attr("src", "<% = G_CON_IMG_BTN_DATA_HEADER_OFF %>");
	$("#imgSelectDataMeisai").attr("src", "<% = G_CON_IMG_BTN_DATA_MEISAI_OFF %>");
	$("#imgSelectFileFooter").attr("src", "<% = G_CON_IMG_BTN_FILE_FOOTER_OFF %>");
	$("#imgSelectFileEnd").attr("src", "<% = G_CON_IMG_BTN_FILE_END_OFF %>");

	var elum = $("#Koumoku");
	if (elum[0] != undefined) {
		elum[0].className = "txtNum4 txtOrder_" + xValue; 	
	}

    $(".rowFileHeader, .rowData, .rowDataHeader, .rowDataMeisai, .rowFileFooter, .rowFileEnd").hide()
	switch (xValue) {
	case 4:
		$(".rowFileHeader").show();
		$("#imgSelectFileHeader").attr("src", "<% = G_CON_IMG_BTN_FILE_HEADER_ON %>");
		break;
	case 1:
		$(".rowData").show();
		$(".rowDataHeader").show();
		$("#imgSelectDataHeader").attr("src", "<% = G_CON_IMG_BTN_DATA_HEADER_ON %>");
		break;
	case 0:
		$(".rowData").show();
		$(".rowDataMeisai").show();
		$("#imgSelectDataMeisai").attr("src", "<% = G_CON_IMG_BTN_DATA_MEISAI_ON %>");
		break;
	case -4:
		$(".rowFileFooter").show();
		$("#imgSelectFileFooter").attr("src", "<% = G_CON_IMG_BTN_FILE_FOOTER_ON %>");
		break;
	case -5:
		$(".rowFileEnd").show();
		$("#imgSelectFileEnd").attr("src", "<% = G_CON_IMG_BTN_FILE_END_ON %>");
		break;
	}
}
<%
'************************************************************************
'*  関数名      : asjChoiceColumn
'*  機能概要    : 追加ボタン押下時の処理
'*  引数        : vIdx：選択元項目INDEX
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType		 = $("#hidColFixType_" + vIdx).val();
	var xColName		 = $("#hidColName_" + vIdx).val();
	var xColType		 = $("#hidColType_" + vIdx).val();
	var xColFormatTarget = $("#hidFormatTarget_" + vIdx).val();
	var xColDataType	 = $("#hidDataType_" + vIdx).val() - 0;
	var xColKetaNum		 = $("#hidKetaNum").val();
	var xAddCount = $("#hidAddCount").val() - 0;
	var xHeaderData = $("#hidHeaderData").val() - 0;
	var xClassName
	
	var xClone = $("#tbodyAddBase > *").clone();
	<%'行%>
	switch (xHeaderData) {
	case 4:
		xClone.addClass("rowFileHeader");
		break;
	case 1:
		xClone.addClass("rowDataHeader");
		break;
	case 0:
		xClone.addClass("rowDataMeisai");
		break;
	case -4:
		xClone.addClass("rowFileFooter");
		break;
	case -5:
		xClone.addClass("rowFileEnd");
		break;
	}
	<%'項目順%>
	xClone.find(".txtOrder_" + xHeaderData).prop("disabled",false)
										   .attr("name","txtAddOrder_"+xAddCount)
										   .attr("id","txtAddOrder_"+xAddCount)
										   .val(asjGetNextOrder());
	<%'項目区分%>
	xClone.find(".hidIsHeaderData").attr("name","hidAddIsHeaderData_"+xAddCount);
	xClone.find(".hidIsHeaderData").attr("id","hidAddIsHeaderData_"+xAddCount);
	xClone.find(".hidIsHeaderData").val(xHeaderData);
	<%'項目名%>
	xClone.find(".ColName").html(xColName);
	xClone.find(".hidViewColName").attr("name","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").attr("id","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").val(xColName);
	<%'項目型%>
	xClone.find(".hidColType").attr("name","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").attr("id","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").val(xColType);
	<%'固定区分%>
	xClone.find(".hidColFixType").attr("name","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").attr("id","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").val(xColFixType);
	<%'ﾌｫｰﾏｯﾄ対象%>
	xClone.find(".hidFormatTarget").attr("name","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").attr("id","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").val(xColFormatTarget);
	<%'出力桁数' %>
	xClone.find(".hidKetaNum").attr("name","hidAddFormatTasget" +xAddCount);
	xClone.find(".hidKetaNum").attr("id","hidAddFormatTarget" + xAddCount);
	xClone.find(".hidKetaNum").val(xColKetaNum);
	<%'追加する%>
	$("#tbodyChoiceList").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjGetNextOrder
'*	機能概要		: 次の項目順取得
'*	引数			: なし
'*	戻り値			: 次の項目順
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjGetNextOrder() {
	var xValue = 0;
	var xHeaderData			= $("#hidHeaderData").val() - 0;
	$(".txtOrder_" + xHeaderData).each(function() {
		var xTmp = parseInt($(this).val());
		if (!isNaN(xTmp)) {
			if (xValue < xTmp) {
				xValue = xTmp;
			}
		}
	});
	xValue += 10;
	if (xValue > 9999) {
		xValue = 9999;
	}
	
	return xValue;
}

<%
'************************************************************************
'*	Javascript関数名: asjSort
'*	機能概要		: 並び替えボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 19.9.18  No.18_015 軽減税率対応(s-57) ボタン押下不可制御を追加 by 岩武
'*                  : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
%>
function asjSort() {

	$(".img_button").prop("disabled", true);
	if (!afCheckKoumoku()) {
		$(".img_button").prop("disabled", false);
		return false;
	}
    <%'詳細設定ボタンを押下不可にする %>
    document.getElementById('SyosaiSettei').onclick = function(e) { 
       e.preventDefault()
    };
    <%'下の詳細設定ボタンを押下不可にする %>
    document.getElementById('SyosaiSetteiBottom').onclick = function(e) { 
       e.preventDefault()
    };
	frmMain.hidDispMode.value = 1;
	frmMain.hidBackFlg.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.16  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjBackToSelect() {
	if (!confirm("入力中のパターン設定は廃棄されます。宜しいですか？")) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidShoriMode.value = 0;
	frmMain.hidStep.value = 1;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjGoDetail
'*	機能概要		: 詳細設定ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
var G_CON_DL_PATTEN_COLUMNS_MAX = <% = G_CON_DL_PATTEN_COLUMNS_MAX %>;

function asjGoDetail() {
	if (!afCheckKoumoku()) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 3;
	frmMain.submit();
}

function afCheckKoumoku() {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!csFuncIsNumeric($("#txtOrder_" + xIdx).get()[0])) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!csFuncIsNumeric($("#txtAddOrder_" + xIdx).get()[0])) {
					return false;
				}
			}
		}
	}
	var xCount = 0;
	xCount += $("#hidPatternDetailListCnt").val() - 0;
	xCount += $("#hidAddCount").val() - 0;
	xCount -= $("#hidRemoveCount").val() - 0;
	if (xCount == 0) {
		alert(MSG_ERR008_2);
		return false;
	}
	if (xCount > G_CON_DL_PATTEN_COLUMNS_MAX) {
		alert(cfReplaceMessage(MSG_ERR011, "項目", G_CON_DL_PATTEN_COLUMNS_MAX));
		return false;
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjRemoveColumn(vObj) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	var xTrObj = vObj.parentNode.parentNode;
	var xTbodyObj = vObj.parentNode.parentNode.parentNode;
	$(xTrObj).html("")
	xTbodyObj.removeChild(xTrObj);
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
	End If
	If vStep = 2 Or vStep = 3 Then
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	// 削除フラグを立てる
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	// 隠す
	$("#trPatternMeisai_" + vIdx).removeClass("rowFileHeader rowFileFooter rowDataHeader rowDataMeisai");
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
	End If
	If vStep = 3 Then

'************************************************************************
'*	Javascript関数名: asjBackToChoice
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjBackToChoice() {
	if (!asjCheckUpdate(false)) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 2;
	frmMain.hidBackFlg.value = 1;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新処理呼び出し前チェック処理
'*	引数			: vUpdate：更新時true
'*	戻り値			: チェック結果
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'************************************************************************
%>
function asjCheckUpdate(vUpdate) {
var xVal;
	<%'ＤＬパターン名のSQLチェック・必須チェック・長さチェック%>
	if (!csFuncChkSQL($("#txtDLPatternName").get()[0])) {
		return false;
	}
	if (!csFuncIsBlank($("#txtDLPatternName").get()[0], "ＤＬパターン名")) {
		return false;
	}
	if (!csFuncChkLength($("#txtDLPatternName").get()[0], 50)) {
		return false;
	}
	
	<%'ＤＬファイル名のファイル名チェック・中括弧有無チェック・必須チェック・長さチェック%>
	if (!csFuncChkSQL($("#txtDLFileName").get()[0])) {
		return false;
	}
	if (!csFuncChkComma($("#txtDLFileName").get()[0])) {
		return false;
	}
	if (!csFuncChkBracket($("#txtDLFileName").get()[0])) {
		return false;
	}
	if (!cfValidateFileName($("#txtDLFileName").get()[0])) {
		return false;
	}
	if (!csFuncIsBlank($("#txtDLFileName").get()[0], "ＤＬファイル名")) {
		return false;
	}
	if (!csFuncChkLength($("#txtDLFileName").get()[0], 50)) {
		return false;
	}

	<%'圧縮形式チェック%>
	if ($("input[name=rdoArchiveType]:checked").val() == null) {
		alert("圧縮形式を選択してください。");
		return false;
	}
	
	<%'説明の不正文字チェック・長さチェック %>
	if (!cfValidateSQL_ById("txtManual")) {
		return false;
	}
	if (!cfValidateZenkakuLength_ById("txtManual",100)) {
		return false;
	}

	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!csFuncIsNumeric($("#txtOrder_" + xIdx).get()[0])) {
				return false;
			}
		}
		
		<%'ヘッダ項目名のSQLチェック・カンマチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtHeadColName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkComma($("#txtHeadColName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtHeadColName_" + xIdx).get()[0], 30)) {
			return false;
		}
		
		<%'文字型の場合のチェック（集計不可・小数桁無効）%>
		xVal = $("#selColType_" + xIdx).val();
		if (xVal == 1) {
			if ($("#chkIsSummary_" + xIdx).is(":checked")) {
				<%'文字型の場合、集計できません。%>
				alert(MSG_ERR017);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
			if ($("#txtColScale_" + xIdx).val() != "") {
				<%'文字型の場合、小数桁数は入力できません。%>
				alert(MSG_ERR018);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
		}
		

		if ($("#hidViewColName_" + xIdx).val() != "改行") {
			<%'桁数の必須チェック（固定長時のみ）%>
			if ($("input[name=rdoOutputType]:checked").val() == "2" || $("input[name=rdoOutputType]:checked").val() == "3") {
				if (!csFuncIsBlank($("#txtColLength_" + xIdx).get()[0], "桁数")) {
					return false;
				}
			}
			<%'桁数の数値チェック・負数チェック（空白は許可）%>
			xVal = $("#txtColLength_" + xIdx).val();
			if (xVal != "") {
				if (!csFuncIsNumeric2($("#txtColLength_" + xIdx).get()[0], 3, 0)) {
					return false;
				}
				if (!cfValidateMinus_ById("txtColLength_" + xIdx)) {
					return false;
				}
			}
		
			<%'小数部桁数の数値チェック・負数チェック（空白は許可）%>
			xVal = $("#txtColScale_" + xIdx).val();
			if (xVal != "") {
				if (!csFuncIsNumeric2($("#txtColScale_" + xIdx).get()[0], 1, 0)) {
					return false;
				}
				if (!cfValidateMinus_ById("txtColScale_" + xIdx)) {
					return false;
				}
			}
		}
		if ($("#hidColFixFlg_" + xIdx).val() == "1") {
			<%'固定値のSQLチェック・カンマチェック・長さチェック%>
			if (!csFuncChkSQL($("#txtColFixValue_" + xIdx).get()[0])) {
				return false;
			}
			if (!csFuncChkComma($("#txtColFixValue_" + xIdx).get()[0])) {
				return false;
			}
			if (!csFuncChkLength($("#txtColFixValue_" + xIdx).get()[0], 30)) {
				return false;
			}
		}
		if ($("#hidViewColName_" + xIdx).val() == "連番" || $("#hidViewColName_" + xIdx).val() == "連番(前回出力時の番号を保持)") {
			<%'連番開始番号の必須チェック・数値チェック・正数チェック(0以上) %>
			if (!cfValidateIsBlank_ById("txtGyoStartNum_" + xIdx, "連番開始番号")) {
				return false;
			}
			if (!cfValidateIsNumeric2_ById("txtGyoStartNum_" + xIdx, 9, 0)) {
				return false;
			}
			if (!cfValidateMinus_ById("txtGyoStartNum_" + xIdx)) {
				return false;
			}
			<%'連番加算ステップの必須チェック・数値チェック・正数チェック(1以上) %>
			if (!cfValidateIsBlank_ById("txtGyoAddStep_" + xIdx, "連番加算ステップ")) {
				return false;
			}
			if (!cfValidateIsNumeric2_ById("txtGyoAddStep_" + xIdx, 2, 0)) {
				return false;
			}
			if ($("#txtGyoAddStep_" + xIdx).val() < 1) {
				alert("1以上を入力してください。");
				csFocus($("#txtGyoAddStep_" + xIdx));
				return false;
			}
		}
		if ($("#selColFixType_" + xIdx).val() == "") {
			<%'ソート優先順のブランクチェック・数値チェック・正数チェック(0以上) %>
			if ($("#selSortKbn_" + xIdx).val() != 0) {
				if (!cfValidateIsBlank_ById("txtSortJun_" + xIdx, "ソート優先順")) {
					return false;
				}
			}
			if (!cfValidateIsNumeric2_ById("txtSortJun_" + xIdx, 3, 0)) {
				return false;
			}
			if (!cfValidateMinus_ById("txtSortJun_" + xIdx)) {
				return false;
			}

		}

	}

	<%'ソート順重複チェック%>
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		<%'解除行はとばす%>
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 0 && $("#selColFixType_" + xIdx).val() == "") {
		
			xVal = $("#txtSortJun_" + xIdx).val();
		
			if (xVal != "") {
				for (xIdx2 = 0; xIdx2 < $("#hidPatternDetailListCnt").val(); xIdx2++) {
					<%'解除行はとばす%>
					if ($("#hidMeisaiDeleted_" + xIdx2).val() == 0 && $("#selColFixType_" + xIdx2).val() == "") {
						xVal2 = $("#txtSortJun_" + xIdx2).val();
						if ((xVal == xVal2) && (xIdx != xIdx2) && $("#hidIsHeaderData_" + xIdx).val() == $("#hidIsHeaderData_" + xIdx2).val()) {
							alert("優先順位が重複しています");
							$("#txtSortJun_" + xIdx2).get()[0].focus();
							return false;				
						}
					}
				}			
			}
		}
	}
	if (vUpdate) {
		<%'一つもなければエラー%>
		var xCount = 0;
		xCount += $("#hidPatternDetailListCnt").val() - 0;
		xCount += $("#hidAddCount").val() - 0;
		xCount -= $("#hidRemoveCount").val() - 0;
		if (xCount == 0) {
			alert(MSG_ERR008_2);
			return false;
		}
		<%'集計要否警告%>
		if ($("input[name=rdoOutSummaryType]:checked").val() > 1) {
			var xNoSummary = true;
			for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
				if ($("#chkIsSummary_" + xIdx).is(":checked")) {
					xNoSummary = false;
					break;
				}
			}
			if (xNoSummary) {
				if (!confirm("集計区分にチェックがないと、数量や金額の値が正しく出力されない場合がありますがよろしいですか？")) {
					return false;
				}
			}
		}
	}
	
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjOpenPopup_ConfigFormula
'*	機能概要		: 計算式設定ボタン押下時の処理
'*	引数			: vIdx：対象INDEX
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjOpenPopup_ConfigFormula(vIdx) {
	$("#spanJyokenMessage").html("");
	$("#idMessageBlock").hide();
	<%'項目初期化 %>
	$("#selConfigFormulaLayerMeisai_CalcName1").val("");
	$("#selConfigFormulaLayerMeisai_CalcName2").val("");
	$("#selConfigFormulaLayerMeisai_CalcName3").val("");
	$("#selConfigFormulaLayerMeisai_CalcName4").val("");
	$("#selConfigFormulaLayerMeisai_CalcName5").val("");
	$("#selConfigFormulaLayerMeisai_Operater1").val(1);
	$("#selConfigFormulaLayerMeisai_Operater2").val(1);
	$("#selConfigFormulaLayerMeisai_Operater3").val(1);
	$("#selConfigFormulaLayerMeisai_Operater4").val(1);
	$("#selConfigFormulaLayerMeisai_LeftKakko1").val(0);
	$("#selConfigFormulaLayerMeisai_LeftKakko2").val(0);
	$("#selConfigFormulaLayerMeisai_LeftKakko3").val(0);
	$("#selConfigFormulaLayerMeisai_LeftKakko4").val(0);
	$("#selConfigFormulaLayerMeisai_RightKakko2").val(0);
	$("#selConfigFormulaLayerMeisai_RightKakko3").val(0);
	$("#selConfigFormulaLayerMeisai_RightKakko4").val(0);
	$("#selConfigFormulaLayerMeisai_RightKakko5").val(0);
    $("#txtConfigFormulaLayerMeisai_Input1").val("");
    $("#txtConfigFormulaLayerMeisai_Input2").val("");
    $("#txtConfigFormulaLayerMeisai_Input3").val("");
    $("#txtConfigFormulaLayerMeisai_Input4").val("");
    $("#txtConfigFormulaLayerMeisai_Input5").val("");
    $("#txtConfigFormulaLayerMeisai_Input1").prop("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input1").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input2").prop("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input2").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input3").prop("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input3").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input4").prop("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input4").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input5").prop("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input5").addClass("txtDisabled");
	
	
	$("#hidConfigFormulaLayerMeisai_Index").val(vIdx);
	$("#idConfigFormulaLayerMeisai_HeadColName").html($("#txtHeadColName_" + vIdx).val());
	
	if ($("#hidCalcName1_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName1").val($("#hidCalcName1_" + vIdx).val());
		if($("#hidCalcName1_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input1").prop("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input1").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input1").val($("#hidCalcInput1_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_LeftKakko1").val($("#hidLeftKakko1_" + vIdx).val());
	}
	if ($("#hidCalcName2_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName2").val($("#hidCalcName2_" + vIdx).val());
		if($("#hidCalcName2_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input2").prop("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input2").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input2").val($("#hidCalcInput2_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_Operater1").val($("#hidOperater1_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_LeftKakko2").val($("#hidLeftKakko2_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_RightKakko2").val($("#hidRightKakko2_" + vIdx).val());
	}
	if ($("#hidCalcName3_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName3").val($("#hidCalcName3_" + vIdx).val());
		if($("#hidCalcName3_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input3").prop("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input3").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input3").val($("#hidCalcInput3_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_Operater2").val($("#hidOperater2_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_LeftKakko3").val($("#hidLeftKakko3_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_RightKakko3").val($("#hidRightKakko3_" + vIdx).val());
	}
	if ($("#hidCalcName4_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName4").val($("#hidCalcName4_" + vIdx).val());
		if($("#hidCalcName4_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input4").prop("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input4").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input4").val($("#hidCalcInput4_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_Operater3").val($("#hidOperater3_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_LeftKakko4").val($("#hidLeftKakko4_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_RightKakko4").val($("#hidRightKakko4_" + vIdx).val());
	}
	if ($("#hidCalcName5_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName5").val($("#hidCalcName5_" + vIdx).val());
		if($("#hidCalcName5_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input5").prop("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input5").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input5").val($("#hidCalcInput5_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_Operater4").val($("#hidOperater4_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_RightKakko5").val($("#hidRightKakko5_" + vIdx).val());
	}
	asjFormatFormula_ConfigFormula();
	cfOpenPopup("divConfigFormulaLayer", (document.documentElement.scrollTop || document.body.scrollTop), 620);
}

<%
'************************************************************************
'*	Javascript関数名: asjTxtDisabled
'*	機能概要		: 入力値項目の活性・非活性処理
'*	引数			: vObj:イベント発生オブジェクト
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjTxtDisabled(vObj){

    <%'イベント発生のインデックス取得%>
    var xIdx = vObj.id.slice(-1);

    if($("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
        <%'「(入力値)」が選択された場合、入力項目を活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).prop("disabled", false);
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).removeClass("txtDisabled");
    }else{
        <%'「(入力値)」以外が選択された場合、入力項目を非活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).prop("disabled", true);
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).addClass("txtDisabled");
    }
}

<%
'************************************************************************
'*	Javascript関数名: asjFormatFormula_ConfigFormula
'*	機能概要		: 計算式再編集処理
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*					: Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>
function asjFormatFormula_ConfigFormula() {
	var xHeadColName = "";
	var xFormula = "";      <%'表示用計算式の格納変数 %>
	var xFormulaVal = "";   <%'値引継・入力チェック用計算式の格納変数 %>
	
	if ($("#idConfigFormulaLayerMeisai_HeadColName").html() != "") {
		xHeadColName = $("#idConfigFormulaLayerMeisai_HeadColName").html();
	}
	
    if (asjChkSelectInput(1)) {
	    xHeadColName = xHeadColName + " = ";
	    xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko1 option:selected").text();
	    xFormula = xFormula + asjGetInput(1);
	    xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko1 option:selected").text();
	    xFormulaVal = xFormulaVal + afGetInputValFormat(1);
	    
	    if (asjChkSelectInput(2)) {
		    xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater1");
	        xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko2 option:selected").text();
		    xFormula = xFormula + asjGetInput(2);
	        xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko2 option:selected").text();
		    xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater1");
	        xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko2 option:selected").text();
	        xFormulaVal = xFormulaVal + afGetInputValFormat(2);
	        xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko2 option:selected").text();

		    if (asjChkSelectInput(3)) {
		        xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater2");
	            xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko3 option:selected").text();
		        xFormula = xFormula + asjGetInput(3);
	            xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko3 option:selected").text();
		        xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater2");
	            xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko3 option:selected").text();
	            xFormulaVal = xFormulaVal + afGetInputValFormat(3);
	            xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko3 option:selected").text();

			    if (asjChkSelectInput(4)) {
		            xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater3");
	                xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko4 option:selected").text();
		            xFormula = xFormula + asjGetInput(4);
	                xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko4 option:selected").text();
		            xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater3");
	                xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko4 option:selected").text();
	                xFormulaVal = xFormulaVal + afGetInputValFormat(4);
	                xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko4 option:selected").text();

				    if (asjChkSelectInput(5)) {
		                xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater4");
		                xFormula = xFormula + asjGetInput(5);
	                    xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko5 option:selected").text();
		                xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater4");
	                    xFormulaVal = xFormulaVal + afGetInputValFormat(5);
	                    xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko5 option:selected").text();
				    }
			    }
		    }
	    }
    }

	$("#idConfigFormulaLayerMeisai_Formula").html(xHeadColName + xFormula); <%'表示用 %>
	$("#idConfigFormulaLayerMeisai_Formula").val(xFormulaVal);              <%'値引継・入力チェック用 %>
}

<%
'************************************************************************
'*	Javascript関数名: asjChkSelectInput
'*	機能概要		: 入力値の必須チェック
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjChkSelectInput(vIdx) {

    if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() != ""){
        if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() != "<%=P_CON_LABEL_INPUT %>"){
            <%'計算項目が「(入力値)」以外で選択されている %>
            return true;
        }else{
            if($.trim($("#txtConfigFormulaLayerMeisai_Input" + vIdx).val()) != ""){
                <%'計算項目が「(入力値)」で選択されており、入力値が入力されている %>
                return true;
            }
        }
    }
    return false;
}
<%
'************************************************************************
'*	Javascript関数名: asjGetOperator
'*	機能概要		: 演算子の変換処理
'*	引数			: vName：該当演算子
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjGetOperator(vName) {
	switch ($("#" + vName).val() - 0) {
	case 1:
		return " ＋ ";
	case 2:
		return " － ";
	case 3:
		return " × ";
	case 4:
		return " ÷ ";
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjGetInput
'*	機能概要		: 計算項目取得処理
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjGetInput(vIdx) {
	<%'計算項目で"(入力値)"が選択されている場合は入力値を取得 %>
	if($("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		return $("#txtConfigFormulaLayerMeisai_Input" + vIdx).val();
    }else{
		return $("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val()
	}
}

<%
'************************************************************************
'*  JS関数名    : afGetInputValFormat
'*  機能概要    : 計算式の「計算項目」または「入力値」を取得する
'*  引数        : vIdx        : 計算項目のインデックス
'*  戻り値      : 計算式の入力値
'*  備考        : asjGetInputValを実装変更
'*              : テーブル項目名は"[]"をつけ、「入力値」はつけない
'*              : SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける
'*  更新履歴    : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
%>
function afGetInputValFormat(vIdx) {

    var jCalcName = $("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val();

    if(jCalcName == "<%=P_CON_LABEL_INPUT %>"){
        <%'計算項目が入力値の場合 %>
        return "(" + $("#txtConfigFormulaLayerMeisai_Input" + vIdx).val() + " * 1.0)";
    }else{
        <%'計算項目が入力値以外の場合 %>
        return "([" + jCalcName + "] * 1.0)";
    }

}

<%
'************************************************************************
'*	Javascript関数名: asjSave_ConfigFormula
'*	機能概要		: 設定ボタン押下時の処理
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjSave_ConfigFormula() {

    var xIdx;
    var xLeftCnt = 0;
    var xRightCnt = 0;
    var xWkFormula = "";
    var xSerachIdx = 0;
	var xIdx2 = 0;

	<%'入力チェック%>
	if(!asjInput_Check()){
        switch ($("#hidConfigFormulaErrNo").val() - 0) {
        case 1:     <%'計算項目１を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "計算項目１"));
		    $("#selConfigFormulaLayerMeisai_CalcName1").get()[0].focus();
		    break;

        case 2:     <%'計算項目２を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "計算項目２"));
		    $("#selConfigFormulaLayerMeisai_CalcName2").get()[0].focus();
		    break;

        case 3:     <%'計算項目３を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "計算項目３"));
		    $("#selConfigFormulaLayerMeisai_CalcName3").get()[0].focus();
		    break;

        case 4:     <%'計算項目４を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "計算項目４"));
		    $("#selConfigFormulaLayerMeisai_CalcName4").get()[0].focus();
		    break;

        case 5:
		    alert("値を入力してください。");
		    $("#txtConfigFormulaLayerMeisai_Input1").get()[0].focus();
		    break;

        case 6:
		    alert("値を入力してください。");
		    $("#txtConfigFormulaLayerMeisai_Input2").get()[0].focus();
		    break;

        case 7:
		    alert("値を入力してください。");
		    $("#txtConfigFormulaLayerMeisai_Input3").get()[0].focus();
		    break;

        case 8:
		    alert("値を入力してください。");
		    $("#txtConfigFormulaLayerMeisai_Input4").get()[0].focus();
		    break;

        case 9:
		    alert("値を入力してください。");
		    $("#txtConfigFormulaLayerMeisai_Input5").get()[0].focus();
		    break;

	    }
		return false;
    }

	<%'入力値のチェック%>
	for (xIdx = 1; xIdx <= 5; xIdx++) {
	    if($("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
	        <%'計算項目が"(入力値)"の場合 %>
	        <%'桁数・数値チェック %>
	        if (!cfValidateIsNumeric2_ById("txtConfigFormulaLayerMeisai_Input" + xIdx, 7, 2)) {
		        return false;
	        }
		    <%'1以上チェック%>
		    if ($("#txtConfigFormulaLayerMeisai_Input" + xIdx).val() - 0 < 0.01){
			    alert( "0より大きい数値を入力してください。");
			    $("#txtConfigFormulaLayerMeisai_Input" + xIdx).focus();
			    return false;
		    }
	    }
    }

	<%'左右の括弧の数をチェック%>
	xLeftCnt = ($("#idConfigFormulaLayerMeisai_Formula").val().match(/\(/g)||[]).length;
	xRightCnt = ($("#idConfigFormulaLayerMeisai_Formula").val().match(/\)/g)||[]).length;
	
	if(xLeftCnt != xRightCnt){
	    alert("左右の括弧の数が正しくありません。");
	    $("#selConfigFormulaLayerMeisai_LeftKakko1").focus();
	    return false;
	}

	<%'左右の括弧の整合性をチェック%>
	var xFomulaLen = 0;
	var xWkVal;
	
	xRightCnt = 0;
	xLeftCnt = 0;
	
	xFomulaLen = $("#idConfigFormulaLayerMeisai_Formula").val().length
	
	for (xIdx = 0; xIdx <= xFomulaLen; xIdx++) {
	    xWkVal = $("#idConfigFormulaLayerMeisai_Formula").val().charAt(xIdx)
        if (xWkVal == "("){
            xLeftCnt = xLeftCnt + 1;
        }
        
        if (xWkVal == ")"){
            xRightCnt = xRightCnt + 1;
            if(xRightCnt > xLeftCnt){
	            alert("括弧の指定が正しくありません。");
	            $("#selConfigFormulaLayerMeisai_LeftKakko1").focus();
	            return false;
            }
        }
    }

	<%'値引継%>
	var xIdx = $("#hidConfigFormulaLayerMeisai_Index").val();
	$("#hidCalcName1_" + xIdx).val("");
	$("#hidCalcName2_" + xIdx).val("");
	$("#hidCalcName3_" + xIdx).val("");
	$("#hidCalcName4_" + xIdx).val("");
	$("#hidCalcName5_" + xIdx).val("");
	$("#hidOperater1_" + xIdx).val(1);
	$("#hidOperater2_" + xIdx).val(1);
	$("#hidOperater3_" + xIdx).val(1);
	$("#hidOperater4_" + xIdx).val(1);
	$("#hidLeftKakko1_" + xIdx).val(0);
	$("#hidLeftKakko2_" + xIdx).val(0);
	$("#hidLeftKakko3_" + xIdx).val(0);
	$("#hidLeftKakko4_" + xIdx).val(0);
	$("#hidRightKakko2_" + xIdx).val(0);
	$("#hidRightKakko3_" + xIdx).val(0);
	$("#hidRightKakko4_" + xIdx).val(0);
	$("#hidRightKakko5_" + xIdx).val(0);
	$("#hidCalcInput1_" + xIdx).val(0);
	$("#hidCalcInput2_" + xIdx).val(0);
	$("#hidCalcInput3_" + xIdx).val(0);
	$("#hidCalcInput4_" + xIdx).val(0);
	$("#hidCalcInput5_" + xIdx).val(0);
	$("#hidFormula_" + xIdx).val("");
	
	if ($("#selConfigFormulaLayerMeisai_CalcName1").val() != "") {
		$("#hidCalcName1_" + xIdx).val($("#selConfigFormulaLayerMeisai_CalcName1").val());
    	if ($("#selConfigFormulaLayerMeisai_CalcName1").val() == "<%=P_CON_LABEL_INPUT %>") {
    	    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidCalcInput1_" + xIdx).val($("#txtConfigFormulaLayerMeisai_Input1").val());
	    }
        $("#hidLeftKakko1_" + xIdx).val($("#selConfigFormulaLayerMeisai_LeftKakko1").val());
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName2").val() != "") {
		$("#hidCalcName2_" + xIdx).val($("#selConfigFormulaLayerMeisai_CalcName2").val());
    	if ($("#selConfigFormulaLayerMeisai_CalcName2").val() == "<%=P_CON_LABEL_INPUT %>") {
    	    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidCalcInput2_" + xIdx).val($("#txtConfigFormulaLayerMeisai_Input2").val());
	    }
        $("#hidOperater1_" + xIdx).val($("#selConfigFormulaLayerMeisai_Operater1").val());
        $("#hidLeftKakko2_" + xIdx).val($("#selConfigFormulaLayerMeisai_LeftKakko2").val());
        $("#hidRightKakko2_" + xIdx).val($("#selConfigFormulaLayerMeisai_RightKakko2").val());
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName3").val() != "") {
		$("#hidCalcName3_" + xIdx).val($("#selConfigFormulaLayerMeisai_CalcName3").val());
    	if ($("#selConfigFormulaLayerMeisai_CalcName3").val() == "<%=P_CON_LABEL_INPUT %>") {
    	    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidCalcInput3_" + xIdx).val($("#txtConfigFormulaLayerMeisai_Input3").val());
	    }
        $("#hidOperater2_" + xIdx).val($("#selConfigFormulaLayerMeisai_Operater2").val());
        $("#hidLeftKakko3_" + xIdx).val($("#selConfigFormulaLayerMeisai_LeftKakko3").val());
        $("#hidRightKakko3_" + xIdx).val($("#selConfigFormulaLayerMeisai_RightKakko3").val());
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName4").val() != "") {
		$("#hidCalcName4_" + xIdx).val($("#selConfigFormulaLayerMeisai_CalcName4").val());
    	if ($("#selConfigFormulaLayerMeisai_CalcName4").val() == "<%=P_CON_LABEL_INPUT %>") {
    	    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidCalcInput4_" + xIdx).val($("#txtConfigFormulaLayerMeisai_Input4").val());
	    }
        $("#hidOperater3_" + xIdx).val($("#selConfigFormulaLayerMeisai_Operater3").val());
        $("#hidLeftKakko4_" + xIdx).val($("#selConfigFormulaLayerMeisai_LeftKakko4").val());
        $("#hidRightKakko4_" + xIdx).val($("#selConfigFormulaLayerMeisai_RightKakko4").val());
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
		$("#hidCalcName5_" + xIdx).val($("#selConfigFormulaLayerMeisai_CalcName5").val());
    	if ($("#selConfigFormulaLayerMeisai_CalcName5").val() == "<%=P_CON_LABEL_INPUT %>") {
    	    <%'計算項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidCalcInput5_" + xIdx).val($("#txtConfigFormulaLayerMeisai_Input5").val());
	    }
        $("#hidOperater4_" + xIdx).val($("#selConfigFormulaLayerMeisai_Operater4").val());
        $("#hidRightKakko5_" + xIdx).val($("#selConfigFormulaLayerMeisai_RightKakko5").val());
	}
    
	xRightCnt = 0;
	xLeftCnt = 0;

   <%'除算の後の計算項目にNULLIF()で0除算エラーを回避する %>    
    xWkFormula = $("#idConfigFormulaLayerMeisai_Formula").val();
    xWkFormula = xWkFormula.replace(/÷ /g,"÷ NULLIF(");
    xSerachIdx = xWkFormula.lastIndexOf("NULLIF(");
    
    while (xSerachIdx != -1){
        for(xIdx2 = xSerachIdx + 7; xIdx2 <= xWkFormula.length; xIdx2++){
            <%'対応する括弧を検索%>
            if(xWkFormula.charAt(xIdx2) == "("){
                xLeftCnt = xLeftCnt + 1;
            }else if(xWkFormula.charAt(xIdx2) == ")"){
                xLeftCnt = xLeftCnt - 1;
            }
            
            if(xLeftCnt == 0){
                <%'対応する括弧が見つかれば括弧を閉じる %>
                xWkFormula = _rep(xWkFormula, xIdx2, "), 0)");
                xSerachIdx = xWkFormula.lastIndexOf("NULLIF(", xSerachIdx - 1);
                break;
            }
        }
    }    
    
    <%'演算子を編集して値を引き継ぐ %>
    xWkFormula = xWkFormula.replace(/＋/g, "+")
    xWkFormula = xWkFormula.replace(/－/g, "-")
    xWkFormula = xWkFormula.replace(/×/g, "*")
    xWkFormula = xWkFormula.replace(/÷/g, "/")
	$("#hidFormula_" + xIdx).val(xWkFormula);

	var xMessage = "計算式を一時保存しました。"
	if ($("#idConfigFormulaLayerMeisai_HeadColName").html() != "") {
		xMessage = "ヘッダ項目名：" + $("#idConfigFormulaLayerMeisai_HeadColName").html() + "　" + xMessage;
	}
	$("#spanJyokenMessage").html(xMessage);
	$("#idMessageBlock").show();
	
	cfClosePopup();
	return true;
}

// 指定位置の文字列を置換する
function _rep(text,n,value){
 return text.substr(0, n) + value + text.substr(n+1);
}
<%
'************************************************************************
'*	Javascript関数名: asjInput_Check
'*	機能概要		: 計算項目追加レイヤーの入力チェック処理
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjInput_Check() {

    <%'計算項目設定不正チェック %>
	if ($("#selConfigFormulaLayerMeisai_CalcName2").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName3").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName4").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
		if ($("#selConfigFormulaLayerMeisai_CalcName1").val() == "") {
			$("#hidConfigFormulaErrNo").val(1);     <%'計算項目１を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName3").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName4").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
		if ($("#selConfigFormulaLayerMeisai_CalcName2").val() == "") {
			$("#hidConfigFormulaErrNo").val(2);     <%'計算項目２を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName4").val() != ""
	 || $("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
		if ($("#selConfigFormulaLayerMeisai_CalcName3").val() == "") {
			$("#hidConfigFormulaErrNo").val(3);     <%'計算項目３を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
		if ($("#selConfigFormulaLayerMeisai_CalcName4").val() == "") {
			$("#hidConfigFormulaErrNo").val(4);     <%'計算項目４を選択してください。%>
			return false;
		}
	}

    <%'計算入力値の未入力チェック %>
	if ($("#selConfigFormulaLayerMeisai_CalcName1").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigFormulaLayerMeisai_Input1").val()) == "") {
		$("#hidConfigFormulaErrNo").val(5);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName2").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigFormulaLayerMeisai_Input2").val()) == "") {
		$("#hidConfigFormulaErrNo").val(6);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName3").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigFormulaLayerMeisai_Input3").val()) == "") {
		$("#hidConfigFormulaErrNo").val(7);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName4").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigFormulaLayerMeisai_Input4").val()) == "") {
		$("#hidConfigFormulaErrNo").val(8);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigFormulaLayerMeisai_CalcName5").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigFormulaLayerMeisai_Input5").val()) == "") {
		$("#hidConfigFormulaErrNo").val(9);     <%'値を入力してください。%>
		return false;
	}

    <%'計算項目設定数を取得 %>
	if ($("#selConfigFormulaLayerMeisai_CalcName5").val() != "") {
        agCalcNameCnt = 5;
    }else if($("#selConfigFormulaLayerMeisai_CalcName4").val() != "") {
        agCalcNameCnt = 4;
    }else if($("#selConfigFormulaLayerMeisai_CalcName3").val() != "") {
        agCalcNameCnt = 3;
    }else if($("#selConfigFormulaLayerMeisai_CalcName2").val() != "") {
        agCalcNameCnt = 2;
    }else if($("#selConfigFormulaLayerMeisai_CalcName1").val() != "") {
        agCalcNameCnt = 1;
    }

	return true;

}

<%
'************************************************************************
'*	Javascript関数名: asjOpenPopup_ConfigString
'*	機能概要		: 文字列設定ボタン押下時の処理
'*	引数			: vIdx：対象INDEX
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjOpenPopup_ConfigString(vIdx) {

	var xSelIdx;

	$("#spanJyokenMessage").html("");
	$("#idMessageBlock").hide();
	<%'項目初期化 %>
	$("#selConfigStringLayerMeisai_StrName1").val("");
	$("#selConfigStringLayerMeisai_StrName2").val("");
	$("#selConfigStringLayerMeisai_StrName3").val("");
	$("#selConfigStringLayerMeisai_StrName4").val("");
	$("#selConfigStringLayerMeisai_StrName5").val("");
    $("#txtConfigStringLayerMeisai_Input1").val("");
    $("#txtConfigStringLayerMeisai_Input2").val("");
    $("#txtConfigStringLayerMeisai_Input3").val("");
    $("#txtConfigStringLayerMeisai_Input4").val("");
    $("#txtConfigStringLayerMeisai_Input5").val("");
    $("#txtConfigStringLayerMeisai_Input1").prop("disabled", true);
    $("#txtConfigStringLayerMeisai_Input1").addClass("txtDisabled");
    $("#txtConfigStringLayerMeisai_Input2").prop("disabled", true);
    $("#txtConfigStringLayerMeisai_Input2").addClass("txtDisabled");
    $("#txtConfigStringLayerMeisai_Input3").prop("disabled", true);
    $("#txtConfigStringLayerMeisai_Input3").addClass("txtDisabled");
    $("#txtConfigStringLayerMeisai_Input4").prop("disabled", true);
    $("#txtConfigStringLayerMeisai_Input4").addClass("txtDisabled");
    $("#txtConfigStringLayerMeisai_Input5").prop("disabled", true);
    $("#txtConfigStringLayerMeisai_Input5").addClass("txtDisabled");
    $("#selConfigStringLayerMeisai_StrFormat1").val(0);
    $("#selConfigStringLayerMeisai_StrFormat2").val(0);
    $("#selConfigStringLayerMeisai_StrFormat3").val(0);
    $("#selConfigStringLayerMeisai_StrFormat4").val(0);
    $("#selConfigStringLayerMeisai_StrFormat5").val(0);	
	
	$("#hidConfigStringLayerMeisai_Index").val(vIdx);
	$("#idConfigStringLayerMeisai_HeadColName").html($("#txtHeadColName_" + vIdx).val());
	
	if ($("#hidStrName1_" + vIdx).val() != "") {
		$("#selConfigStringLayerMeisai_StrName1").val($("#hidStrName1_" + vIdx).val());
		xSelIdx = $("#selConfigStringLayerMeisai_StrName1").prop("selectedIndex");
		if ($("#hidStringItem_" + xSelIdx).val() == "1") {
			$("#selConfigStringLayerMeisai_StrFormat1").prop("disabled", false);	
			$("#selConfigStringLayerMeisai_StrFormat1").val($("#hidStrFormat1_" + vIdx).val());		
		}else{
			$("#selConfigStringLayerMeisai_StrFormat1").prop("disabled", true);	
		}

		if($("#hidStrName1_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#hidStrName1_" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigStringLayerMeisai_Input1").prop("disabled", false);
            $("#txtConfigStringLayerMeisai_Input1").removeClass("txtDisabled");
			$("#txtConfigStringLayerMeisai_Input1").val($("#hidStrInput1_" + vIdx).val());
        }

	}
	if ($("#hidStrName2_" + vIdx).val() != "") {
		$("#selConfigStringLayerMeisai_StrName2").val($("#hidStrName2_" + vIdx).val());
		xSelIdx = $("#selConfigStringLayerMeisai_StrName2").prop("selectedIndex");
		if ($("#hidStringItem_" + xSelIdx).val() == "1") {
			$("#selConfigStringLayerMeisai_StrFormat2").prop("disabled", false);	
			$("#selConfigStringLayerMeisai_StrFormat2").val($("#hidStrFormat2_" + vIdx).val());		
		}else{
			$("#selConfigStringLayerMeisai_StrFormat2").prop("disabled", true);	
		}

		if($("#hidStrName2_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#hidStrName2_" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigStringLayerMeisai_Input2").prop("disabled", false);
            $("#txtConfigStringLayerMeisai_Input2").removeClass("txtDisabled");
			$("#txtConfigStringLayerMeisai_Input2").val($("#hidStrInput2_" + vIdx).val());
        }
	}
	if ($("#hidStrName3_" + vIdx).val() != "") {
		$("#selConfigStringLayerMeisai_StrName3").val($("#hidStrName3_" + vIdx).val());
		xSelIdx = $("#selConfigStringLayerMeisai_StrName3").prop("selectedIndex");
		if ($("#hidStringItem_" + xSelIdx).val() == "1") {
			$("#selConfigStringLayerMeisai_StrFormat3").prop("disabled", false);	
			$("#selConfigStringLayerMeisai_StrFormat3").val($("#hidStrFormat3_" + vIdx).val());		
		}else{
			$("#selConfigStringLayerMeisai_StrFormat3").prop("disabled", true);	
		}

		if($("#hidStrName3_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#hidStrName3_" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigStringLayerMeisai_Input3").prop("disabled", false);
            $("#txtConfigStringLayerMeisai_Input3").removeClass("txtDisabled");
			$("#txtConfigStringLayerMeisai_Input3").val($("#hidStrInput3_" + vIdx).val());
        }
	}
	if ($("#hidStrName4_" + vIdx).val() != "") {
		$("#selConfigStringLayerMeisai_StrName4").val($("#hidStrName4_" + vIdx).val());
		xSelIdx = $("#selConfigStringLayerMeisai_StrName4").prop("selectedIndex");
		if ($("#hidStringItem_" + xSelIdx).val() == "1") {
			$("#selConfigStringLayerMeisai_StrFormat4").prop("disabled", false);	
			$("#selConfigStringLayerMeisai_StrFormat4").val($("#hidStrFormat4_" + vIdx).val());		
		}else{
			$("#selConfigStringLayerMeisai_StrFormat4").prop("disabled", true);	
		}

		if($("#hidStrName4_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#hidStrName4_" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigStringLayerMeisai_Input4").prop("disabled", false);
            $("#txtConfigStringLayerMeisai_Input4").removeClass("txtDisabled");
			$("#txtConfigStringLayerMeisai_Input4").val($("#hidStrInput4_" + vIdx).val());
        }
	}
	if ($("#hidStrName5_" + vIdx).val() != "") {
		$("#selConfigStringLayerMeisai_StrName5").val($("#hidStrName5_" + vIdx).val());
		xSelIdx = $("#selConfigStringLayerMeisai_StrName5").prop("selectedIndex");
		if ($("#hidStringItem_" + xSelIdx).val() == "1") {
			$("#selConfigStringLayerMeisai_StrFormat5").prop("disabled", false);	
			$("#selConfigStringLayerMeisai_StrFormat5").val($("#hidStrFormat5_" + vIdx).val());		
		}else{
			$("#selConfigStringLayerMeisai_StrFormat5").prop("disabled", true);	
		}

		if($("#hidStrName5_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#hidStrName5_" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigStringLayerMeisai_Input5").prop("disabled", false);
            $("#txtConfigStringLayerMeisai_Input5").removeClass("txtDisabled");
			$("#txtConfigStringLayerMeisai_Input5").val($("#hidStrInput5_" + vIdx).val());
        }
	}
	asjFormatString_ConfigString();
	cfOpenPopup("divConfigStringLayer", (document.documentElement.scrollTop || document.body.scrollTop), 620);
}

<%
'************************************************************************
'*	Javascript関数名: asjTxtDisabled_String
'*	機能概要		: 入力値項目の活性・非活性処理
'*	引数			: vObj:イベント発生オブジェクト
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjTxtDisabled_String(vObj){

    <%'イベント発生のインデックス取得%>
    var xIdx = vObj.id.slice(-1);

    if($("#selConfigStringLayerMeisai_StrName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName" + xIdx).val() == "<%=P_CON_LABEL_SPACE %>" ){
        <%'「(入力値)」、「(半角ｽﾍﾟｰｽ)」が選択された場合、入力項目を活性化%>
		$("#txtConfigStringLayerMeisai_Input" + xIdx).prop("disabled", false);
		$("#txtConfigStringLayerMeisai_Input" + xIdx).removeClass("txtDisabled");
    }else{
        <%'「(入力値)」、「(半角ｽﾍﾟｰｽ)」以外が選択された場合、入力項目を非活性化%>
		$("#txtConfigStringLayerMeisai_Input" + xIdx).prop("disabled", true);
		$("#txtConfigStringLayerMeisai_Input" + xIdx).addClass("txtDisabled");
    }
	var xSelIdx = $("#selConfigStringLayerMeisai_StrName" + xIdx).prop("selectedIndex");
	if ($("#hidStringItem_" + xSelIdx).val() == "1") {
		$("#selConfigStringLayerMeisai_StrFormat" + xIdx).prop("disabled", false);			
	}else{
		$("#selConfigStringLayerMeisai_StrFormat" + xIdx).prop("disabled", true);	
	}
}


<%
'************************************************************************
'*	Javascript関数名: asjFormatString_ConfigString
'*	機能概要		: 文字列再編集処理
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjFormatString_ConfigString() {
	var xHeadColName = "";
	var xString = "";      <%'表示用文字列の格納変数 %>
	var xStringVal = "";   <%'値引継・入力チェック用計算式の格納変数 %>
	
	if ($("#idConfigStringLayerMeisai_HeadColName").html() != "") {
		xHeadColName = $("#idConfigStringLayerMeisai_HeadColName").html();
	}
	
    if (asjChkSelectInput_String(1)) {
	    xString = xString + asjGetInput_String(1);
	    if (asjChkSelectInput_String(2)) {
		    xString = xString + asjGetInput_String(2);

		    if (asjChkSelectInput_String(3)) {
		        xString = xString + asjGetInput_String(3);

			    if (asjChkSelectInput_String(4)) {
		            xString = xString + asjGetInput_String(4);

				    if (asjChkSelectInput_String(5)) {
		                xString = xString + asjGetInput_String(5);
				    }
			    }
		    }
	    }
    }

	$("#idConfigStringLayerMeisai_String").html(xString); <%'表示用 %>
	$("#idConfigStringLayerMeisai_String").val(xStringVal);              <%'値引継・入力チェック用 %>
}

<%
'************************************************************************
'*	Javascript関数名: asjChkSelectInput_String
'*	機能概要		: 入力値の必須チェック
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjChkSelectInput_String(vIdx) {

    if($("#selConfigStringLayerMeisai_StrName" + vIdx).val() != ""){
        if($("#selConfigStringLayerMeisai_StrName" + vIdx).val() != "<%=P_CON_LABEL_INPUT %>" && $("#selConfigStringLayerMeisai_StrName" + vIdx).val() != "<%=P_CON_LABEL_SPACE %>"){
            <%'文字列項目が「(入力値)」、「(半角ｽﾍﾟｰｽ)」以外で選択されている %>
            return true;
        }else{
            if($.trim($("#txtConfigStringLayerMeisai_Input" + vIdx).val()) != ""){
                <%'文字列項目が「(入力値)」、「(半角ｽﾍﾟｰｽ)」で選択されており、入力値が入力されている %>
                return true;
            }
        }
    }
    return false;
}

<%
'************************************************************************
'*	Javascript関数名: asjGetInput_String
'*	機能概要		: 文字列項目取得処理
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjGetInput_String(vIdx) {
	<%'文字列項目で"(入力値)"が選択されている場合は入力値を取得 %>
	if($("#selConfigStringLayerMeisai_StrName" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		return $("#txtConfigStringLayerMeisai_Input" + vIdx).val();
	}else if($("#selConfigStringLayerMeisai_StrName" + vIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
		if (isFinite($("#txtConfigStringLayerMeisai_Input" + vIdx).val()) && $("#txtConfigStringLayerMeisai_Input" + vIdx).val() < 10){
			var xStr = "";
			for(var xIdx = 0; xIdx < $("#txtConfigStringLayerMeisai_Input" + vIdx).val(); xIdx++) {
				xStr = xStr + "&nbsp;";
			}
			return xStr;
		} else {
				return "";
		}
    }else{
		return $("#selConfigStringLayerMeisai_StrName" + vIdx).val()
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjSave_ConfigString
'*	機能概要		: 設定ボタン押下時の処理(文字列レイヤ)
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjSave_ConfigString() {

    var xIdx;
    var xLeftCnt = 0;
    var xRightCnt = 0;
    var xWkFormula = "";
    var xSerachIdx = 0;
	var xIdx2 = 0;

	<%'入力チェック%>
	if(!asjInput_Check_String()){
        switch ($("#hidConfigStringErrNo").val() - 0) {
        case 1:     <%'文字列項目１を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "文字列項目１"));
		    $("#selConfigStringLayerMeisai_StrName1").get()[0].focus();
		    break;

        case 2:     <%'文字列項目２を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "文字列項目２"));
		    $("#selConfigStringLayerMeisai_StrName2").get()[0].focus();
		    break;

        case 3:     <%'文字列項目３を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "文字列項目３"));
		    $("#selConfigStringLayerMeisai_StrName3").get()[0].focus();
		    break;

        case 4:     <%'文字列項目４を選択してください。%>
		    alert(cfReplaceMessage(MSG_ERR001, "文字列項目４"));
		    $("#selConfigStringLayerMeisai_StrName4").get()[0].focus();
		    break;

        case 5:
		    alert("値を入力してください。");
		    $("#txtConfigStringLayerMeisai_Input1").get()[0].focus();
		    break;

        case 6:
		    alert("値を入力してください。");
		    $("#txtConfigStringLayerMeisai_Input2").get()[0].focus();
		    break;

        case 7:
		    alert("値を入力してください。");
		    $("#txtConfigStringLayerMeisai_Input3").get()[0].focus();
		    break;

        case 8:
		    alert("値を入力してください。");
		    $("#txtConfigStringLayerMeisai_Input4").get()[0].focus();
		    break;

        case 9:
		    alert("値を入力してください。");
		    $("#txtConfigStringLayerMeisai_Input5").get()[0].focus();
		    break;

	    }
		return false;
    }

	<%'入力値のチェック%>
	for (xIdx = 1; xIdx <= 5; xIdx++) {
	    if($("#selConfigStringLayerMeisai_StrName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName" + xIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
	        <%'文字列項目が"(入力値)、(半角ｽﾍﾟｰｽ)"の場合 %>
			<%'必須チェック %>
			if(!cfValidateIsBlank_ById("txtConfigStringLayerMeisai_Input" + xIdx,"入力値")) {
				csFocus($("#txtConfigStringLayerMeisai_Input" + xIdx));
				return false;
			}	
			<%'桁数チェック %>
		    if(!cfValidateZenkakuLength_ById("txtConfigStringLayerMeisai_Input" + xIdx,30)) {
				return false;
			}
			if($("#selConfigStringLayerMeisai_StrName" + xIdx).val() == "<%=P_CON_LABEL_SPACE %>"){
				<%'文字列項目が"(半角ｽﾍﾟｰｽ)"の場合 %>
				<%'数値チェック %>
				if(!cfValidateIsNumeric2_ById("txtConfigStringLayerMeisai_Input" + xIdx, 1, 0)){
					return false;
				}				
				<%'正数チェック %>
				if($("#txtConfigStringLayerMeisai_Input" + xIdx).val() < 1){
					alert("1以上を入力してください。");
					csFocus($("#txtConfigStringLayerMeisai_Input" + xIdx));
					return false;
				} 
			}
	    }
    }


	<%'値引継%>
	var xIdx = $("#hidConfigStringLayerMeisai_Index").val();
	$("#hidStrName1_" + xIdx).val("");
	$("#hidStrName2_" + xIdx).val("");
	$("#hidStrName3_" + xIdx).val("");
	$("#hidStrName4_" + xIdx).val("");
	$("#hidStrName5_" + xIdx).val("");
	$("#hidStrInput1_" + xIdx).val("");
	$("#hidStrInput2_" + xIdx).val("");
	$("#hidStrInput3_" + xIdx).val("");
	$("#hidStrInput4_" + xIdx).val("");
	$("#hidStrInput5_" + xIdx).val("");
	$("#hidStrFormat1_" + xIdx).val(0);
	$("#hidStrFormat2_" + xIdx).val(0);
	$("#hidStrFormat3_" + xIdx).val(0);
	$("#hidStrFormat4_" + xIdx).val(0);
	$("#hidStrFormat5_" + xIdx).val(0);
	
	$("#hidStr_" + xIdx).val("");
	
	if ($("#selConfigStringLayerMeisai_StrName1").val() != "") {
		$("#hidStrName1_" + xIdx).val($("#selConfigStringLayerMeisai_StrName1").val());
		$("#hidStrFormat1_" + xIdx).val($("#selConfigStringLayerMeisai_StrFormat1").val());
    	if ($("#selConfigStringLayerMeisai_StrName1").val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName1").val() == "<%=P_CON_LABEL_SPACE %>") {
    	    <%'文字列項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidStrInput1_" + xIdx).val($("#txtConfigStringLayerMeisai_Input1").val());		
	    }
	}
	if ($("#selConfigStringLayerMeisai_StrName2").val() != "") {
		$("#hidStrName2_" + xIdx).val($("#selConfigStringLayerMeisai_StrName2").val());
		$("#hidStrFormat2_" + xIdx).val($("#selConfigStringLayerMeisai_StrFormat2").val());
    	if ($("#selConfigStringLayerMeisai_StrName2").val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName2").val() == "<%=P_CON_LABEL_SPACE %>") {
    	    <%'文字列項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidStrInput2_" + xIdx).val($("#txtConfigStringLayerMeisai_Input2").val());
	    }
	}
	if ($("#selConfigStringLayerMeisai_StrName3").val() != "") {
		$("#hidStrName3_" + xIdx).val($("#selConfigStringLayerMeisai_StrName3").val());
		$("#hidStrFormat3_" + xIdx).val($("#selConfigStringLayerMeisai_StrFormat3").val());		
    	if ($("#selConfigStringLayerMeisai_StrName3").val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName3").val() == "<%=P_CON_LABEL_SPACE %>") {
    	    <%'文字列項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidStrInput3_" + xIdx).val($("#txtConfigStringLayerMeisai_Input3").val());	
	    }
	}
	if ($("#selConfigStringLayerMeisai_StrName4").val() != "") {
		$("#hidStrName4_" + xIdx).val($("#selConfigStringLayerMeisai_StrName4").val());
		$("#hidStrFormat4_" + xIdx).val($("#selConfigStringLayerMeisai_StrFormat4").val());
    	if ($("#selConfigStringLayerMeisai_StrName4").val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName4").val() == "<%=P_CON_LABEL_SPACE %>") {
    	    <%'文字列項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidStrInput4_" + xIdx).val($("#txtConfigStringLayerMeisai_Input4").val());
	    }
	}
	if ($("#selConfigStringLayerMeisai_StrName5").val() != "") {
		$("#hidStrName5_" + xIdx).val($("#selConfigStringLayerMeisai_StrName5").val());
		$("#hidStrFormat5_" + xIdx).val($("#selConfigStringLayerMeisai_StrFormat5").val());
    	if ($("#selConfigStringLayerMeisai_StrName5").val() == "<%=P_CON_LABEL_INPUT %>" || $("#selConfigStringLayerMeisai_StrName5").val() == "<%=P_CON_LABEL_SPACE %>") {
    	    <%'文字列項目が"(入力値)"の場合のみ入力値を引き継ぐ%>
	        $("#hidStrInput5_" + xIdx).val($("#txtConfigStringLayerMeisai_Input5").val());
	    }
	}
    

	var xMessage = "文字列を一時保存しました。"
	if ($("#idConfigStringLayerMeisai_HeadColName").html() != "") {
		xMessage = "ヘッダ項目名：" + $("#idConfigStringLayerMeisai_HeadColName").html() + "　" + xMessage;
	}
	$("#spanJyokenMessage").html(xMessage);
	$("#idMessageBlock").show();
	
	cfClosePopup();
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjInput_Check_String
'*	機能概要		: 文字列項目追加レイヤーの入力チェック処理
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjInput_Check_String() {

    <%'文字列項目設定不正チェック %>
	if ($("#selConfigStringLayerMeisai_StrName2").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName3").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName4").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName5").val() != "") {
		if ($("#selConfigStringLayerMeisai_StrName1").val() == "") {
			$("#hidConfigStringErrNo").val(1);     <%'文字列項目１を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigStringLayerMeisai_StrName3").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName4").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName5").val() != "") {
		if ($("#selConfigStringLayerMeisai_StrName2").val() == "") {
			$("#hidConfigStringErrNo").val(2);     <%'文字列項目２を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigStringLayerMeisai_StrName4").val() != ""
	 || $("#selConfigStringLayerMeisai_StrName5").val() != "") {
		if ($("#selConfigStringLayerMeisai_StrName3").val() == "") {
			$("#hidConfigStringErrNo").val(3);     <%'文字列項目３を選択してください。%>
			return false;
		}
	}
	if ($("#selConfigStringLayerMeisai_StrName5").val() != "") {
		if ($("#selConfigStringLayerMeisai_StrName4").val() == "") {
			$("#hidConfigStringErrNo").val(4);     <%'文字列項目４を選択してください。%>
			return false;
		}
	}

    <%'計算入力値の未入力チェック %>
	if ($("#selConfigStringLayerMeisai_StrName1").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigStringLayerMeisai_Input1").val()) == "") {
		$("#hidConfigStringErrNo").val(5);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigStringLayerMeisai_StrName2").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigStringLayerMeisai_Input2").val()) == "") {
		$("#hidConfigStringErrNo").val(6);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigStringLayerMeisai_StrName3").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigStringLayerMeisai_Input3").val()) == "") {
		$("#hidConfigStringErrNo").val(7);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigStringLayerMeisai_StrName4").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigStringLayerMeisai_Input4").val()) == "") {
		$("#hidConfigStringErrNo").val(8);     <%'値を入力してください。%>
		return false;
	}
	if ($("#selConfigStringLayerMeisai_StrName5").val() == "<%=P_CON_LABEL_INPUT %>" && $.trim($("#txtConfigStringLayerMeisai_Input5").val()) == "") {
		$("#hidConfigStringErrNo").val(9);     <%'値を入力してください。%>
		return false;
	}

    <%'計算項目設定数を取得 %>
	if ($("#selConfigStringLayerMeisai_StrName5").val() != "") {
        agStrNameCnt = 5;
    }else if($("#selConfigStringLayerMeisai_StrName4").val() != "") {
        agStrNameCnt = 4;
    }else if($("#selConfigStringLayerMeisai_StrName3").val() != "") {
        agStrNameCnt = 3;
    }else if($("#selConfigStringLayerMeisai_StrName2").val() != "") {
        agStrNameCnt = 2;
    }else if($("#selConfigStringLayerMeisai_StrName1").val() != "") {
        agStrNameCnt = 1;
    }

	return true;

}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigOutput
'*	機能概要		: 小数変更時処理
'*	引数			: vIdx：行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeScale(vIdx) {
	var xVal = $("#txtColScale_" + vIdx).val();
	if (xVal == null) {
		return false;
	}
	xVal = parseInt(xVal) + 1;
	if (1 <= xVal && xVal <= 5) {
		$("#selHasuKetasu_" + vIdx).val(xVal);
		if ($("#selHasuShoriKbn_" + vIdx).val() == 0) {
			$("#selHasuShoriKbn_" + vIdx).val(2);
		}
	}  else {
		$("#selHasuKetasu_" + vIdx).val(0);
		$("#selHasuShoriKbn_" + vIdx).val(0);
	}

}

<%
'************************************************************************
'*	Javascript関数名: asjGoStep4
'*	機能概要		: 定期出力設定ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjGoStep4() {
	if (!asjCheckUpdate(true)) {
		return false;
	}

	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 4;
	frmMain.submit();
	return true;	
}
<%
	End If

	If vStep = 4 Then
'************************************************************************
'*	機能概要		: 初期処理
'*	更新履歴		: Rev 12.5.9  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加に対応（商奉行対応） by 吉村
'************************************************************************
%>
$(function(){
	<%'『実施する』or『実施しない』押下処理(ステップ４)'%>
	$("input[name=rdoDLOutput]").change(function(){
		asChangeOutputMode($(this).val());
    })	

    <%'出力間隔選択処理(ステップ４)'%>
	$("input[name=rdoOutputSpan]").change(function(){
		asChangeOutputSpan($(this).val());
    })
    
	<%'抽出区分選択処理(ステップ４)'%>
	$("input[name=rdoChushutsuKbn]").change(function(){
		asChangeChushutsuKbn($("input[name=rdoChushutsuKbn]:checked").val());
		asChangeFileName();
    })    

    $("input[name=rdoFileKbn]").change(function(){
		asChangeFileName();
    })

    $("input[name=rdoTenpoKbn]").change(function(){
		asChangeFileName();
    })
	asChangeOutputMode($("input[name=rdoDLOutput]:checked").val());
	asChangeTargetDate();
	asChangeFileName();
})
<%
'************************************************************************
'*	Javascript関数名: asjBackTStep3
'*	機能概要		:戻るボタン押下時の処理(ステップ4→ステップ3)
'*	引数			: なし
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>

function asjBackToStep3() {

	<%'入力チェック' %>
	if (!asCheckStep4()) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 3;
	frmMain.hidBackFlg.value = 1;
	frmMain.submit();
	return true;		
}

<%
'************************************************************************
'*	Javascript関数名: asjGoStep5
'*	機能概要		: 条件設定画面ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asjGoStep5() {

	<%'入力チェック' %>
	if (!asCheckStep4()) {
		return false;
	}

	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 5;
	frmMain.hidBackFlg.value = 0;
	frmMain.submit();	
	
}

<%
'************************************************************************
'*	Javascript関数名: asChangeOutputMode
'*	機能概要		: 定期出力是非選択時の表示制御
'*	引数			: vVal：実施しない  : 0
'*                  :       実施する    : 1
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'************************************************************************
%>
function asChangeOutputMode(vVal) {

  
	if (vVal == 0) {
	    asChangeOutputSpan($("input[name=rdoOutputSpan]:checked").val());
		$("input[name=rdoOutputSpan]").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",true);
		$("#selOutputTime_H").prop("disabled",true);
		$("#idSelMonth_From").prop("disabled",true);
		$("#idSelDay_From").prop("disabled",true);
		$("#idSelDay_To").prop("disabled",true);
		$("input[name=rdoChushutsuKbn]").prop("disabled",true);
		$("input[name=rdoEmptyFileKbn]").prop("disabled",true);
		$("input[name=rdoFileConfig]").prop("disabled",true);
		$("#selOutputSpan_Date").prop("disabled",true);
		$("input[name=rdoFileKbn]").prop("disabled",true);
		$("input[name=rdoTenpoKbn]").prop("disabled",true);
		
	} else {
		$("#selOutputTime_M").prop("disabled",false);
		$("#selOutputTime_H").prop("disabled",false);
		$("#idSelMonth_From").prop("disabled",false);
		$("#idSelDay_From").prop("disabled",false);
		$("#idSelDay_To").prop("disabled",false);
		$("input[name=rdoOutputSpan]").prop("disabled",false);
		$("#rdoChushutsuKbn_2").prop("disabled",false);
        if (!$("input[name=hidViewName]").val().match("全銀")) {
            $("#rdoChushutsuKbn_1").prop("disabled",false);
            $("#rdoChushutsuKbn_3").prop("disabled",false);
        }
		$("input[name=rdoEmptyFileKbn]").prop("disabled",false);
		$("input[name=rdoFileConfig]").prop("disabled",false);

		$("input[name=rdoTenpoKbn]").prop("disabled",false);
		
		if ($("#hidGaibuServerRenkeiFlg").val() == 0) {
			$("input[name=rdoFileKbn]").prop("disabled",false);
		} else {
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("disabled",true);
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("disabled",false);
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_CREATE %>").prop("disabled",false);
			if ($("input[name=rdoFileKbn]:checked").val() == "<% = P_CON_KBN_FILE_ADD %>") {
				$("input[name=rdoFileKbn]").val([<% = P_CON_KBN_FILE_UPDATE %>]);
			}
		}

	    asChangeOutputSpan($("input[name=rdoOutputSpan]:checked").val());
	}

}

<%
'************************************************************************
'*	Javascript関数名: asChangeOutputSpan
'*	機能概要		: 出力間隔選択時の処理
'*	引数			: vVal：毎月    : 1
'*                  :       毎日    : 2
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'************************************************************************
%>
function asChangeOutputSpan(vVal) {

	switch (vVal) {
	case "1":
		$("#selOutputSpan_Date").prop("disabled",false);
		if (!$("input[name=hidViewName]").val().match("全銀")) {
            $("#rdoChushutsuKbn_3").prop("disabled",false); 
        }
		break;
	case "2":
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#rdoChushutsuKbn_3").prop("disabled",true);
		if ($("input[name=rdoChushutsuKbn]:checked").val() == "3") {
			$("input[name=rdoChushutsuKbn]").val([1]);
		}
		break;
	}
    asChangeChushutsuKbn($("input[name=rdoChushutsuKbn]:checked").val());
}


<%
'************************************************************************
'*	Javascript関数名: asChangeFileName
'*	機能概要		: ファイル名変更処理（ステップ４）
'*	引数			:
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asChangeFileName() {
	var xFileName = $("input[name=txtDLFileName]").val();
	
	if ($("input[name=rdoFileKbn]:checked").val() == "<% = P_CON_KBN_FILE_CREATE %>") {
		if (xFileName.indexOf(".") == -1 ) {
			if ($("#hidIvyFlg").val() == 0) {
				$("#lblFileName").text(xFileName + "_YYYYMMDDhhmmss");
			} else {
				$("#lblFileName").text(xFileName + "_YYYYMMDD");
			}
		} else {
			if ($("#hidIvyFlg").val() == 0) {
				$("#lblFileName").text(xFileName.substr(0,xFileName.indexOf(".")) + "_YYYYMMDDhhmmss");
			} else {
				$("#lblFileName").text(xFileName.substr(0,xFileName.indexOf(".")) + "_YYYYMMDD");
			}
		}
	} else {
		if (xFileName.indexOf(".") == -1 ) {
			$("#lblFileName").text(xFileName);
		} else {
			$("#lblFileName").text(xFileName.substr(0,xFileName.indexOf(".")));
		}
	}

}

<%
'************************************************************************
'*	Javascript関数名: asChangeChushutsuKbn
'*	機能概要		: 抽出区分選択時の処理
'*	引数			: vVal：買掛締済分	: 1
'*                  :       在庫締済分	: 2
'*                  :       日付指定	: 3
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeChushutsuKbn(vVal) {

	switch (vVal) {
	case "1":
	case "2":
		$("#idSelMonth_From").prop("disabled",true);
		$("#idSelDay_From").prop("disabled",true);
		$("#idSelDay_To").prop("disabled",true);
		break;
	case "3":
		$("#idSelMonth_From").prop("disabled",false);
		$("#idSelDay_From").prop("disabled",false);
		$("#idSelDay_To").prop("disabled",false);		
		break;
	
	}
}

<%
'************************************************************************
'*	Javascript関数名: asChangeTargetDate
'*	機能概要		: 出力対象日変更処理（ステップ４）
'*	引数			:
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asChangeTargetDate() {
	
	var xMFrom = $("#idSelMonth_From").val();
	var xDFrom = $("#idSelDay_From").val();
	var xDTo = $("#idSelDay_To").val();
	if (parseInt(xDFrom) <= parseInt(xDTo)) {
		switch (xMFrom) {
		case "1":
			$("#idSelMonth_To").text("前々月");
			break;
		case "2":
			$("#idSelMonth_To").text("前月");
			break;
		case "3":
			$("#idSelMonth_To").text("当月");
			break;
		}
	} else {
		switch (xMFrom) {
		case "1":
			$("#idSelMonth_To").text("前月");
			break;
		case "2":
			$("#idSelMonth_To").text("当月");
			break;
		case "3":
			$("#idSelMonth_To").text("");
			break;
		}
	}

}

<%
'************************************************************************
'*	Javascript関数名: asCheckStep4
'*	機能概要		: ステップ４入力チェック（ステップ４）
'*	引数			:
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asCheckStep4() {
    <%'定期出力実施時は入力チェックを実行'%>
	if ($("*[name=rdoDLOutput]:checked").val() == 1) {
		<%'出力間隔の必須チェック（日指定）'%>
		if ($("*[name=rdoOutputSpan]:checked").val() == 1) {
			if ($("#selOutputSpan_Date").val() == -1) {
			    alert("日付を指定してください。");
			    return false;
			}
	    }


		<%'出力時間の必須チェック（時間）'%>
		if ($("#selOutputTime_H").val() == -1 || $("#selOutputTime_M").val() == -1) {
			alert("出力時間を指定してください。");
			return false;
		}	    
		<%'出力時間の必須チェック（メンテ時間チェック）'%>
		var xTimeValue;
		xTimeValue = $("#selOutputTime_H").val() + $("#selOutputTime_M").val();
		if (xTimeValue == "0530" || xTimeValue == "0600" || xTimeValue == "0630") {
			alert("メンテナンス時間に出力することはできません。\n（５：３０、６：００、６：３０）");
			return false;
		}
		var xMFrom = parseInt($("#idSelMonth_From").val());
		var xDFrom = parseInt($("#idSelDay_From").val());
		var xDTo = parseInt($("#idSelDay_To").val());

		<%'出力対象日の必須チェック'%>
		if ($("input[name=rdoChushutsuKbn]:checked").val() == "3") {
			if (xMFrom != "" && xDFrom != "" && xDTo != "") {
				if (xMFrom == 3) {
					if (xDFrom > xDTo) {
						alert("正しい日付を選択してください。");
						csFocus($("#idSelDay_From"));	
						return false;
					}
					if ($("#rdoOutputSpan_Date").val() == "1") {
						if ($("selOutputSpan_Date").val() < xDFrom) {
							alert("正しい日付を選択してください。");
								csFocus($("selOutputSpan_Date"));
							return false;
						}
					}
				}			
			} else {
				alert("出力対象日を選択してください。");
			
				return false;
			}
			if ($("input[name=rdoOutputSpan]:checked").val() == "1" && $("#idSelMonth_From").val() == "3") {
				<%'毎月の指定日と出力対象日の比較チェック %>
				if ($("#selOutputSpan_Date").val() < $("#idSelDay_From").val()) {
					alert("正しい日付を選択してください。");
					csFocus($("#idSelDay_From"));
					return false;
				}
			}

		}
    }
	return true;	
}

<%	
	End If	
	If vStep = 5 Then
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
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjUpdate() {
	if (!asCheckStep5(true)) {
		return false;
	}
<%		If Request("hidShoriMode") = "2" Then %>
	if (!confirm(MSG_COMF002)) {
<%		Else %>
	if (!confirm(MSG_COMF003)) {
<%		End If %>
		return false;
	}
	
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 1;
	frmMain.submit();
	return true;
}
<%	
'************************************************************************
'*	Javascript関数名: asjBackTStep4
'*	機能概要		:戻るボタン押下時の処理(ステップ5→ステップ4)
'*	引数			: なし
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************

%>	
function asjBackTStep4() {
	if (!asCheckStep5(true)) {
		return false;
	}
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 4;
	frmMain.hidBackFlg.value = 1;
	frmMain.submit();
	return true;	
}

<%
'************************************************************************
'*	Javascript関数名: asCheckStep5
'*	機能概要		: ステップ５入力チェック（ステップ５）
'*	引数			:
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*					: Rev 24.4.19 V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************
%>
function asCheckStep5() {
	//『経費区分チェック』
	if ($("#hidKeihiKbnDispFlg").val() == "1" && $("input[name=rdoKeihiKbn]:checked").val() == null) {
		alert("経費区分を選択してください。");
		return false;
	}

	// 『仕入先チェック』
	if ($("#hidShiiresakiDispFlg").val() == "1" && $("#idShiiresakiSelector").val() == null ) {
		alert("仕入先を選択してください。");
		return false;
	}
	<% If apSelFCFlg = 0 Then %>
		<% If Right(Session("PROCID"), 1) = "1" Then %>
		// 『FC企業チェック』
		if ($("#hidFcOwnerDispFlg").val() == "1" && $("#idKigyoSelector").val() == null ) {
			alert("FC企業を選択してください。");
			return false;
		}	
		<% Else %>
		if ($("#hidFcOwnerDispFlg").val() == "1" && $("#idFCOwnerSelector").val() == null ) {
			alert("FC企業を選択してください。");
			return false;
		}	
		<% End If%>
	<% End If%>
	// 『店舗チェック』
	if ($("#hidTenpoDispFlg").val() == "1" && $("#idTenpoSelector").val() == null ) {
		alert("店舗を選択してください。");
		return false;
	}
    

	//『事業者区分チェック』
	if ($("#hidShiiresakiDispFlg").val() == "1" && $("input[name=chkZigyosyaKbn]:checked").val() == null) {
		alert("事業者区分のチェックは1つ以上選択してください。");
		return false;
	}
	//『事業者登録番号チェック』
	if ($("#hidShiiresakiDispFlg").val() == "1" && $("input[name=chkZigyosyaTorokuNbAri]:checked").val() == null && $("input[name=chkZigyosyaTorokuNbNashi]:checked").val() == null) {
		alert("事業者登録番号のチェックは1つ以上選択してください。");
		return false;
	}
	return true;
}


<%
'************************************************************************
'*	Javascript関数名: asResetStep5
'*	機能概要		: ステップ５リセット押下処理（ステップ５）
'*	引数			:
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
%>
function asResetStep5() {
	if (!confirm(MSG_COMF016)) {
		return false;
	}
	document.frmMain.reset();
}


<%	
	End If
End Sub
%>