<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_js.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データパターン設定JavaScript
'*	備考			: 
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'************************************************************************

Sub asCreatePatternJavascript(ByVal vStep)
'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript
'*	機能概要		: 勤怠データパターン設定のJavaScript定義
'*	引数			: ByVal vStep：ステップ1～3の区分
'*	備考			:
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'************************************************************************
%>

var agCalcNameCnt = 0;    <%'計算項目設定数 %>
<%
'************************************************************************
'*	Javascript関数名: asjConvertColName
'*	機能概要		: 項目名を表示用に変換する。
'*	引数			: vName：項目名
'*	戻り値			: vNameそのまま、または変換された項目名
'*	備考			: 変換は以下の通り
'*					: ・社員CD     → 従業員CD
'*					: ・社員区分   → 従業員区分
'*					: ・社員区分名 → 従業員区分名
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjConvertColName(vName) {
	if (vName == "社員CD") {
		return "従業員CD";
	} else if (vName == "社員区分") {
		return "従業員区分";
	} else if (vName == "社員区分名") {
		return "従業員区分名";
	} else {
		return vName;
	}
}
<%
	If vStep = 1 Then
'************************************************************************
'*	Javascript関数名: asjToggleTree
'*	機能概要		: ツリーのトグル処理
'*	引数			: vKey：グループ特定用キー
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjPatternEdit(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjPatternCopy(vKigyoCd, vPatternCd) {
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjPatternDelete(vKigyoCd, vPatternCd) {
	if (!confirm(MSG_COMF004)) {
		return;
	}
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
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
'*	Javascript関数名: asjChoiceColumn
'*	機能概要		: 追加ボタン押下時の処理
'*	引数			: vIdx：選択元項目INDEX
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType		 = $("#hidColFixType_" + vIdx).val();
	var xColName		 = $("#hidColName_" + vIdx).val();
	var xColType		 = $("#hidColType_" + vIdx).val();
	var xColFormatTarget = $("#hidFormatTarget_" + vIdx).val();
	var xColHasuDispKbn  = $("#hidColHasuDispKbn_" + vIdx).val();
	var xAddCount = $("#hidAddCount").val() - 0;
	
	var xClone = $("#tbodyAddBase > *").clone();
	<%'項目順%>
	xClone.find(".txtOrder").removeAttr("disabled");
	xClone.find(".txtOrder").attr("name","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").attr("id","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").val(asjGetNextOrder());
	<%'項目名%>
	xClone.find(".ColName").html(asjConvertColName(xColName));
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
	<%'端数処理表示区分%>
	xClone.find(".hidColHasuDispKbn").attr("name","hidAddHasuDispKbn_"+xAddCount);
	xClone.find(".hidColHasuDispKbn").attr("id","hidAddHasuDispKbn_"+xAddCount);
	xClone.find(".hidColHasuDispKbn").val(xColHasuDispKbn);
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'************************************************************************
%>
function asjGetNextOrder() {
	var xValue = 0;
	
	$(".txtOrder").each(function() {
		var xTmp = parseInt($(this).val());
		if (!isNaN(xTmp)) {
			if (xValue < xTmp) {
				xValue = xTmp;
			}
		}
	});
	xValue++;
	if (xValue > 9999) {
		xValue = 9999;
	}
	
	return xValue;
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjBackToSelect() {
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
var G_CON_DL_PATTEN_COLUMNS_MAX = <% = G_CON_DL_PATTEN_COLUMNS_MAX %>;

function asjGoDetail() {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!cfValidateIsNumeric_ById("txtAddOrder_" + xIdx)) {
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
		return;
	}
	if (xCount > G_CON_DL_PATTEN_COLUMNS_MAX) {
		alert(cfReplaceMessage(MSG_ERR011, "項目", G_CON_DL_PATTEN_COLUMNS_MAX));
		return;
	}
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
	frmMain.hidStep.value = 3;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	// 削除フラグを立てる
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	// 隠す
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
	End If
	If vStep = 3 Then
%>
$(function() {
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
})
<%
'************************************************************************
'*	Javascript関数名: asjOnChangeColFixType
'*	機能概要		: 固定出力区分変更時の処理
'*	引数			: vIdx：対象INDEX
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'************************************************************************
%>
function asjOnChangeColFixType(vIdx) {
	if ($("#hidColFixType_" + vIdx).val() == 4) {
		$("#txtColFixValue_" + vIdx).attr("disabled", false);
		$("#txtColFixValue_" + vIdx).removeClass("txtDisabled");
	} else {
		$("#txtColFixValue_" + vIdx).attr("disabled", true);
		$("#txtColFixValue_" + vIdx).addClass("txtDisabled");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate(true)) {
		return false;
	}
<%		If Request("hidShoriMode") = "2" Then %>
	if (!confirm(MSG_COMF002)) {
<%		Else %>
	if (!confirm(MSG_COMF003)) {
<%		End If %>
		return false;
	}
	
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
	frmMain.hidStep.value = 1;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToChoice
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjBackToChoice() {
	if (!asjCheckUpdate(false)) {
		return false;
	}
	frmMain.hidDispMode.value = <% cwStr(P_CON_DISP_MODE_PATTERN_SETTING) %>;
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'************************************************************************
%>
function asjCheckUpdate(vUpdate) {
var xVal;
	<%'ＤＬパターン名のSQLチェック・必須チェック・長さチェック%>
	if (!cfValidateSQL_ById("txtDLPatternName")) {
		return false;
	}
	if (!cfValidateIsBlank_ById("txtDLPatternName", "ＤＬパターン名")) {
		return false;
	}
	if (!cfValidateLength_ById("txtDLPatternName", 50)) {
		return false;
	}
	
	<%'ＤＬファイル名のファイル名チェック・中括弧有無チェック・必須チェック・長さチェック%>
	if (!cfValidateSQL_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateBracket_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateFileName_ById("txtDLFileName")) {
		return false;
	}
	if (!cfValidateIsBlank_ById("txtDLFileName", "ＤＬファイル名")) {
		return false;
	}
	if (!cfValidateLength_ById("txtDLFileName", 50)) {
		return false;
	}
	
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
		
		<%'ヘッダ項目名のSQLチェック・カンマチェック・長さチェック%>
		if (!cfValidateSQL_ById("txtHeadColName_" + xIdx)) {
			return false;
		}
		if (!cfValidateComma_ById("txtHeadColName_" + xIdx)) {
			return false;
		}
		if (!cfValidateLength_ById("txtHeadColName_" + xIdx, 30)) {
			return false;
		}
		<%'変換区分設定時のチェック（集計不可）%>
		if ($("#selConvertKbn_" + xIdx).val() != "") {
			if ($("#chkIsSummary_" + xIdx).is(":checked")) {
				alert("変換区分設定時は、集計できません。");
				$("#selConvertKbn_" + xIdx).get()[0].focus();
				return false;
			}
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
		<%'桁数の必須チェック（固定長時のみ）%>
		if ($("input[name=rdoOutputType]:checked").val() - 1 > 0) {
			if (!cfValidateIsBlank_ById("txtColLength_" + xIdx, "桁数")) {
				return false;
			}
		}
		<%'桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtColLength_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtColLength_" + xIdx, 3, 0)) {
				return false;
			}
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtColLength_" + xIdx).get()[0].focus();
				return false;
			}
		}
		
		<%'小数部桁数の数値チェック・負数チェック（空白は許可）%>
		xVal = $("#txtColScale_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric2_ById("txtColScale_" + xIdx, 1, 0)) {
				return false;
			}
			if (xVal < 0) {
				alert(MSG_ERR003_1);
				$("#txtColScale_" + xIdx).get()[0].focus();
				return false;
			}
		}
		
		if ($("#hidColFixType_" + xIdx).val() == 4) {
			<%'固定値のSQLチェック・カンマチェック・長さチェック%>
			if (!cfValidateSQL_ById("txtColFixValue_" + xIdx)) {
				return false;
			}
			if (!cfValidateComma_ById("txtColFixValue_" + xIdx)) {
				return false;
			}
			if (!cfValidateLength_ById("txtColFixValue_" + xIdx, 30)) {
				return false;
			}
		}

		if ($("#hidHasuDispKbn_" + xIdx).val() == 1) {
			<%'小数点以下端数処理桁数・処理区分の相互必須チェック%>
			if ($("#selColHasuKetasu_" + xIdx).val() != 0) {
			    if ($("#selColHasuShoriKbn_" + xIdx).val() == 0) {
				    alert("小数点以下端数処理区分を選択してください。");
				    $("#selColHasuShoriKbn_" + xIdx).get()[0].focus();
				    return false;
			    }
			}
			if ($("#selColHasuShoriKbn_" + xIdx).val() != 0) {
			    if ($("#selColHasuKetasu_" + xIdx).val() == 0) {
				    alert("小数点以下端数処理桁数を選択してください。");
				    $("#selColHasuKetasu_" + xIdx).get()[0].focus();
				    return false;
			    }
			}
		}

	}
	if (vUpdate) {
		var xCount = 0;
		xCount += $("#hidPatternDetailListCnt").val() - 0;
		xCount += $("#hidAddCount").val() - 0;
		xCount -= $("#hidRemoveCount").val() - 0;
		if (xCount == 0) {
			alert(MSG_ERR008_2);
			return false;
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
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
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
    $("#txtConfigFormulaLayerMeisai_Input1").attr("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input1").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input2").attr("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input2").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input3").attr("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input3").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input4").attr("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input4").addClass("txtDisabled");
    $("#txtConfigFormulaLayerMeisai_Input5").attr("disabled", true);
    $("#txtConfigFormulaLayerMeisai_Input5").addClass("txtDisabled");
	
	
	$("#hidConfigFormulaLayerMeisai_Index").val(vIdx);
	$("#idConfigFormulaLayerMeisai_HeadColName").html($("#txtHeadColName_" + vIdx).val());
	
	if ($("#hidCalcName1_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName1").val($("#hidCalcName1_" + vIdx).val());
		if($("#hidCalcName1_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input1").attr("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input1").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input1").val($("#hidCalcInput1_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_LeftKakko1").val($("#hidLeftKakko1_" + vIdx).val());
	}
	if ($("#hidCalcName2_" + vIdx).val() != "") {
		$("#selConfigFormulaLayerMeisai_CalcName2").val($("#hidCalcName2_" + vIdx).val());
		if($("#hidCalcName2_" + vIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
		    <%'「(入力値)」が選択されている場合は、入力項目を活性化%>
			$("#txtConfigFormulaLayerMeisai_Input2").attr("disabled", false);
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
			$("#txtConfigFormulaLayerMeisai_Input3").attr("disabled", false);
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
			$("#txtConfigFormulaLayerMeisai_Input4").attr("disabled", false);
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
			$("#txtConfigFormulaLayerMeisai_Input5").attr("disabled", false);
            $("#txtConfigFormulaLayerMeisai_Input5").removeClass("txtDisabled");
			$("#txtConfigFormulaLayerMeisai_Input5").val($("#hidCalcInput5_" + vIdx).val());
        }
		$("#selConfigFormulaLayerMeisai_Operater4").val($("#hidOperater4_" + vIdx).val());
		$("#selConfigFormulaLayerMeisai_RightKakko5").val($("#hidRightKakko5_" + vIdx).val());
	}
	asjFormatFormula_ConfigFormula();
	cfOpenPopup("divConfigFormulaLayer", undefined, 620);
}

<%
'************************************************************************
'*	Javascript関数名: asjTxtDisabled
'*	機能概要		: 入力値項目の活性・非活性処理
'*	引数			: vObj:イベント発生オブジェクト
'*	備考			:
'*	更新履歴		: Rev 14.8.6   新規作成 by 内田
'************************************************************************
%>
function asjTxtDisabled(vObj){

    <%'イベント発生のインデックス取得%>
    var xIdx = vObj.id.slice(-1);

    if($("#selConfigFormulaLayerMeisai_CalcName" + xIdx).val() == "<%=P_CON_LABEL_INPUT %>"){
        <%'「(入力値)」が選択された場合、入力項目を活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).attr("disabled", false);
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).removeClass("txtDisabled");
    }else{
        <%'「(入力値)」以外が選択された場合、入力項目を非活性化%>
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).attr("disabled", true);
		$("#txtConfigFormulaLayerMeisai_Input" + xIdx).addClass("txtDisabled");
    }
}

<%
'************************************************************************
'*	Javascript関数名: asjFormatFormula_ConfigFormula
'*	機能概要		: 計算式再編集処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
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
	    xFormulaVal = xFormulaVal + "(" + asjGetInputVal(1) + " * 1.0)";   <%'SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける %>
	    
	    if (asjChkSelectInput(2)) {
		    xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater1");
	        xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko2 option:selected").text();
		    xFormula = xFormula + asjGetInput(2);
	        xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko2 option:selected").text();
		    xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater1");
	        xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko2 option:selected").text();
	        xFormulaVal = xFormulaVal + "(" + asjGetInputVal(2) + " * 1.0)";   <%'SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける %>
	        xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko2 option:selected").text();

		    if (asjChkSelectInput(3)) {
		        xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater2");
	            xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko3 option:selected").text();
		        xFormula = xFormula + asjGetInput(3);
	            xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko3 option:selected").text();
		        xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater2");
	            xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko3 option:selected").text();
	            xFormulaVal = xFormulaVal + "(" + asjGetInputVal(3) + " * 1.0)";   <%'SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける %>
	            xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko3 option:selected").text();

			    if (asjChkSelectInput(4)) {
		            xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater3");
	                xFormula = xFormula + $("#selConfigFormulaLayerMeisai_LeftKakko4 option:selected").text();
		            xFormula = xFormula + asjGetInput(4);
	                xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko4 option:selected").text();
		            xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater3");
	                xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_LeftKakko4 option:selected").text();
	                xFormulaVal = xFormulaVal + "(" + asjGetInputVal(4) + " * 1.0)";   <%'SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける %>
	                xFormulaVal = xFormulaVal + $("#selConfigFormulaLayerMeisai_RightKakko4 option:selected").text();

				    if (asjChkSelectInput(5)) {
		                xFormula = xFormula + asjGetOperator("selConfigFormulaLayerMeisai_Operater4");
		                xFormula = xFormula + asjGetInput(5);
	                    xFormula = xFormula + $("#selConfigFormulaLayerMeisai_RightKakko5 option:selected").text();
		                xFormulaVal = xFormulaVal + asjGetOperator("selConfigFormulaLayerMeisai_Operater4");
	                    xFormulaVal = xFormulaVal + "(" + asjGetInputVal(5) + " * 1.0)";   <%'SqlServerで整数同士の除算は整数しか返さないので各変数に「1.0」をかける %>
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
'*	Javascript関数名: asjGetOperator
'*	機能概要		: 演算子の変換処理
'*	引数			: vName：該当演算子
'*	備考			:
'*	更新履歴		: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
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
'*	更新履歴		: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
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
'*	Javascript関数名: asjGetInputVal
'*	機能概要		: 計算項目取得処理(計算式Value値用)
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*	更新履歴		: Rev 14.12.5  新規作成 by 内田
'************************************************************************
%>
function asjGetInputVal(vIdx) {

    var jCalcName = $("#selConfigFormulaLayerMeisai_CalcName" + vIdx).val();
    var jTankaKingaku = "<%=P_CON_LABEL_TANKA_KINGAKU %>";      <%'"単価1金額,単価2金額,単価3金額,単価4金額" %>
    var jWorkType = $("#hidWorkType").val();                    <%'勤怠ﾊﾟﾀｰﾝ %>
    var jSetItemName = $("#hidSetItemName").val();

	<%'計算項目で"(入力値)"が選択されている場合は入力値を取得 %>
	if(jCalcName == "<%=P_CON_LABEL_INPUT %>"){
		return $("#txtConfigFormulaLayerMeisai_Input" + vIdx).val();
    }else{
        <%'入力値以外の場合 %>
        if(jWorkType == <%=P_CON_K_PATTERN_KINTAI %> || jWorkType == <%=P_CON_K_PATTERN_KAIRI %>){
            <%'勤怠 or 勤怠_乖離時間の場合 %>
            if(jTankaKingaku.indexOf(jCalcName) >= 0){
                jCalcName = "TMP_単価金額." + jCalcName;
            }
        }
        if(jWorkType == <%=P_CON_K_PATTERN_ZENTEKIYOKBN_M %>){
            <%'勤怠集計_全適用区分まとめの場合 %>
            if(jSetItemName.indexOf(jCalcName) >= 0){
                <%'セット項目の場合、置換文字列を付加 %>
                jCalcName = jCalcName + "{0}";
            }
        }
		return jCalcName
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChkSelectInput
'*	機能概要		: 入力値の必須チェック
'*	引数			: vIdx：該当計算項目1～5
'*	備考			:
'*	更新履歴		: Rev 14.8.6   小数点以下端数処理、四則演算・優先順位・値の入力対応 by 内田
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
'*	Javascript関数名: asjSave_ConfigFormula
'*	機能概要		: 設定ボタン押下時の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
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
'*	更新履歴		: Rev 14.8.6   新規追加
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
	End If
End Sub
%>