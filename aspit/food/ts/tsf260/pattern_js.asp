<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_js.asp
'*	機能概要		: 入荷予定・実績ダウンロード：入荷予定・実績パターン設定JavaScript
'*	備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript
'*	機能概要		: 入荷予定・実績パターン設定のJavaScript定義
'*	引数			: ByVal vStep：ステップ1～3の区分
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreatePatternJavascript(ByVal vStep)
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Select Case vStep
		Case 1
			Call asCreatePatternJavascript_Sub_1()
		Case 2
			Call asCreatePatternJavascript_Sub_2()
		Case 3
			Call asCreatePatternJavascript_Sub_3()
		End Select
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_1
'*	機能概要		: 入荷予定・実績パターン設定(パターン選択画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreatePatternJavascript_Sub_1()

'************************************************************************
'*	Javascript関数名: asjToggleTree
'*	機能概要		: ツリーのトグル処理
'*	引数			: vKey：グループ特定用キー
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
End Sub


'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_2
'*	機能概要		: 入荷予定・実績パターン設定(項目選択画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreatePatternJavascript_Sub_2()

'************************************************************************
'*	Javascript関数名: asjChoiceColumn
'*	機能概要		: 追加ボタン押下時の処理
'*	引数			: vIdx：選択元項目INDEX
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 20.3.2   No.34 店舗価格、本部価格の表示の改修（s-1014） by 藤本
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType		 = $("#hidColFixType_" + vIdx).val();
	var xColName		 = $("#hidColName_" + vIdx).val();
	var xColType		 = $("#hidColType_" + vIdx).val();
	var xColFormatTarget = $("#hidFormatTarget_" + vIdx).val();
	var xColHonbuTankaFlg = $("#hidHonbuTankaFlg_" + vIdx).val();
	var xAddCount = $("#hidAddCount").val() - 0;
	
	var xClone = $("#tbodyAddBase > *").clone();
	<%'項目順%>
	xClone.find(".txtOrder").removeAttr("disabled");
	xClone.find(".txtOrder").attr("name","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").attr("id","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").val(asjGetNextOrder());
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
	<%'本部単価項目ﾌﾗｸﾞ%>
	xClone.find(".hidHonbuTankaFlg").attr("name","hidAddHonbuTankaFlg_"+xAddCount);
	xClone.find(".hidHonbuTankaFlg").attr("id","hidAddHonbuTankaFlg_"+xAddCount);
	xClone.find(".hidHonbuTankaFlg").val(xColHonbuTankaFlg);
	<%'本部単価項目ﾌﾗｸﾞが1だった場合にセル色を黄色にする%>
	if(xColHonbuTankaFlg == "1"){
		xClone.find("td").addClass("cell_field_yellow");
	}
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
	if (xValue > 999) {
		xValue = 999;
	}
	
	return xValue;
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjBackToSelect() {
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 3;
	frmMain.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
End Sub


'************************************************************************
'*	関数名			: Sub asCreatePatternJavascript_Sub_3
'*	機能概要		: 入荷予定・実績パターン設定(詳細設定画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreatePatternJavascript_Sub_3()
%>

$(function(){
	
	<%'定義処理 %>
	asjDefine();
	
	<%'初期読み込み処理 %>
	asjInitLoadMain();
})
<%
'************************************************************************
'*	Javascript関数名: asjDefine
'*	機能概要		: 定義処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%'更新ボタン押下時処理 %>
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
}
<%
'************************************************************************
'*	Javascript関数名: asjInitLoadMain
'*	機能概要		: 初期読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjInitLoadMain() {
	$("#imgUpdate").show();
}
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
	
	frmMain.hidDispMode.value = 1;
	frmMain.hidStep.value = 1;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjBackToChoice
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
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
	if (!cfValidateLength_ById("txtDLPatternName", 30)) {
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
	if (!cfValidateLength_ById("txtDLFileName", 30)) {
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
		
		if ($("#hidColFixType_" + xIdx).val() > 0) {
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
End Sub
%>
