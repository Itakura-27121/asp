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
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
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
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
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
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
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
'*	Javascript関数名: asjDelete
'*	機能概要		: 削除処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjDelete() {
	var xIdx;
	var xNoCheck = true;
	var xDelChecks = document.getElementsByName("chkDelete");
	
	for (xIdx = 0; xIdx < xDelChecks.length; xIdx++) {
		if (xDelChecks[xIdx].checked) {
			xNoCheck = false;
		}
	}
	if (xNoCheck) {
		<%'削除する場合、チェックボックスに１つ以上チェックしてください%>
		alert(MSG_ERR008);
		return false;
	}
	
	frmMain.hidShoriMode.value = 2;
	frmMain.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjAddRow
'*	機能概要		: 行追加処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjAddRow() {
	var xAddCount = $("#hidAddCount").val() - 0;
	var xClone = $("#tbodyAddBase > *").clone();
	xClone.find(".txtSenpouHutanTesuryoSetteiKbn").removeAttr("disabled");
	xClone.find(".txtSenpouHutanTesuryoSetteiKbn").attr("name","txtAddSenpouHutanTesuryoSetteiKbn_"+xAddCount);
	xClone.find(".txtSenpouHutanTesuryoSetteiKbn").attr("id","txtAddSenpouHutanTesuryoSetteiKbn_"+xAddCount);
	xClone.find(".txtSenpouHutanTesuryoSetteiKbn").val("");
	xClone.find(".txtSenpouHutanTesuryoSetteiKbnName").removeAttr("disabled");
	xClone.find(".txtSenpouHutanTesuryoSetteiKbnName").attr("name","txtAddSenpouHutanTesuryoSetteiKbnName_"+xAddCount);
	xClone.find(".txtSenpouHutanTesuryoSetteiKbnName").attr("id","txtAddSenpouHutanTesuryoSetteiKbnName_"+xAddCount);
	xClone.find(".txtSenpouHutanTesuryoSetteiKbnName").val("");
	xClone.find(".forLinkText").click(function(){asjOpenDetail(xAddCount, true);});
	xClone.find(".idDetailList").attr("id","idAddDetailList_"+xAddCount);
	$("#tbodySenpouHutanTesuryoSetteiDefine").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjOpenDetail
'*	機能概要		: 先方負担手数料設定画面の呼び出し
'*	引数			: xRowIndex：行INDEX
'*					: xAddFlg：追加行の場合true
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjOpenDetail(xRowIndex, xAddFlg) {
	var xSenpouHutanTesuryoSetteiKbn;
	var xSenpouHutanTesuryoSetteiKbnName;
	if (xAddFlg) {
		xSenpouHutanTesuryoSetteiKbn = $("#txtAddSenpouHutanTesuryoSetteiKbn_" + xRowIndex).val();
		xSenpouHutanTesuryoSetteiKbnName = $("#txtAddSenpouHutanTesuryoSetteiKbnName_" + xRowIndex).val();
	} else {
		xSenpouHutanTesuryoSetteiKbn = $("#hidSenpouHutanTesuryoSetteiKbn_" + xRowIndex).val();
		xSenpouHutanTesuryoSetteiKbnName = $("#txtSenpouHutanTesuryoSetteiKbnName_" + xRowIndex).val();
	}
	$("#divSenpouHutanTesuryoSetteiDetailArea").html("");
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	// 先方負担手数料設定画面読込み開始
	$("#divSenpouHutanTesuryoSetteiDetailArea").load
		( "../tsf230/SenpouHutanTesuryoSettei_sub_Control.asp"
		 , { ShoriMode		: 0
			,SenpouHutanTesuryoSetteiKbn		: EscapeSJIS(xSenpouHutanTesuryoSetteiKbn)
			,SenpouHutanTesuryoSetteiKbnName	: EscapeSJIS(xSenpouHutanTesuryoSetteiKbnName)
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
		   }
		 , function(text, status) {
		 	cfOpenPopup("divSenpouHutanTesuryoSetteiDetailArea");
		   }
		);
}
<%
'************************************************************************
'*	Javascript関数名: asjAddRowSub
'*	機能概要		: 行追加処理呼び出し(変換表設定画面)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjAddRowSub() {
	var xAddCount = $("#hidAddCountSub").val() - 0;
	var xClone = $("#tbodyAddBaseSub > *").clone();
	xClone.find(".txtConverSubAspitCode").attr("id","txtAddConverSubAspitCode_"+xAddCount);
	xClone.find(".txtConverSubAspitCode").val("");
	xClone.find(".txtConverSubKaikeiCode").attr("id","txtAddConverSubKaikeiCode_"+xAddCount);
	xClone.find(".txtConverSubKaikeiCode").val("");
	$("#tbodySenpouHutanTesuryoSetteiSub").append(xClone);
	$("#hidAddCountSub").val($("#hidAddCountSub").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjSaveSub
'*	機能概要		: 保存処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjSaveSub() {
	if (!asjCheckSaveSub()) {
		return;
	}
	var xRowIndex = $("#hidRowIndex").val();
	var xAddFlg = $("#hidAddFlg").val();
	var xTargetCountSub = 0;
	var xAspitCodeArray = new Array();
	var xKaikeiCodeArray = new Array();
	var xDeleteCheckArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
		xAspitCodeArray.push($("#hidConverSubAspitCode_" + xIdx).val());
		xKaikeiCodeArray.push($("#txtConverSubKaikeiCode_" + xIdx).val());
		if ($("#chkConverSubDelete_" + xIdx).is(":checked")) {
			xDeleteCheckArray.push("1");
		} else {
			xDeleteCheckArray.push("0");
		}
		xTargetCountSub++;
	}
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
		if ($("#txtAddConverSubAspitCode_" + xIdx).val() != "") {
			xAspitCodeArray.push($("#txtAddConverSubAspitCode_" + xIdx).val());
			xKaikeiCodeArray.push($("#txtAddConverSubKaikeiCode_" + xIdx).val());
			xDeleteCheckArray.push("0");
			xTargetCountSub++;
		}
	}
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	// 先方負担手数料設定画面読込み開始
	$("#divSenpouHutanTesuryoSetteiDetailArea").load
		( "../tsf230/SenpouHutanTesuryoSettei_sub_Control.asp"
		 , { ShoriMode		: 1
			,SenpouHutanTesuryoSetteiKbn		: EscapeSJIS($("#hidSenpouHutanTesuryoSetteiKbn").val())
			,SenpouHutanTesuryoSetteiKbnName	: EscapeSJIS($("#hidSenpouHutanTesuryoSetteiKbnName").val())
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
			,TargetCountSub	: xTargetCountSub
			,AspitCode		: EscapeSJIS(xAspitCodeArray.join("\t") + "\t.dummy")
			,KaikeiCode		: EscapeSJIS(xKaikeiCodeArray.join("\t") + "\t.dummy")
			,DeleteCheck	: xDeleteCheckArray.join("\t")
		   }
		 , function(text, status) {
			 	if (status != "success") {
					alert(text);
			 	}
		 	var xResultCount	= $(text).find("#hidResultCount").val();
		 	if (xResultCount >= 0) {
			 	$("#idLinkText_" + xRowIndex).html("明細設定(" + xResultCount + "件)");
		 	}
		 	//setTimeout("cfClosePopup()", 3000);
		   }
		);
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckSaveSub
'*	機能概要		: 保存処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjCheckSaveSub() {
	var xAspitCodeArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
		<%'会計側コードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtConverSubKaikeiCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtConverSubKaikeiCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		xAspitCodeArray.push($("#hidConverSubAspitCode_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
		<%'ASPITコードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddConverSubAspitCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddConverSubAspitCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		<%'会計側コードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddConverSubKaikeiCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddConverSubKaikeiCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		if ($("#txtAddConverSubKaikeiCode_" + xIdx).val().length > 0) {
			<%'ASPITコードの必須チェック%>
			if (!csFuncIsBlank($("#txtAddConverSubAspitCode_" + xIdx).get()[0], "ASPITコード")) {
				return false;
			}
		}
		if ($("#txtAddConverSubAspitCode_" + xIdx).val().length > 0) {
			<%'ASPITコードの重複チェック%>
			for (i in xAspitCodeArray) {
				if ($("#txtAddConverSubAspitCode_" + xIdx).val() == xAspitCodeArray[i]) {
					<%'ASPITコードが重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "ASPITコード"));
					$("#txtAddConverSubAspitCode_" + xIdx).get()[0].focus();
					return false;
				}
			}
			xAspitCodeArray.push($("#txtAddConverSubAspitCode_" + xIdx).val());
		}
	}
	return true;
}
<%
End Sub
%>