<!-- convert_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_js.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データ変換表設定JavaScript
'*	備考			: 
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

Sub asCreateConvertJavascript()
'************************************************************************
'*	関数名			: Sub asCreateConvertJavascript
'*	機能概要		: 勤怠データ変換表設定のJavaScript定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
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
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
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
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'************************************************************************
%>
function asjCheckUpdate() {
	var xConvertKbnArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCount").val(); xIdx++) {
		<%'変換区分名のSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtConvertKbnName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtConvertKbnName_" + xIdx).get()[0], 30)) {
			return false;
		}
		xConvertKbnArray.push($("#hidConvertKbn_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		<%'変換区分のSQLチェック・全角チェック%>
		if (!csFuncChkSQL($("#txtAddConvertKbn_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkZenkaku($("#txtAddConvertKbn_" + xIdx).get()[0])) {
			return false;
		}
		<%'変換区分名のSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddConvertKbnName_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddConvertKbnName_" + xIdx).get()[0], 30)) {
			return false;
		}
		if ($("#txtAddConvertKbnName_" + xIdx).val().length > 0) {
			<%'変換区分の必須チェック%>
			if (!csFuncIsBlank($("#txtAddConvertKbn_" + xIdx).get()[0], "変換区分")) {
				return false;
			}
		}
		if ($("#txtAddConvertKbn_" + xIdx).val().length > 0) {
			<%'変換区分の重複チェック%>
			for (i in xConvertKbnArray) {
				if ($("#txtAddConvertKbn_" + xIdx).val() == xConvertKbnArray[i]) {
					<%'変換区分が重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "変換区分"));
					$("#txtAddConvertKbn_" + xIdx).get()[0].focus();
					return false;
				}
			}
			xConvertKbnArray.push($("#txtAddConvertKbn_" + xIdx).val());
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
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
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
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'************************************************************************
%>
function asjAddRow() {
	var xAddCount = $("#hidAddCount").val() - 0;
	var xClone = $("#tbodyAddBase > *").clone();
	xClone.find(".txtConvertKbn").removeAttr("disabled");
	xClone.find(".txtConvertKbn").attr("name","txtAddConvertKbn_"+xAddCount);
	xClone.find(".txtConvertKbn").attr("id","txtAddConvertKbn_"+xAddCount);
	xClone.find(".txtConvertKbn").val("");
	xClone.find(".txtConvertKbnName").removeAttr("disabled");
	xClone.find(".txtConvertKbnName").attr("name","txtAddConvertKbnName_"+xAddCount);
	xClone.find(".txtConvertKbnName").attr("id","txtAddConvertKbnName_"+xAddCount);
	xClone.find(".txtConvertKbnName").val("");
	xClone.find(".forLinkText").click(function(){asjOpenDetail(xAddCount, true);});
	xClone.find(".idDetailList").attr("id","idAddDetailList_"+xAddCount);
	$("#tbodyConvertDefine").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjOpenDetail
'*	機能概要		: 勤怠データ変換表設定画面の呼び出し
'*	引数			: xRowIndex：行INDEX
'*					: xAddFlg：追加行の場合true
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
function asjOpenDetail(xRowIndex, xAddFlg) {
	var xConvertKbn;
	var xConvertKbnName;
	if (xAddFlg) {
		xConvertKbn = $("#txtAddConvertKbn_" + xRowIndex).val();
		xConvertKbnName = $("#txtAddConvertKbnName_" + xRowIndex).val();
	} else {
		xConvertKbn = $("#hidConvertKbn_" + xRowIndex).val();
		xConvertKbnName = $("#txtConvertKbnName_" + xRowIndex).val();
	}
	$("#divConvertDetailArea").html("");
	
    var xDataMap = {
             ShoriMode		: 0
			,ConvertKbn		: EscapeSJIS(xConvertKbn)
			,ConvertKbnName	: EscapeSJIS(xConvertKbnName)
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
            }

        // 勤怠データ変換表設定画面読込み開始
    csAspitLoad({
         selector   : "#divConvertDetailArea"
        ,name       : "asjOpenDetail"
        ,url        : "../tbf200/convert_sub_Control.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
		 	cfOpenPopup("divConvertDetailArea");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            alert("非同期通信に失敗しました");
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asjAddRowSub
'*	機能概要		: 行追加処理呼び出し(変換表設定画面)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'************************************************************************
%>
function asjAddRowSub() {
	var xAddCount = $("#hidAddCountSub").val() - 0;
	var xClone = $("#tbodyAddBaseSub > *").clone();
	xClone.find(".txtConverSubAspitCode").attr("id","txtAddConverSubAspitCode_"+xAddCount);
	xClone.find(".txtConverSubAspitCode").val("");
	xClone.find(".txtConverSubKaikeiCode").attr("id","txtAddConverSubKaikeiCode_"+xAddCount);
	xClone.find(".txtConverSubKaikeiCode").val("");
	$("#tbodyConvertSub").append(xClone);
	$("#hidAddCountSub").val($("#hidAddCountSub").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjSaveSub
'*	機能概要		: 保存処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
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
	
    var xDataMap = {
             ShoriMode		: 1
			,ConvertKbn		: EscapeSJIS($("#hidConvertKbn").val())
			,ConvertKbnName	: EscapeSJIS($("#hidConvertKbnName").val())
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
			,TargetCountSub	: xTargetCountSub
			,AspitCode		: EscapeSJIS(xAspitCodeArray.join("\t") + "\t.dummy")
			,KaikeiCode		: EscapeSJIS(xKaikeiCodeArray.join("\t") + "\t.dummy")
			,DeleteCheck	: xDeleteCheckArray.join("\t")

}

    csAspitLoad({
         selector   : "#divConvertDetailArea"
        ,name       : "asjSaveSub"
        ,url        : "../tbf200/convert_sub_Control.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
			if (textStatus != "success") {
			    alert(responseText);
			 	}
		 	var xResultCount	= $(responseText).find("#hidResultCount").val();
		 	if (xResultCount >= 0) {
			 	$("#idLinkText_" + xRowIndex).html("明細設定(" + xResultCount + "件)");
		 	}
		 	//setTimeout("cfClosePopup()", 3000);
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            alert("非同期通信に失敗しました");
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asjCheckSaveSub
'*	機能概要		: 保存処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*	更新履歴		: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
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