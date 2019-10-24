<!-- convert_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_js.asp
'*	機能概要		: 仕入実績データダウンロード：仕入実績データ変換表設定JavaScript
'*	備考			: 
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************

Sub asCreateJavascriptHtml_Convert()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Convert
'*	機能概要		: 仕入実績データ変換表設定のJavaScript定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
    
%>

<script type="text/javascript">
<%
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
		
	// コマンドボタンの表示制御
	$("img[name=imgCmdJoken]").show();
	$("img[name=imgCmdPattern]").show();	
	$("img[name=imgCmdConvert]").show();
	$("img[name=imgCmdUpdateHistory]").show();
    if ($("#hidConvertShoriMode").val() == 0) {
    	$("#imgCmdDelete").show();
	    $("#imgCmdUpdate").show();
	}
	// 更新ボタン押下時処理
	$("#imgCmdUpdate").click(function(){
		asjUpdate();
	});
	// 削除ボタン押下時処理
	$("#imgCmdDelete").click(function(){
		asjDelete();
	});

})
<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate()) {
		return false;
	}
	
	frmConfig.hidShoriMode.value = <%=P_CON_SHORI_MODE_CONVERT %>;
	frmConfig.hidConvertShoriMode.value = 1;
	frmConfig.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
	
	frmConfig.hidShoriMode.value = <%=P_CON_SHORI_MODE_CONVERT %>;
	frmConfig.hidConvertShoriMode.value = 2;
	frmConfig.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjAddRow
'*	機能概要		: 行追加処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjAddRow() {
	var xAddCount = $("#hidAddCount").val() - 0;
	var xClone = $("#tbodyAddBase > *").clone();
	xClone.find(".txtConvertKbn").prop("disabled",false);
	xClone.find(".txtConvertKbn").attr("name","txtAddConvertKbn_"+xAddCount);
	xClone.find(".txtConvertKbn").attr("id","txtAddConvertKbn_"+xAddCount);
	xClone.find(".txtConvertKbn").val("");
	xClone.find(".txtConvertKbnName").prop("disabled",false);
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
'*	機能概要		: 仕入実績データ変換表設定画面の呼び出し
'*	引数			: xRowIndex：行INDEX
'*					: xAddFlg：追加行の場合true
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	
	
	// 仕入実績データ変換表設定画面読込み開始
	$("#divConvertDetailArea").load
		( "../tsf170/convert_sub_Control.asp"
		 , { ShoriMode		: 0
			,ConvertKbn		: afAjaxSearch_EscapeSJIS(xConvertKbn)
			,ConvertKbnName	: afAjaxSearch_EscapeSJIS(xConvertKbnName)
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
		   }
		 , function(text, status) {

		 	cfOpenPopup("divConvertDetailArea");
		   }
		);
}
<%
'************************************************************************
'*	Javascript関数名: asjAddRowSub
'*	機能概要		: 行追加処理呼び出し(変換表設定画面)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjAddRowSub() {
	var xAddCount = $("#hidAddCountSub").val() - 0;
	var xClone = $("#tbodyAddBaseSub > *").clone();
	xClone.find(".txtConvertSubAspitCode").attr("id","txtAddConvertSubAspitCode_"+xAddCount);
	xClone.find(".txtConvertSubAspitCode").val("");
	xClone.find(".txtConvertSubShiireJissekiCode").attr("id","txtAddConvertSubShiireJissekiCode_"+xAddCount);
	xClone.find(".txtConvertSubShiireJissekiCode").val("");
	$("#tbodyConvertSub").append(xClone);
	$("#hidAddCountSub").val($("#hidAddCountSub").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjSaveSub
'*	機能概要		: 保存処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
	var xShiireJissekiCodeArray = new Array();
	var xDeleteCheckArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
		xAspitCodeArray.push($("#hidConvertSubAspitCode_" + xIdx).val());
		xShiireJissekiCodeArray.push($("#txtConvertSubShiireJissekiCode_" + xIdx).val());
		if ($("#chkConvertSubDelete_" + xIdx).is(":checked")) {
			xDeleteCheckArray.push("1");
		} else {
			xDeleteCheckArray.push("0");
		}
		xTargetCountSub++;
	}
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
		if ($("#txtAddConvertSubAspitCode_" + xIdx).val() != "") {
			xAspitCodeArray.push($("#txtAddConvertSubAspitCode_" + xIdx).val());
			xShiireJissekiCodeArray.push($("#txtAddConvertSubShiireJissekiCode_" + xIdx).val());
			xDeleteCheckArray.push("0");
			xTargetCountSub++;
		}
	}
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	
	// 仕入実績データ変換表設定画面読込み開始
	$("#divConvertDetailArea").load
		( "../tsf170/convert_sub_Control.asp"
		 , { ShoriMode		: 1
			,ConvertKbn		: afAjaxSearch_EscapeSJIS($("#hidConvertKbn").val())
			,ConvertKbnName	: afAjaxSearch_EscapeSJIS($("#hidConvertKbnName").val())
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
			,TargetCountSub	: xTargetCountSub
			,AspitCode		: afAjaxSearch_EscapeSJIS(xAspitCodeArray.join("\t") + "\t.dummy")
			,ShiireJissekiCode		: afAjaxSearch_EscapeSJIS(xShiireJissekiCodeArray.join("\t") + "\t.dummy")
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjCheckSaveSub() {
	var xAspitCodeArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
		<%'会計側コードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtConvertSubShiireJissekiCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtConvertSubShiireJissekiCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		xAspitCodeArray.push($("#hidConvertSubAspitCode_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
		<%'ASPITコードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddConvertSubAspitCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddConvertSubAspitCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		<%'会計側コードのSQLチェック・長さチェック%>
		if (!csFuncChkSQL($("#txtAddConvertSubShiireJissekiCode_" + xIdx).get()[0])) {
			return false;
		}
		if (!csFuncChkLength($("#txtAddConvertSubShiireJissekiCode_" + xIdx).get()[0], 30)) {
			return false;
		}
		if ($("#txtAddConvertSubShiireJissekiCode_" + xIdx).val().length > 0) {
			<%'ASPITコードの必須チェック%>
			if (!csFuncIsBlank($("#txtAddConvertSubAspitCode_" + xIdx).get()[0], "ASPITコード")) {
				return false;
			}
		}
		if ($("#txtAddConvertSubAspitCode_" + xIdx).val().length > 0) {
			<%'ASPITコードの重複チェック%>
			for (i in xAspitCodeArray) {
				if ($("#txtAddConvertSubAspitCode_" + xIdx).val() == xAspitCodeArray[i]) {
					<%'ASPITコードが重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "ASPITコード"));
					$("#txtAddConvertSubAspitCode_" + xIdx).get()[0].focus();
					return false;
				}
			}
			xAspitCodeArray.push($("#txtAddConvertSubAspitCode_" + xIdx).val());
		}
	}
	return true;
}

</script>
<%
End Sub
%>