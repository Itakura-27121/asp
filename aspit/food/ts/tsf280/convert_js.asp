<!-- convert_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: convert_js.asp
'*	機能概要		: 仕入データアップロード変換表設定JavaScript
'*	備考			: 
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'*                  : Rev 18.1.5 【保守対応】変換表設定更新時のJavascriptエラー対応 by 末永
'************************************************************************

Sub asCreateJavascriptHtml_Convert()
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Convert
'*	機能概要		: 仕入データアップロード変換表設定のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'*                  : Rev 18.1.5 【保守対応】変換表設定更新時のJavascriptエラー対応 by 末永
'************************************************************************
    
%>

<script type="text/javascript">

$(function() {

	
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdUpdate" : <%'『更新』（コマンド）' %>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);

                asUpdate();
                break;
            case "imgCmdDelete": <%'『削除』（コマンド）' %>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);

                asDelete();
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdPattern]").show();	
	$("img[name=imgCmdConvert]").show();
	$("img[name=imgCmdUpload]").show();
	$("img[name=imgCmdUploadHistory]").show();
    if ($("#hidConvertShoriMode").val() == 0) {
        $("img[name=imgCmdDelete]").show();
        $("img[name=imgCmdUpdate]").show();
    }
    <%' ファイルレイアウトボタン非表示'%>
    <% 'If apIsDefaultPattern Then %>
    //$("img[name=imgCmdFileLayoutDownload]").show();
    <% 'Else %>
    //$("img[name=imgCmdFileLayoutDownload]").hide();
    <% 'End If %>


})
<%
'************************************************************************
'*	Javascript関数名: asUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asUpdate() {
	if (!asCheckUpdate()) {
		return false;
	}
	
	frmConfig.hidShoriMode.value = <%=P_CON_SHORI_MODE_CONVERT %>;
	frmConfig.hidConvertShoriMode.value = 1;
	frmConfig.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asCheckUpdate
'*	機能概要		: 更新処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'*                  : Rev 18.1.5 【保守対応】変換表設定更新時のJavascriptエラー対応 by 末永
'************************************************************************
%>
function asCheckUpdate() {
	var xConvertKbnArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCount").val(); xIdx++) {
	    <%'変換区分名のSQLチェック・長さチェック'%>
        cfValidateSQL_ById("txtConvertKbnName_" + xIdx);

	    if (!cfValidateZenkakuLength_ById("txtConvertKbnName_" + xIdx, 30)) {
			return false;
		}
		xConvertKbnArray.push($("#hidConvertKbn_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
	    <%'変換区分のSQLチェック・全角チェック%>
	    cfValidateSQL_ById("txtAddConvertKbn_" + xIdx);

	    if (!cfValidateIsHankaku_ById("txtAddConvertKbn_" + xIdx, "変換区分")) {
	        return false;
	    }

	    <%'変換区分名のSQLチェック・長さチェック'%>
        cfValidateSQL_ById("txtAddConvertKbnName_" + xIdx);

	    if (!cfValidateZenkakuLength_ById("txtAddConvertKbnName_" + xIdx, 30)) {
	        return false;
	    }

		if ($("#txtAddConvertKbnName_" + xIdx).val().length > 0) {
			<%'変換区分の必須チェック%>
			if($("#txtAddConvertKbn_" + xIdx).val() == "") {
			    alert("変換区分を入力してください。")
			    csFocus($("#txtAddConvertKbn_" + xIdx));
			    return false;
			}
		}
		if ($("#txtAddConvertKbn_" + xIdx).val().length > 0) {
			<%'変換区分の重複チェック%>
			for (i in xConvertKbnArray) {
			    xConvertKbnArray[i] = csZenkakuToHankaku(xConvertKbnArray[i])
			    xConvertKbnArray[i] = xConvertKbnArray[i].toLowerCase();
			    var xAddConvertKbn = $("#txtAddConvertKbn_" + xIdx).val();
			    xAddConvertKbn = csZenkakuToHankaku(xAddConvertKbn);
			    xAddConvertKbn = xAddConvertKbn.toLowerCase();
			    if (xAddConvertKbn == xConvertKbnArray[i]) {
					<%'変換区分が重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "変換区分"));
					csFocus($("#txtAddConvertKbn_" + xIdx));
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
'*	Javascript関数名: asDelete
'*	機能概要		: 削除処理呼び出し
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asDelete() {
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
'*	Javascript関数名: asAddRow
'*	機能概要		: 行追加処理呼び出し
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asAddRow() {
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
'*	Javascript関数名: asOpenDetail
'*	機能概要		: 仕入データアップロード変換表設定画面の呼び出し
'*	引数			: xRowIndex：行INDEX
'*					: xAddFlg：追加行の場合true
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asOpenDetail(xRowIndex, xAddFlg) {
	var xConvertKbn;
	var xConvertKbnName;
	if (xAddFlg) {
		xConvertKbn = $("#txtAddConvertKbn_" + xRowIndex).val();
		xConvertKbnName = $("#txtAddConvertKbnName_" + xRowIndex).val();
	} else {
		xConvertKbn = $("#hidConvertKbn_" + xRowIndex).val();
		xConvertKbnName = $("#txtConvertKbnName_" + xRowIndex).val();
	}
    // ajaxWait画像を表示
	afAjaxWaitShow();

	$("#divConvertDetailArea").html("");
	
	var xDataMap = { ShoriMode		: 0
			        ,ConvertKbn		: afAjaxSearch_EscapeSJIS(xConvertKbn)
			        ,ConvertKbnName	: afAjaxSearch_EscapeSJIS(xConvertKbnName)
			        ,RowIndex		: xRowIndex
			        ,AddFlg			: xAddFlg
	                }

	csAspitLoad({
	    selector   : "#divConvertDetailArea"
        ,name       : "asOpenDetail"
        ,url        : "../tsf280/convert_sub_Control.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // レイヤーを表示
            cfOpenPopup("divConvertDetailArea");
            $("#divConvertDetailArea").height((250 + $("#hidSelectCountSub").val() * 28) + "px");
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
	        asShowMessage("<%= MSG_ERR057%>");
	        <%If agblnDebugMode Then%>
                // エラー内容をHTML表示
            $("#divMeisai").html(text);
	        $("#divMeisai").show();
	        <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
	        afAjaxWaitHide();
	    }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asAddRowSub
'*	機能概要		: 行追加処理呼び出し(変換表設定画面)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asAddRowSub() {
	var xAddCount = $("#hidAddCountSub").val() - 0;
	var xClone = $("#tbodyAddBaseSub > *").clone();
	xClone.find(".txtConvertSubInputCode").attr("id","txtAddConvertSubInputCode_"+xAddCount);
	xClone.find(".txtConvertSubInputCode").val("");
	xClone.find(".txtConvertSubAspitCode").attr("id","txtAddConvertSubAspitCode_"+xAddCount);
	xClone.find(".txtConvertSubAspitCode").val("");
	$("#tbodyConvertSub").append(xClone);
	$("#hidAddCountSub").val($("#hidAddCountSub").val() - 0 + 1);
	$("#divConvertDetailArea").height((250 + $("#hidSelectCountSub").val() * 28 + $("#hidAddCountSub").val() * 28) + "px");
}
<%
'************************************************************************
'*	Javascript関数名: asSaveSub
'*	機能概要		: 保存処理呼び出し
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asSaveSub() {
	if (!asCheckSaveSub()) {
		return;
	}
	var xRowIndex = $("#hidRowIndex").val();
	var xAddFlg = $("#hidAddFlg").val();
	var xTargetCountSub = 0;
	var xInputCodeArray = new Array();
	var xAspitCodeArray = new Array();
	var xDeleteCheckArray = new Array();
	var xIdx;
	
    <%'各変換コードの値と削除フラグを配列に代入'%>
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
		xInputCodeArray.push($("#hidConvertSubInputCode_" + xIdx).val());
		xAspitCodeArray.push($("#txtConvertSubAspitCode_" + xIdx).val());
		if ($("#chkConvertSubDelete_" + xIdx).is(":checked")) {
			xDeleteCheckArray.push("1");
		} else {
			xDeleteCheckArray.push("0");
		}
		xTargetCountSub++;
	}
    <%'追加分の変換コードの値を配列に代入'%>
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
		if ($("#txtAddConvertSubInputCode_" + xIdx).val() != "") {
			xInputCodeArray.push($("#txtAddConvertSubInputCode_" + xIdx).val());
			xAspitCodeArray.push($("#txtAddConvertSubAspitCode_" + xIdx).val());
			xDeleteCheckArray.push("0");
			xTargetCountSub++;
		}
	}
	
	
    // 仕入データアップロード変換表設定画面読込み開始
	$("#divConvertDetailArea").load
		( "../tsf280/convert_sub_Control.asp"
		 , { ShoriMode		: 1
			,ConvertKbn		: afAjaxSearch_EscapeSJIS($("#hidConvertKbn").val())
			,ConvertKbnName	: afAjaxSearch_EscapeSJIS($("#hidConvertKbnName").val())
			,RowIndex		: xRowIndex
			,AddFlg			: xAddFlg
			,TargetCountSub	: xTargetCountSub
			,InputCode		: afAjaxSearch_EscapeSJIS(xInputCodeArray.join("\t") + "\t.dummy")
			,AspitCode		: afAjaxSearch_EscapeSJIS(xAspitCodeArray.join("\t") + "\t.dummy")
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
'*	Javascript関数名: asCheckSaveSub
'*	機能概要		: 保存処理呼び出し前チェック処理
'*	引数			: なし
'*	戻り値			: チェック結果
'*	備考			:
'*  更新履歴        : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asCheckSaveSub() {
	var xInputCodeArray = new Array();
	var xIdx;
	
	for (xIdx = 0; xIdx < $("#hidSelectCountSub").val(); xIdx++) {
	    <%'ASPITコードのSQLチェック・長さチェック'%>

        cfValidateSQL_ById("txtConvertSubAspitCode_" + xIdx);

	    if (!cfValidateZenkakuLength_ById("txtConvertSubAspitCode_" + xIdx, 30)) {
            return false;
        }

		xInputCodeArray.push($("#hidConvertSubInputCode_" + xIdx).val());
	}
	for (xIdx = 0; xIdx < $("#hidAddCountSub").val(); xIdx++) {
	    <%'ASPITコードのSQLチェック・長さチェック'%>

	    cfValidateSQL_ById("txtAddConvertSubAspitCode_" + xIdx);

	    if (!cfValidateZenkakuLength_ById("txtAddConvertSubAspitCode_" + xIdx, 30)) {
	        return false;
	    }

	    <%'入力コードのSQLチェック・長さチェック'%>

	    cfValidateSQL_ById("txtAddConvertSubInputCode_" + xIdx);

	    if (!cfValidateZenkakuLength_ById("txtAddConvertSubInputCode_" + xIdx, 30)) {
            return false;
        }

		if ($("#txtAddConvertSubAspitCode_" + xIdx).val().length > 0) {
			<%'入力コードの必須チェック'%>
			if ($("#txtAddConvertSubInputCode_" + xIdx).val() == "") {
			    alert("入力コードを入力してください。")
			    csFocus($("#txtAddConvertSubInputCode_" + xIdx));
				return false;
			}
		}
		if ($("#txtAddConvertSubInputCode_" + xIdx).val().length > 0) {
			<%'入力コードの重複チェック'%>
			for (i in xInputCodeArray) {
			    xInputCodeArray[i] = csZenkakuToHankaku(xInputCodeArray[i])
			    xInputCodeArray[i] = xInputCodeArray[i].toLowerCase();
			    var xAddAspitCode = $("#txtAddConvertSubInputCode_" + xIdx).val();
			    xAddAspitCode = csZenkakuToHankaku(xAddAspitCode);
			    xAddAspitCode = xAddAspitCode.toLowerCase();
			    if (xAddAspitCode == xInputCodeArray[i]) {
					<%'入力コード・名称が重複しています。%>
					alert(cfReplaceMessage(MSG_ERR016, "入力コード・名称"));
					csFocus($("#txtAddConvertSubInputCode_" + xIdx));
					return false;
				}
			}
			xInputCodeArray.push($("#txtAddConvertSubInputCode_" + xIdx).val());
		}
	}
	return true;
}

function csZenkakuToHankaku(vString){
    return vString.replace(/[Ａ-Ｚａ-ｚ０-９]/g, function(s) {
        return String.fromCharCode(s.charCodeAt(0) - 0xFEE0);
    });
}
</script>
<%
End Sub
%>