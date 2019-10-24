<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 19.6.7 No.18_015 軽減税率対応(s-57) (コードチェック部分の既存バグ修正)
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------

%>


<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	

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
    if ($("#hidUpdateMode").val() != "1") {
    	$("img[name=imgCmdUpdate]").show();
    }
    if ($("#hidDefaultPatternFlg").val() == "0") {
        $("img[name=imgCmdDelete]").show();
    }
    <%' ファイルレイアウトボタン非表示'%>
    <% 'If apIsDefaultPattern Then %>
    //$("img[name=imgCmdFileLayoutDownload]").show();
    <% 'Else %>
    //$("img[name=imgCmdFileLayoutDownload]").hide();
    <% 'End If %>
    // コマンド部の横幅調整
	csSetCommandWidth();


})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asUpdate
'*  機能概要    : パターン設定更新処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asUpdate(){

    <%'入力チェック'%>
    if (!asCheck()) {
        return false;
    }

    if (!confirm(MSG_COMF003)) {
        return false;
    }

    frmConfig.hidUpdateMode.value = "1";
    frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
    frmConfig.submit();

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asCheck
'*  機能概要    : 入力チェック処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 19.6.7 No.18_015 軽減税率対応(s-57) (コードチェック部分の既存バグ修正)
'************************************************************************
%>
function asCheck(){
    var xConvertKbnArray = new Array();
    <%'列番号チェック'%>

    for (xIdx = 0; xIdx < $("#hidRecordCnt").val(); xIdx++) {

        cfValidateSQL_ById("txtRowNumber_" + xIdx);

        <%'必須チェック'%>
        if($("#hidHissuFlg_" + xIdx).val() == "1" && $("#txtRowNumber_" + xIdx).val() == "") {
            alert("列番号を入力してください。")
            csFocus($("#txtRowNumber_" + xIdx));
            return false;
        }

        <%'整数チェック'%>
        if(!cfValidateIsNumeric2_ById("txtRowNumber_" + xIdx,4,0)) {
            return false;
        }

        <%'正数チェック'%>
        if(!cfValidateMinus_ById("txtRowNumber_" + xIdx)) {
            return false;
        }
        
        <%'コードチェック(数字のみ許可)(最小値:1)'%>
        if(!cfValidateIsCode_ById("txtRowNumber_" + xIdx)) {
            return false;
        }
        
        <%'重複チェック'%>
		for (i in xConvertKbnArray) {
		    if ($("#txtRowNumber_" + xIdx).val() == xConvertKbnArray[i] && $("#txtRowNumber_" + xIdx).val() != "") {
			    <%'列番号が重複しています。%>
			    alert(cfReplaceMessage(MSG_ERR016, "列番号"));
			    csFocus($("#txtRowNumber_" + xIdx));
			    return false;
			}
		}
		xConvertKbnArray.push($("#txtRowNumber_" + xIdx).val());

    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asDelete
'*  機能概要    : パターン設定削除処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asDelete(){

    if (!confirm(MSG_COMF004)) {
        return false;
    }

    frmConfig.hidUpdateMode.value = "2";
    frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
    frmConfig.submit();

    return true;
}


// -->
</script>
<%
End Sub
%>
