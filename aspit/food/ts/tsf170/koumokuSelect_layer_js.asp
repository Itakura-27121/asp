<!-- koumokuSelect_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_KoumokuSelectLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_KoumokuSelectLayer() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.8.7   出力項目選択レイヤ追加 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'*              : Rev 17.1.12  部門選択時、文字化けにより内部エラーが発生する不具合修正 by 末永
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKoumokuParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apKoumokuParameter = cfCreateParameterObj("frmKoumokuLayer");
	  
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%
'************************************************************************
'*	JS関数名    : asChkKoumokuSelectAll
'*	機能概要    : 出力項目全選択ボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
%>
function asChkKoumokuSelectAll() {
	$("input[name=chkOutputTarget]").prop("checked",true);
}

<%
'************************************************************************
'*	JS関数名    : asChkKoumokuSelectAllCancel
'*	機能概要    : 出力項目全選択解除ボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
%>
function asChkKoumokuSelectAllCancel() {
	$("input[name=chkOutputTarget]").prop("checked",false);
}

<%
'************************************************************************
'*	JS関数名    : asChkOutputTarget
'*	機能概要    : ダウンロード開始ボタン押下時入力チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
%>
function asChkOutputTarget() {
	if ($("input[name=chkOutputTarget]:checked").val() == undefined) {
		return false;
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asStartDownload
'*	機能概要    : ダウンロード開始ボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.8.7   出力項目選択レイヤ追加 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加・検索条件追加対応 by 吉村
'*              : Rev 17.1.12  部門選択時、文字化けにより内部エラーが発生する不具合修正 by 末永
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
%>
function asStartDownload() {
	<%' 入力チェック'%>
	if (!asChkOutputTarget()) {
		alert("出力項目を一つ以上選択してください");
		return false;
	}

    <%' パラメータ取得 '%>
    var xDataMap = apKoumokuParameter.getDataMap();
    <%' 検索条件は画面から手動で取得(※日本語の文字化けに注意) '%>
    xDataMap["hidCreateDate"]           = $("#hidDate").val();
    xDataMap["intFcMode"]               = $("#idSelect_Common_Mode").val();
    xDataMap["hidStep"]                 = 0;
    xDataMap["txtDLFileName"]           = afAjaxSearch_EscapeSJIS($("#txtDLFileName").val());
    xDataMap["txtDefaultDLFileName"]    = afAjaxSearch_EscapeSJIS($("#txtDefaultDLFileName").val());
    xDataMap["rdoPressFormat"]          = $("#frmConfig input[name=rdoPressFormat]:checked").val();
    xDataMap["rdoDateType"]             = $("#frmConfig input[name=rdoDateType]:checked").val();
    xDataMap["rdoDateMode"]             = $("#frmConfig input[name=rdoDateMode]:checked").val();
    xDataMap["hidDLTargetDateFrom"]     = $("#hidDLTargetDateFrom").val();
    xDataMap["hidDLTargetDateTo"]       = $("#hidDLTargetDateTo").val();
    xDataMap["rdoDenpyoKbn"]            = $("#frmConfig input[name=rdoDenpyoKbn]:checked").val();
    xDataMap["selKigyo"]                = $("#idKigyoSelector").val();
    <%If Trim(Session("wk_ComType")) <> CON_TENPO Then%>
    xDataMap["selChiku"]                = $("#idChikuSelector").val().join(",");
    xDataMap["selGyotai"]               = $("#idGyotaiSelector").val().join(",");
    xDataMap["selTenpo"]                = $("#idTenpoSelector").val().join(",");
    <%End If %>
    xDataMap["chkSelectTenpo_Reverse"]  = $("#chkSelectTenpo_Reverse").prop("checked") ? 1 : 0;
    xDataMap["selBumon"]                = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join(","));
    xDataMap["selShiiresaki"]           = $("#idShiiresakiSelector").val().join(",");
    xDataMap["selKamoku"]               = $("#idKamokuSelector").val().join(",");
    xDataMap["idDaiChuBunruiSelector"]  = $("#idDaiChuBunruiSelector").val().join(",");
    xDataMap["rdoShokuzaiCodeSitei"]    = $("#frmConfig input[name=rdoShokuzaiCodeSitei]:checked").val();
    xDataMap["txtShokuzaiCodeFrom"]     = $("#txtShokuzaiCodeFrom").val();
    xDataMap["txtShokuzaiCodeTo"]       = $("#txtShokuzaiCodeTo").val();
    xDataMap["txtShokuzaiCodeMulti"]    = $("#txtShokuzaiCodeMulti").val().replace(/\n/g, "\r\n");
    xDataMap["txtShokuzaiName"]         = afAjaxSearch_EscapeSJIS($("#txtShokuzaiName").val());
    xDataMap["hidBlnItemSoftMerit"]     = $("#hidBlnItemSoftMerit").val();
    if ($("#strJishaKanriKoumoku").length > 0)
        xDataMap["strJishaKanriKoumoku"]    = afAjaxSearch_EscapeSJIS($("#strJishaKanriKoumoku").val());
    if ($("#dateJisshiDateFrom_Y").length > 0)
        xDataMap["dateJisshiDateFrom"]      = ($("#dateJisshiDateFrom_Y").length > 0) ? cfGetDateByKey("dateJisshiDateFrom") : "";
    if ($("#dateJisshiDateTo_Y").length > 0)
        xDataMap["dateJisshiDateTo"]        = ($("#dateJisshiDateTo_Y").length > 0) ? cfGetDateByKey("dateJisshiDateTo") : "";
    if ($("#lngTeikyoTime").length > 0)
        xDataMap["lngTeikyoTime"]           = $("#lngTeikyoTime").val();
    csConsoleLog(xDataMap, "asStartDownload");
    
    <%' 先行して履歴レイヤを表示 '%>
    asOpenPopupDownloadExecuteHistory();
    
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asStartDownload"
        ,url        : "../tsf170/downloadExecute_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%' 履歴レイヤを更新 '%>
            if (json.strMessage) {
                var xHtml = "<div class='forMessage' style='width:900px; text-align:center;'>" + json.strMessage + "</div>";
                $("#idDownloadExecuteHistoryMeisai").html(xHtml);
            } else {
                asOpenPopupDownloadExecuteHistory(json.strShoriId);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
        }
    });

}

<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function afShowMessage_Layer(vMessage) {
	$("#spanJyokenMessage_Layer").html(vMessage);
	$("#idCommonMessageBlock_Layer").show();
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
