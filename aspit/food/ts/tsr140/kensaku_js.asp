<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '仕入先セレクトを使用
    Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki", agblnDebugMode)
    Call csIncludeShiiresakiSearchHeader_Param(False, agblnDebugMode)
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apRangeDateFrom;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apKensakuParameter.addCookieDef("DenpyoKubun");
    apKensakuParameter.addCookieDef("lngDenpyoBangou");
    apKensakuParameter.addCookieDef("MeishoShubetu");
    apKensakuParameter.addCookieDef("DenpyoHakkou");
    apKensakuParameter.addCookieDef("OutputMethod");
    apKensakuParameter.addCookieDef("OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>");
    apKensakuParameter.addCookieDef("OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>");
    apKensakuParameter.addCookieDef("Ahead");
    apKensakuParameter.addCookieDef("OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>");
    apKensakuParameter.addCookieDef("OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apUpdateDateFrom = cfCreateDateObj("dateSeisanShiireFrom", "精算仕入日(From)");   
    apUpdateDateFrom.minYear = "<% cwStr(aplngLimitMinYear) %>";
    apUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apUpdateDateTo = cfCreateDateObj("dateSeisanShiireTo", "精算仕入日(To)");
    apUpdateDateTo.minYear = "<% cwStr(aplngLimitMinYear) %>";
    apUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";


    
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
            case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>

                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
            
                <%'検索実行 '%>
                asMeisaiSearch();
                break;
            case "imgCmdPreview":    <%'『発行』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput()) {
                    break;
                }
            
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();

                $("#divMeisai").hide();
                
                <%'プレビュー実行'%>
                asPreview();
                break;

            case "imgBack":    <%'『戻る』（コマンド） '%>
                if($("#hidSenniProgramID").val().slice(0, 1) == '/'){
                    frmTransitionPHP.submit();
                }else if($("#hidSenniProgramID").val() == 'tsf030'){
                    frmTransitionTSF030.submit();
                }else{
                    frmTransitionTSF040.submit();
                }
                break;
            case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;
            case "imgSeisanShiireFrom_Calender":  <%' 『精算仕入日(From)』（カレンダー） '%>
                apUpdateDateFrom.showCalendar();
                break;
            case "imgSeisanShiireTo_Calender":    <%' 『精算仕入日(To)』（カレンダー） '%>
                apUpdateDateTo.showCalendar();
                break;
            case "imgReset":    <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;
			case "imgCmdDenpyo":	<%' 『１伝票を表示する』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%' 入力検索条件をチェック  '%>
                if (asCheckInput(1) == false) {break;};
            
			    <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();

			    $("#hid1DenpyoHyoji").val(1);
			    
                <%'プレビュー実行'%>                       
                asPreview("imgCmdDenpyo");
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'出力形式 '%>
    $(document).on("click", "#DivOutputMethod input[name=OutputMethod]", asChangeOutputMethod);
    <%'伝票番号・指定方法 '%>
    $(document).on("click", "#idDenpyoBangouShiteiMethod input[name=lngDenpyoBangou]", asChangeCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateSeisanShiireFrom_Y, #dateSeisanShiireFrom_M, #dateSeisanShiireFrom_D", apUpdateDateFrom.setWeekName);
    $(document).on("change", "#dateSeisanShiireTo_Y, #dateSeisanShiireTo_M, #dateSeisanShiireTo_D", apUpdateDateTo.setWeekName);

    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#DenpyoKubun_" + csLoadCookie("DenpyoKubun", <% cwStr(1) %>)).prop("checked",true);
    $("#lngDenpyoBangou_" + csLoadCookie("lngDenpyoBangou", <% cwStr(1) %>)).prop("checked",true);
    $("#MeishoShubetu_" + csLoadCookie("MeishoShubetu", <% cwStr(1) %>)).prop("checked",true);
    $("#DenpyoHakkou_" + csLoadCookie("DenpyoHakkou", <% cwStr(1) %>)).prop("checked",true);
    $("#OutputMethod_" + csLoadCookie("OutputMethod", <% cwStr(P_CON_OUTPUT_METHOD_TANPYO) %>)).prop("checked",true);
    $("#Ahead_" + csLoadCookie("Ahead", <% cwStr(P_CON_AHEAD_EVERY) %>)).prop("checked",true);
    if (csLoadCookie("OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>",0) > 0 ) {
        $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>").prop("checked","checked");
    } else {
        $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>").prop("checked","");
    }
    if (csLoadCookie("OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>",0) > 0 ) {
        $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>").prop("checked","checked");
    } else {
        $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>").prop("checked","");
    }
    if (csLoadCookie("OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>",1) > 0 ) {
        $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>").prop("checked","checked");
    } else {
        $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>").prop("checked","");
    }
    if (csLoadCookie("OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>",1) > 0 ) {
        $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>").prop("checked","checked");
    } else {
        $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>").prop("checked","");
    }
    <%'表示制御 '%>
    asChangeOutputMethod();
    asChangeCodeShiteiMethod();
    apUpdateDateFrom.setWeekName();
    apUpdateDateTo.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgPdfBase]").show();
        
        <%'戻るボタンを他画面から遷移時のみ表示する'%>
        if($("#hidSenniProgramID").val() != ""){
            $("img[name=imgBack]").show();
        }else{
            $("img[name=imgBack]").hide();
        }       
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
%>
function afValidateInput(){

    <%'伝票番号：伝票番号チェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idDenpyoBangouShiteiMethod input[name=lngDenpyoBangou]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strDenpyoBangouFrom");
        $xObj2 = $("#strDenpyoBangouTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
                    alert("伝票番号の範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strDenpyoBangou");
        $xObj2 = $("#strDenpyoBangouTemp");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
        for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
            if (xTempValue != "") {
                $xObj2.val(xTempValue);
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    $xObj.focus();
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
            alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です");
            $xObj.focus();
            return false;
        }
        $xObj.val(xArray.join("\n"));
        break;
    }


    <%'精算仕入日：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateSeisanShiireFrom_Y");
    var $xFromM = $("#dateSeisanShiireFrom_M");
    var $xFromD = $("#dateSeisanShiireFrom_D");
    var $xToY = $("#dateSeisanShiireTo_Y");
    var $xToM = $("#dateSeisanShiireTo_M");
    var $xToD = $("#dateSeisanShiireTo_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
    }
    
    <%'出力形式：一覧を選択時のチェック '%>
    var xOutputMethod = $("#DivOutputMethod input[name=OutputMethod]:checked").val();
    if (xOutputMethod == "<% cwStr(P_CON_OUTPUT_METHOD_ICHIRAN) %>") {
        <%'精算仕入日：軽減税率開始日の1ヶ月前以降チェック '%>
        var xOneMonthAgo = new Date($("#hidReducedTaxStartDate").val());
        xOneMonthAgo.setMonth(xOneMonthAgo.getMonth() - 1);
        var xFromDate = new Date($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val());
        if (xFromDate < xOneMonthAgo) {
            alert("「出力形式：一覧」選択時は、2019年10月度以降の精算仕入日を指定してください");
            return false;
        }
        <%'出力対象：未選択チェック '%>
        var xOutputTarget = $("#DivOutputTarget input[name=OutputTarget]:checked").val();
        if (xOutputTarget == null) {
            alert("出力対象を一つ以上選択してください");
            return false;
        }
    }

    <%' 対象期間の範囲チェック ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT and CInt(apstrIsDensiChoboNouhin) <> P_CON_DENSI_CHOBO_NOUHIN Then %>
        //管理者ログイン以外
	    if (moment(frmKensaku.dateSeisanShiireTo_Y.value +  "/" + frmKensaku.dateSeisanShiireTo_M.value + "/" + frmKensaku.dateSeisanShiireTo_D.value).diff(moment(frmKensaku.dateSeisanShiireFrom_Y.value + "/" + frmKensaku.dateSeisanShiireFrom_M.value + "/" + frmKensaku.dateSeisanShiireFrom_D.value), "year", true) >= 2.0) {
            alert('対象期間は2年未満で入力してください');
            return false;
        }
	<% End If %>

    <%' 仕入金額の範囲チェック ' %>
    <% If apstrIsDensiChoboNouhin Then %>
        let $xKingakuFrom = $("#strShiireKingakuFrom");
        let $xKingakuTo = $("#strShiireKingakuTo");
        
        if ($xKingakuFrom.val() != "") {
            <%'カンマを除去(From) '%>
            $xKingakuFrom.val($xKingakuFrom.val().replace(/,/g, ""));
            
            <%'全角から半角へ変更(From) '%>
            cfConvertToHankaku_jQueryObj($xKingakuFrom);
            <%'数値チェック(From) %>
            if (!cfValidateIsNumeric_jQueryObj($xKingakuFrom, '仕入金額(From)')) {
                return false;
            }
        }
        if ($xKingakuTo.val() != "") {
            <%'カンマを除去(To) '%>
            $xKingakuTo.val($xKingakuTo.val().replace(/,/g, ""));
            
            <%'全角から半角へ変更(To) '%>
            cfConvertToHankaku_jQueryObj($xKingakuTo);
            <%'数値チェック(To) %>
            if (!cfValidateIsNumeric_jQueryObj($xKingakuTo, '仕入金額(To)')) {
                return false;
            }
        }
        if ($xKingakuFrom.val() != "" && $xKingakuTo.val() != "" ) {
            <%'大小比較チェック) '%>
            if (!cfValidateNumCompare_jQueryObj($xKingakuFrom, $xKingakuTo,'仕入金額')) {
                return false;
            }
        }
	<% End If %>

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}
<%'
'************************************************************************
'*  JS関数名    : asChangeOutputMethod
'*  機能概要    : 出力形式の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
%>
function asChangeOutputMethod() {
    var xOutputMethod = $("#DivOutputMethod input[name=OutputMethod]:checked").val();
    switch (xOutputMethod) {
        case "<% cwStr(P_CON_OUTPUT_METHOD_TANPYO) %>":
            //単票
            $(".row_ichiran_setting").hide();
            break;
        case "<% cwStr(P_CON_OUTPUT_METHOD_ICHIRAN) %>":
            //一覧
            $(".row_ichiran_setting").show();
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : 伝票番号・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
    var xCodeShiteiMethod = $("#idDenpyoBangouShiteiMethod input[name=lngDenpyoBangou]:checked").val();
    switch (xCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定
            $("#strDenpyoBangouFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", true).addClass("txtDisabled");
            $("#idDenpyoBangouTextArea").hide();
            $("#idDenpyoBangouText").show();
            $("#imgCmdDenpyo").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strDenpyoBangouFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", true).addClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", false).removeClass("txtDisabled");
            $("#idDenpyoBangouText").hide();
            $("#idDenpyoBangouTextArea").show();
            $("#imgCmdDenpyo").hide();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strDenpyoBangouFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangouTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strDenpyoBangou").prop("disabled", true).addClass("txtDisabled");
            $("#idDenpyoBangouTextArea").hide();
            $("#idDenpyoBangouText").show();
            $("#imgCmdDenpyo").hide();
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["selTenpoName"] = afAjaxSearch_EscapeSJIS($("*[name=lngTenpo] [value= '"+ $("#lngTenpo").val() +"']").text());
    xDataMap["selShiiresakiName"] = afAjaxSearch_EscapeSJIS($("*[name=lngShiiresaki] [value= '"+ $("#lngShiiresaki").val() +"']").text());
    xDataMap["strReducedTaxStartDate"] = $("#hidReducedTaxStartDate").val();
    xDataMap["strIsDensiChoboNouhin"] = $("#hidIsDensiChoboNouhin").val();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tsr140/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("lngRcdNumber");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("lngPageHoukou");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("lngShiirebiSearchMode");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("blnSelectFlg_" + xIdx);

        }
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI) %>:
        <%' 参照期間外 '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI) %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngSeisanShiirebi_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#strTenpoMei_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strBumonMei_" + xIdx);
        if (!cfValidateFileName_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

    var xPushSelectAll = 0;
    var xIsSelectAll = 0;

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            $("#lngPageHoukou").val(0);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            $("#lngPageHoukou").val(2);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            $("#lngPageHoukou").val(1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val()-2));
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            $("#lngPageHoukou").val(0);
            break;
        case "imgSelectAll_MeisaiSearch":   <%'全選択'%>
            xPushSelectAll = 1;
            xIsSelectAll = 1;
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));
            break;
        case "imgSelectAllCancel_MeisaiSearch":     <%'全選択解除'%>
            xPushSelectAll = 1;
            xIsSelectAll = 0;
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            $("#lngPageHoukou").val(1);
            $("#lngRcdNumber").val(($("#lngMeisaiDisplayCount").val() - 0) * ($("#lngCurrentPage").val()-2));
            break;
        }

    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    var xChkDenpyoNo = new Array();
    var xNotChkDenpyoNo = new Array();
    var xChkTableKubun = new Array();
    var xNotChkTableKubun = new Array();

    for (var xIdx = 0; xIdx < $("#lngRecordCnt").val(); xIdx++) {
        <%'もし、選択ﾌﾗｸﾞが1ならば、xChkDenpyoNoにpushする'%>
        if ($("input[name=blnSelectFlg_" + xIdx + "]:checked").val()){
            xChkDenpyoNo.push($("#strDenpyoBangou_" + xIdx).val());
            xChkTableKubun.push($("#hidTargetTableKubun_" + xIdx).val());
        } else {
            xNotChkDenpyoNo.push($("#strDenpyoBangou_" + xIdx).val());
            xNotChkTableKubun.push($("#hidTargetTableKubun_" + xIdx).val());
        } 
    }
    xDataMap["strSelectFlgList"] = xChkDenpyoNo.join(",");
    xDataMap["strNotSelectFlgList"] = xNotChkDenpyoNo.join(",");
    xDataMap["strSelectTableKubunList"] = xChkTableKubun.join(",");
    xDataMap["strNotSelectTableKubunList"] = xNotChkTableKubun.join(",");

    xDataMap["lngPushSelectAll"] = xPushSelectAll;
    xDataMap["lngIsSelectAll"] = xIsSelectAll;

    xDataMap["OutputMethod"] = $("#DivOutputMethod input[name=OutputMethod]:checked").val();
    xDataMap["OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>"] = $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>").prop("checked") - 0;
    xDataMap["OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>"] = $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>").prop("checked") - 0;
    xDataMap["Ahead"] = $("#DivAhead input[name=Ahead]:checked").val();
    xDataMap["OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>"] = $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>").prop("checked") - 0;
    xDataMap["OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>"] = $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>").prop("checked") - 0;

    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tsr140/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}



<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
%>
function asPreview(vObjId) {
    apSelectDataCount = 0
    <%'選択データ出力ボタンか判断'%>
    if (vObjId == 'imgSelectData_PDF_MeisaiSearch') {
        $("#strSourceId").val(vObjId);

        <%'パラメータ取得 '%>
        var xDataMap = apMeisaiParameter.getDataMap();
        var xChkDenpyoNo = new Array();
        var xNotChkDenpyoNo = new Array();
        var xChkTableKubun = new Array();
        var xNotChkTableKubun = new Array();

        for (var xIdx = 0; xIdx < $("#lngRecordCnt").val(); xIdx++) {
            <%'もし、選択ﾌﾗｸﾞが1ならば、xChkDenpyoNoにpushする'%>
            if ($("input[name=blnSelectFlg_" + xIdx + "]:checked").val()){
                xChkDenpyoNo.push($("#strDenpyoBangou_" + xIdx).val());
                xChkTableKubun.push($("#hidTargetTableKubun_" + xIdx).val());
                apSelectDataCount = apSelectDataCount + 1;
            } else {
                xNotChkDenpyoNo.push($("#strDenpyoBangou_" + xIdx).val());
                xNotChkTableKubun.push($("#hidTargetTableKubun_" + xIdx).val());
            } 
        }

        if($("#lngSelectFlgCount").val() - $("#lngCurrentCount").val() + apSelectDataCount == 0){
            alert("出力明細を選択してください");
            return;
        }

        xDataMap["strSelectFlgList"] = xChkDenpyoNo.join(",");
        xDataMap["strNotSelectFlgList"] = xNotChkDenpyoNo.join(",");
        xDataMap["strSelectTableKubunList"] = xChkTableKubun.join(",");
        xDataMap["strNotSelectTableKubunList"] = xNotChkTableKubun.join(",");

        xDataMap["OutputMethod"] = $("#DivOutputMethod input[name=OutputMethod]:checked").val();
        xDataMap["OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>"] = $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_SUBJECTS) %>").prop("checked") - 0;
        xDataMap["OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>"] = $("#OutputCondition_<% cwStr(P_CON_OUTPUT_CONDITION_TOTAL) %>").prop("checked") - 0;
        xDataMap["Ahead"] = $("#DivAhead input[name=Ahead]:checked").val();
        xDataMap["OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>"] = $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_REPORT) %>").prop("checked") - 0;
        xDataMap["OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>"] = $("#OutputTarget_<% cwStr(P_CON_OUTPUT_TARGET_AHEAD) %>").prop("checked") - 0;

    }else{
        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        $("#hid1DenpyoHyoji").val("");
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    xDataMap["strReducedTaxStartDate"] = $("#hidReducedTaxStartDate").val();
    xDataMap["strIsDensiChoboNouhin"] = $("#hidIsDensiChoboNouhin").val();
    xDataMap.strPdfType = "tsr140";
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tsr140/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl1 = "";
                if(json.strPdfName1 !== ""){
                    xUrl1 = xUrl1 + "../tsr140/pop_pdf.asp";
                    xUrl1 = xUrl1 + "?hidPdfFileName=" + json.strPdfName1;
                    xUrl1 = xUrl1 + "&hidPdfType=" + json.strPdfType;
                }
                var xUrl2 = "";
                if(json.strPdfName2 !== ""){
                    xUrl2 = xUrl2 + "../tsr140/pop_pdf.asp";
                    xUrl2 = xUrl2 + "?hidPdfFileName=" + json.strPdfName2;
                    xUrl2 = xUrl2 + "&hidPdfType=" + json.strPdfType + "k";
                }
                var xUrl3 = "";
                if(json.strPdfName3 !== ""){
                    xUrl3 = xUrl3 + "../tsr140/pop_pdf.asp";
                    xUrl3 = xUrl3 + "?hidPdfFileName=" + json.strPdfName3;
                    xUrl3 = xUrl3 + "&hidPdfType=" + json.strPdfType + "k_1";
                }
                var xOption = ""
                xOption = xOption + "width=900,height=600";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                if($("#strSourceId").val() === "" && xUrl1 !== "" && xUrl2 !== ""){
                    alert("軽減税率開始日を含む月度以降と、それよりも前の月度は別の帳票として出力します。");
                }

                if(xUrl1 !== ""){
                    window.open(xUrl1, "1", xOption + ",left=50,top=50")
                }
                if(xUrl2 !== ""){
                    window.open(xUrl2, "2", xOption + ",left=100,top=100")
                }
                if(xUrl3 !== ""){
                    window.open(xUrl3, "3", xOption + ",left=100,top=100")
                }
                break;
                default:
                    <%' エラー '%>
                    if(vObjId == "imgCmdDenpyo"){
                        alert("対象伝票がありません。再度検索してください。");
                        $("#strDenpyoBangouFrom").focus();
                    }else{
                        asShowMessage(json.strResultMessage);
                    }
                break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            <%' 検索条件入力部非表示化 '%>
            if(vObjId != "imgCmdDenpyo"){
                asToggleDivKensaku(false);
            }
        }
    });

}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : vFlg 0:検索実行 1:伝票表示
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asCheckInput(vFlg){

        <%' 必須チェック(伝票表示の場合のみ) '%>
        if (vFlg == 1){
            if ($("#strDenpyoBangouFrom").val() == ""){
                alert("伝票番号を入力してください。");
                $("#strDenpyoBangouFrom").focus();
                return false;
            }
            <%' 全角文字から半角文字へ変換 '%>
            cfConvertToHankaku_ById("strDenpyoBangouFrom");

            <%' 数値チェック '%>
            if (cfValidateIsCode_ById("strDenpyoBangouFrom", 1)==false){return false;}
        }
}



// -->
</script>
<%
End Sub
%>
