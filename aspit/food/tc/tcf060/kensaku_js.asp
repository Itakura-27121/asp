<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
        '地区セレクト・検索レイヤを使用
        Call csIncludeChikuSelectHeader_Param("lngChiku", agblnDebugMode)
        Call csIncludeChikuSearchHeader_Param(True, agblnDebugMode)
        '業態セレクト・検索レイヤを使用
        Call csIncludeGyotaiSelectHeader_Param("lngGyotai", agblnDebugMode)
        Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)
    End If
    'メニューグループセレクト
    Call csIncludeMenuGroupSelectHeader_Param("lngMenuGroup", agblnDebugMode)
    'メニュー部門セレクト
    Call csIncludeMenuBumonSelectHeader_Param("lngMenuBumon", agblnDebugMode)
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
var apRangeDateFrom;
var apRangeDateTo;
var xFrom;
var xTo;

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
    apKensakuParameter.addCookieDef("rdoKikanKubun");
    apKensakuParameter.addCookieDef("rdoShiteiKubun");
    apKensakuParameter.addCookieDef("rdoDataKubun");
    apKensakuParameter.addCookieDef("rdoHyojiTanniKubun");
    apKensakuParameter.addCookieDef("rdoHyojiJun");
    apKensakuParameter.addCookieDef("rdoSortJun");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "対象期間(From)");
    apRangeDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateTo = cfCreateDateObj("dateRangeDateTo", "対象期間(To)");
    apRangeDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
        case "imgCmdDownload":    <%'『ダウンロード』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            <%'ダウンロード '%>
            asDownload();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『日付範囲(From)』（カレンダー） '%>
            apRangeDateFrom.showCalendar();
            break;
        case "imgRangeDateTo_Calender":    <%' 『日付範囲(To)』（カレンダー） '%>
            apRangeDateTo.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $(document).on("click", "#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]", asChangeMenuCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateRangeDateFrom_Y, #dateRangeDateFrom_M, #dateRangeDateFrom_D", apRangeDateFrom.setWeekName);
    $(document).on("change", "#dateRangeDateTo_Y, #dateRangeDateTo_M, #dateRangeDateTo_D", apRangeDateTo.setWeekName);

    <%'対象データラジオボタン変更時 '%>
    $(document).on("change", "input[name=rdoDataKubun]:checked", asChangeDataKbn);

    <%'月度/日付ラジオボタン変更時 '%>
    $(document).on("change", "input[name=rdoKikanKubun]:checked", asChangeKikanKbn);
    
    <%'対象期間範囲指定変更時 '%>
    $(document).on("change", "input[name=rdoShiteiKubun]:checked", asChangeShiteiKbn);


    <%'表示順変更時処理 '%>
    $(document).on("change", "input[name=rdoHyojiJun]:checked", asChangeHyojiJun);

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
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#rdoKikanKubun_" + csLoadCookie("rdoKikanKubun", <% cwStr(aplngKikanKbn) %>)).prop("checked",true);
    $("#rdoShiteiKubun_" + csLoadCookie("rdoShiteiKubun", <% cwStr(aplngShiteiKbn) %>)).prop("checked",true);
    $("#rdoDataKubun_" + csLoadCookie("rdoDataKubun", <% cwStr(aplngDataKbn) %>)).prop("checked",true);
    $("#rdoHyojiTanniKubun_" + csLoadCookie("rdoHyojiTanniKubun", <% cwStr(aplngHyojiTanniKbn) %>)).prop("checked",true);
    $("#rdoHyojiJun_" + csLoadCookie("rdoHyojiJun", <% cwStr(aplngHyojiKbn) %>)).prop("checked",true);
    $("#rdoSortJun_" + csLoadCookie("rdoSortJun", <% cwStr(aplngSortKbn) %>)).prop("checked",true);
    <%'表示制御 '%>
    asChangeDataKbn();
    asChangeKikanKbn();
    asChangeShiteiKbn();
    asChangeHyojiJun();
    asChangeMenuCodeShiteiMethod();
    apRangeDateFrom.setWeekName();
    apRangeDateTo.setWeekName();

    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdDownload]").show();
        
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
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function afValidateInput(){
    
    <%'ダウンロードファイル名：不正文字チェック'%>
    $xObj = $("#idDLFileName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }

    <%'対象期間：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateRangeDateFrom_Y");
    var $xFromM = $("#dateRangeDateFrom_M");
    var $xFromD = $("#dateRangeDateFrom_D");
    var $xToY = $("#dateRangeDateTo_Y");
    var $xToM = $("#dateRangeDateTo_M");
    var $xToD = $("#dateRangeDateTo_D");

    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_HIDUKE) %>") {
        if ($("input[name=rdoShiteiKubun]:checked").val() == "<% cwStr(P_CON_KBN_SHITEI_RANGE) %>") {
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
        }
    } else {
        if ($("input[name=rdoShiteiKubun]:checked").val() == "<% cwStr(P_CON_KBN_SHITEI_RANGE) %>") {
            if($xFromY.val() == $xToY.val()) {
                if ($xFromM.val() > $xToM.val()) {
                    alert("月度の範囲指定が誤っています。");
                    $xFromM.focus();
                    return false;
                }
            } else {
                if ($xFromY.val() > $xToY.val()) {
                    alert("月度の範囲指定が誤っています。");
                    $xFromY.focus();
                    return false;
                }
            }
        }
    }
    xFrom = moment($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val());
    xTo = moment($xToY.val() + "/" + $xToM.val() + "/" + $xToD.val());
    <%'店舗選択チェック '%>
    <% If Not apblnIsTenpo Then %>
    $xObj = $("#lngTenpo");
    if ($("#lngTenpo").val() == null) {
        alert("店舗を選択してください。");
        $xObj.focus();
        return false;
    }
    <% End If %>

    <%'生地名：禁則チェック '%>
    $xObj = $("#strKijiName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    
    <%'メニューコード：禁則チェック・半角文字数チェック(14) '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strMenuCodeFrom");
            $xObj2 = $("#strMenuCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateHankakuLength_jQueryObj($xObj, 14)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val() > $xObj2.val()) {
                        alert("コードの範囲指定が誤っています");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strMenuCode");
            $xObj2 = $("#strMenuCodeTemp");
            cfValidateSQL_jQueryObj($xObj);
            cfConvertToHankaku_jQueryObj($xObj);
            <%'空白削除・配列に分解'%>
            var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
            xArray = _.filter(xArray, function(str) {return (str != "")});
            <%'重複CD削除'%>
            xArray.sort();
            xArray = jQuery.unique(xArray);
            $xObj.val(xArray.join("\n"));
            for (var xIdx in xArray) {
                var xTempValue = xArray[xIdx].trim();
                if (xTempValue != "") {
                    $xObj2.val(xTempValue);
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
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

    

    <%'メニュー名：禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#strMenuName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }


    <%'対象期間範囲指定チェック'%>
    if ($("input[name=rdoShiteiKubun]:checked").val() == "<% cwStr(P_CON_KBN_SHITEI_RANGE) %>") {
        if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>") {
            xFrom = moment($xFromY.val() + "/" + $xFromM.val() + "/01");
            xTo = moment($xToY.val() + "/" + $xToM.val() + "/01");
        }
        <% If apblnIsTenpo Then %>
            <%'範囲：1年以内'%>
            if (xTo.diff(xFrom, "year", true) > 1.0) {
                alert("対象期間の範囲は1年以内です");
                return false;
            }
        <% Else %>
            var xTenpoList = $("#lngTenpo").val();
            if (xTenpoList.length > 1 || xTenpoList[0] == 0) {
                <%'範囲：1ヶ月以内'%>
                if (xTo.diff(xFrom, "month", true) >= 1.0) {
                    alert("対象期間の範囲は1ヶ月以内です");
                    return false;
                }
            } else {
                <%'範囲：1年以内'%>
                if (xTo.diff(xFrom, "year", true) >= 1.0) {
                    alert("対象期間の範囲は1年以内です");
                    return false;
                }
            }
            <% End If %>
            if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>") {
                xFrom = moment($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val());
                xTo = moment($xToY.val() + "/" + $xToM.val() + "/" + $xToD.val());
            }
        }
return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
'*  JS関数名    : asChangeMenuCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asChangeMenuCodeShiteiMethod() {
    var xMenuCodeShiteiMethod = $("#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]:checked").val();
    switch (xMenuCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定 or 前方一致
            $("#strMenuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strMenuCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strMenuCode").prop("disabled", true).addClass("txtDisabled");
            $("#idMenuCodeTextArea").hide();
            $("#idMenuCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strMenuCodeFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strMenuCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strMenuCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idMenuCodeText").hide();
            $("#idMenuCodeTextArea").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strMenuCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strMenuCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strMenuCode").prop("disabled", true).addClass("txtDisabled");
            $("#idMenuCodeTextArea").hide();
            $("#idMenuCodeText").show();
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDataKbn
'*  機能概要    : 対象データの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asChangeDataKbn() {
    var xDataKbn = $("input[name=rdoDataKubun]:checked").val();
    switch(xDataKbn){
        case "<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU) %>":
            $("#idDefaultFileName").html("生産計画データ");
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>").prop("disabled", true);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>").prop("disabled", true);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>").prop("disabled", true);
            if ($("input[name=rdoHyojiJun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_SELL) %>" || $("input[name=rdoHyojiJun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>" || $("input[name=rdoHyojiJun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>") {
                $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_KIJI) %>").prop("checked",true);	
            }
            break;
        case "<% cwStr(P_CON_KBN_DATA_SEISAN_JISSEKI) %>":
            $("#idDefaultFileName").html("生産実績データ");
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>").prop("disabled", false);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>").prop("disabled", false);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>").prop("disabled", false);
            break;
        case "<% cwStr(P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI) %>":
            $("#idDefaultFileName").html("生産計画・実績データ");
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_SELL) %>").prop("disabled", false);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_KINGAKU) %>").prop("disabled", false);
            $("#rdoHyojiJun_<% cwStr(P_CON_KBN_SORT_LOSS_AMOUNT) %>").prop("disabled", false);
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKikanKbn
'*  機能概要    : 期間(月度/日付)の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asChangeKikanKbn() {
    if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>") {
        $("#idShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>").html("月度指定");
        $("#idDateFrom_M, #idDateTo_M").html("月度");
        $("#dateRangeDateFrom_D, #dateRangeDateTo_D").hide();
        $("#idDateFrom_D, #idDateTo_D").hide();
        $("#dateRangeDateFrom_W, #dateRangeDateTo_W, #imgRangeDateFrom_Calender, #imgRangeDateTo_Calender").hide();
    } else {
        $("#idShiteiKubun_<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>").html("単日指定");
        $("#idDateFrom_M, #idDateTo_M").html("月");
        $("#dateRangeDateFrom_D, #dateRangeDateTo_D").show();
        $("#idDateFrom_D, #idDateTo_D").show();
        $("#dateRangeDateFrom_W, #dateRangeDateTo_W, #imgRangeDateFrom_Calender, #imgRangeDateTo_Calender").show();
    }

}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiteiKbn
'*  機能概要    : 対象期間範囲指定の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asChangeShiteiKbn(){
    if ($("input[name=rdoShiteiKubun]:checked").val() == "<% cwStr(P_CON_KBN_SHITEI_SINGLE) %>") {
        $("#dateRangeDateTo_Y").prop("disabled",true);
        $("#dateRangeDateTo_M").prop("disabled",true);
        $("#dateRangeDateTo_D").prop("disabled",true);
        $("#imgRangeDateTo_Calender").prop("src","<% cwSTr(G_CON_IMG_CALENDER_DIS) %>");
        $("#imgRangeDateTo_Calender").removeClass("point imgCalender img_button");
    } else {
        $("#dateRangeDateTo_Y").prop("disabled",false);    
        $("#dateRangeDateTo_M").prop("disabled",false);
        $("#dateRangeDateTo_D").prop("disabled",false);
        $("#imgRangeDateTo_Calender").prop("src","<% cwSTr(G_CON_IMG_CALENDER) %>")
        $("#imgRangeDateTo_Calender").addClass("point imgCalender img_button");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeOutputKbn
'*  機能概要    : 表示順変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asChangeHyojiJun() {
    if ($("input[name=rdoHyojiJun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_KIJI) %>") {
        $("#rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC) %>").prop("disabled", true);
        $("#rdoSortJun_<% cwStr(P_CON_KBN_SORT_ASC) %>").prop("checked",true);	
    } else {
        $("#rdoSortJun_<% cwStr(P_CON_KBN_SORT_DESC) %>").prop("disabled", false);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDownload
'*  機能概要    : ダウンロード実行処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asDownload() {

    $("#hidDefaultFileName").val($("#idDefaultFileName").html());
            
    <%'ダウンロード画面情報取得 '%>
    if($("input[name=rdoShiteiKubun]:checked").val() == "<% cwStr(P_CON_KBN_SHITEI_RANGE) %>") {
        if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>") {
            $("#hidDLTargetDate").val(xFrom.format("YYYY年MM月度") + "～" + xTo.format("YYYY年MM月度"));
        } else {
            $("#hidDLTargetDate").val(xFrom.format("YYYY/MM/DD") + "～" + xTo.format("YYYY/MM/DD"));
        }
        $("#hidRangeDateFrom").val(xFrom.format("YYYY/MM/DD"));
        $("#hidRangeDateTo").val(xTo.format("YYYY/MM/DD"));
    } else {
        if ($("input[name=rdoKikanKubun]:checked").val() == "<% cwStr(P_CON_KBN_KIKAN_GATSUDO) %>") {
            $("#hidDLTargetDate").val(xFrom.format("YYYY年MM月度"));
        } else {
            $("#hidDLTargetDate").val(xFrom.format("YYYY/MM/DD"));
        }
        $("#hidRangeDateFrom").val(xFrom.format("YYYY/MM/DD"));
        $("#hidRangeDateTo").val(xTo.format("YYYY/MM/DD"));
    }

    $("#hidDataKbnName").val($("#lblDataKubun_" + $("*[name=rdoDataKubun]:checked").val()).text());	
    $("#hidHyojiTanniKbnName").val($("#lblHyojiTanniKubun_" + $("*[name=rdoHyojiTanniKubun]:checked").val()).text());	
    <% If Not apblnIsTenpo Then %>
    asSetSelectNameList("lngChiku","hidChiku","地区");
    asSetSelectNameList("lngGyotai","hidGyotai","業態");
    asSetSelectNameList("lngTenpo","hidTenpo","店舗");
    <% End If %>
    asSetSelectNameList("lngMenuGroup","hidMenuGroup","メニューグループ");
    asSetSelectNameList("lngMenuBumon","hidMenuBumon","メニュー部門");
    if ($("#strKijiName").val() == "") {
        $("#hidKijiName").val("指定なし");
    } else {
        $("#hidKijiName").val($("#strKijiName").val());
    }	
    <%'メニューコード取得'%>
    switch ($("*[name=lngMenuCodeShiteiMethod]:checked").val()) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
		if ($("#strMenuCodeFrom").val() == "") {
			$("#hidMenuCode").val("指定なし");
    } else {
			$("#hidMenuCode").val($("#strMenuCodeFrom").val());
    }
		break;
	case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
		if ($("#strMenuCode").val() == "") {
			$("#hidMenuCode").val("指定なし");
        } else {
            var xMenuCodeList = $("#strMenuCode").val();
            var xMenuCodeArrayList = xMenuCodeList.split("\n")
            if (xMenuCodeArrayList.length > 1) {
    			$("#hidMenuCode").val(xMenuCodeArrayList[0] + "　他" + (xMenuCodeArrayList.length - 1) + "メニュー");
            } else {
                $("#hidMenuCode").val(xMenuCodeArrayList[0]);
            }
        }
		break;
	case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
		if ($("#strMenuCodeFrom").val() == "") {
			$("#hidMenuCode").val("指定なし");
        } else {
			$("#hidMenuCode").val($("#strMenuCodeFrom").val() + "から始まるメニューコード");
        }		
		break;
	case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
		if ($("#strMenuCodeFrom").val() == "" && $("#strMenuCodeTo").val() == "") {
			$("#hidMenuCode").val("指定なし");
        } else {
			$("#hidMenuCode").val($("#strMenuCodeFrom").val() + "～" + $("#strMenuCodeTo").val());
        }
		break;
    }	
    if ($("#strMenuName").val() == "") {
        $("#hidMenuName").val("指定なし");
    } else {
        $("#hidMenuName").val($("#strMenuName").val());
    }	
    $("#hidHyojiJunName").val($("#lblHyojiJun_" + $("*[name=rdoHyojiJun]:checked").val()).text());	
    $("#hidSortJunName").val($("#lblSortJun_" + $("*[name=rdoSortJun]:checked").val()).text());

    $("#hidShoriMode").val(<% cwStr(P_CON_SHORI_MODE_DOWNLOAD) %>);
    frmKensaku.submit();

}

<%'
'************************************************************************
'*  JS関数名    : asSetSelectNameList
'*  機能概要    : セレクトボックス内テキスト取得処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
%>
function asSetSelectNameList(vSelList,vSelValue, vSelName) {

    var xSelectIdList;
    var xCount;
    xSelectIdList = $("*[name=" + vSelList + "]").val();
    if (xSelectIdList instanceof Array) {
        if (xSelectIdList[0] == "0") {
            $("#" + vSelValue).val("選択無し");
        } else {
            $("#" + vSelValue).val($("*[name=" + vSelList +"] [value='" + xSelectIdList[0] + "']").text());
            if (xSelectIdList.length > 1) {
                xCount = xSelectIdList.length - 1;
                $("#" + vSelValue).val($("#" + vSelValue).val() + "　他" + xCount + vSelName);
            }

        }
    } else {
        $("#" + vSelValue).val($("*[name=" + vSelList +"] [value='" + xSelectIdList + "']").text());
    }
}


// -->
</script>

<%
End Sub
%>
