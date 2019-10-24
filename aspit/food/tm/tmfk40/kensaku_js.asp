<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call csIncludeTenpoSelectHeader_Param("lngTenpoCode_FukushaMoto",agblnDebugMode)
        Call csIncludeTenpo_tmfk40_SelectHeader_Param("lngTenpoCode_FukushaSaki", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(False,agblnDebugMode)
        Call csIncludeTenpo_tmfk40_SearchHeader_Param(True,agblnDebugMode)
        '業態セレクト・検索レイヤを使用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", agblnDebugMode)
	    Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)	
    End If
    'メニューグループセレクトを使用
    Call csIncludeMenuGroupSelectHeader_Param("lngMenuGroup", agblnDebugMode)
    'メニュー部門セレクトを使用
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
var apInsertParameter;
var apFukushaParameter
var apFukushaMeisaiParameter;
var apSyokuzaiSearchParameter;
var apKijunDate;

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
    apKensakuParameter.addCookieDef("lngMenuCodeShiteiMethod");
    apKensakuParameter.addCookieDef("lngKanriTaisyo");
    apKensakuParameter.addCookieDef("blnToriatsukai");
    apKensakuParameter.addCookieDef("blnToriatsukaiMae");
    apKensakuParameter.addCookieDef("blnToriatsukaiEnd");
    apKensakuParameter.addCookieDef("blnMochikomiAri");
    apKensakuParameter.addCookieDef("blnMochidashiAri");
    apMeisaiParameter = cfCreateParameterObj();
    apFukushaParameter = cfCreateParameterObj("frmFukushaLayer");
    apFukushaMeisaiParameter = cfCreateParameterObj();
    apSyokuzaiSearchParameter = cfCreateParameterObj("frmSyokuzaiSearchLayer");
    <%'DateObj取得'%>
    apKijunDate = cfCreateDateObj("dateKijunDate", "基準日","","<% cwStr(P_CON_MIN_YEAR)%>","<% cwStr(P_CON_MAX_YEAR)%>");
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

        case "imgCmdCopy":    <%'『複写登録』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            $("#idFukushaKensaku").show();
            $("#idFukushaArea_MeisaiWrapper").html("");
            $("#idCommonMessageBlock_Fukusha").hide();
            $("#imgUpdate_Copy").hide();
            asShowLayer("divCopyLayer");
            <%'画面初期化'%>
            asInitiate_Copy();
            break;

        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateInput_MeisaiSearch()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;

        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;

        case "imgKijunDate_Calender":    <%' 『基準日』（カレンダー） '%>
            apKijunDate.showCalendar();
            break;

        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;

        case "imgSearch_Fukusha": <%'『検索』（複写登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Copy()) {
                break;
            }
            <%'検索実行 '%>
            asFukushaSearch();
            break;

        case "imgClear_Fukusha":　<%'『クリア』（複写登録レイヤ・ボタン） '%>           
            <%'画面初期化'%>
            asInitiate_Copy();
            break;     

        case "imgSearchAgain_Copy":         <%'『再検索』（複写登録レイヤ・ボタン） '%>    
            $('#idFukushaKensaku').show();
            $("#imgUpdate_Copy").hide();
            $('#idFukushaArea_MeisaiWrapper').hide();
            break;     
            
        case "imgSearch_Syokuzai": <%'『検索』食材検索レイヤ・ボタン） '%>

            <%'入力値を検証する '%>
            if (!afValidateInput_Syokuzai()) {
                break;
            }
            <%'検索実行 '%>
            asSyokuzaiSearch();
            break;      

        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $("#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]").click(asChangeMenuCodeShiteiMethod);
    $("#idSyokuzaiCodeShiteiMethod input[name=lngSyokuzaiCodeShiteiMethod]").click(asChangeSyokuzaiCodeShiteiMethod);
    <%'管理対象 '%>
    $("#idKanriTaisyo input[name=lngKanriTaisyo]").click(asChangeKanriTaisyo);
    $("#idKanriTaisyo input[name=blnMochikomiAri]").click(asChangeCheckMochikomiAri);
    $("#idKanriTaisyo input[name=blnMochidashiAri]").click(asChangeCheckMochidashiAri);
    <%'カレンダーの設定 '%>
    $("#dateKijunDate_Y, #dateKijunDate_M, #dateKijunDate_D").change(apKijunDate.setWeekName);
    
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("input[name='lngMenuCodeShiteiMethod']").val([csLoadCookie("lngMenuCodeShiteiMethod", <% cwStr(aplngMenuCodeMethod)%>)]);
    $("input[name='lngKanriTaisyo']").val([csLoadCookie("lngKanriTaisyo", <% cwStr(aplngKanriTaisyo)%>)]);
    $("#blnToriatsukai").prop("checked", (csLoadCookie("blnToriatsukai", <% cwStr(cfIIf(apblnToriatsukai, "1", "0")) %>) == "1"));
    $("#blnToriatsukaiMae").prop("checked", (csLoadCookie("blnToriatsukaiMae", <% cwStr(cfIIf(apblnToriatsukaiMae, "1", "0")) %>) == "1"));
    $("#blnToriatsukaiEnd").prop("checked", (csLoadCookie("blnToriatsukaiEnd", <% cwStr(cfIIf(apblnToriatsukaiEnd, "1", "0")) %>) == "1"));
    $("#blnMochikomiAri").prop("checked", (csLoadCookie("blnMochikomiAri", <% cwStr(cfIIf(apblnMochikomiAri, "1", "0")) %>) == "1"));
    $("#blnMochidashiAri").prop("checked", (csLoadCookie("blnMochidashiAri", <% cwStr(cfIIf(apblnMochidashiAri, "1", "0")) %>) == "1"));    <%'表示制御 '%>
    asChangeMenuCodeShiteiMethod();
    asChangeKanriTaisyo();
    apKijunDate.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdCopy]").show();
        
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput(){
    
    var $xObj;
    var $xObj2;
    
    <%'メニューグループ　選択チェック '%>
    $xObj = $("#lngMenuGroup");
    if (!cfValidateSelected_jQueryObj($xObj,"メニューグループ","")) {
        return false;
    }
    if ($xObj.val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, 'メニューグループ'));
        $xObj.focus();
        return false;
    }

    <%'メニュー部門　選択チェック '%>
    $xObj = $("#lngMenuBumon");
    if (!cfValidateSelected_jQueryObj($xObj,"メニュー部門","")) {
        return false;
    }
    if ($xObj.val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, 'メニュー部門'));
        $xObj.focus();
        return false;
    }
    
    <%'基準日日付妥当性チェック・大小比較チェック '%>
    var $xDateY = $("#dateKijunDate_Y");
    var $xDateM = $("#dateKijunDate_M");
    var $xDateD = $("#dateKijunDate_D");
    if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
    }

    <%'取扱メニュー：1つ以上選択されていること '%>
    if ($("#blnToriatsukai").prop('checked')==false){
        if ($("#blnToriatsukaiMae").prop('checked')==false){
            if ($("#blnToriatsukaiEnd").prop('checked')==false){
                alert(cfReplaceMessage(MSG_ERR001, '取扱メニュー'));
                return false;
            }
        }
    }

    <%'メニューコード：半角文字数チェック(14)・大小比較チェック '%>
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
    <%'メニュー名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strMenuName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }


    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
'*  JS関数名    : asChangeKanriTaisyo
'*  機能概要    : 管理対象ラジオボタンの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeKanriTaisyo() {
    var xKanriTaisyo = $("#idKanriTaisyo input[name=lngKanriTaisyo]:checked").val();
    switch (xKanriTaisyo) {
        case "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>":
            //店舗生産選択　持込み有り＆持ち出し有り　活性化
            $("#blnMochikomiAri").prop("disabled", false).removeClass("txtDisabled");
            $("#blnMochidashiAri").prop("disabled", false).removeClass("txtDisabled");
            $("#txtMochikomiAri").css("color","black");
            $("#txtMochidashiAri").css("color","black");
            break;
        default:
            //店舗生産以外選択　持込み有り＆持ち出し有り　非活性化
            $("#blnMochikomiAri").prop("disabled", true).addClass("txtDisabled");
            $("#blnMochidashiAri").prop("disabled", true).addClass("txtDisabled");
            $("#txtMochikomiAri").css("color","gray");
            $("#txtMochidashiAri").css("color","gray");
            $("#blnMochikomiAri").prop("checked", false);
            $("#blnMochidashiAri").prop("checked", false);
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckMochikomiAri
'*  機能概要    : 持込み有りチェックボックスの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeCheckMochikomiAri() {
    var xMochikomiAri = $("#idKanriTaisyo input[name=blnMochikomiAri]").prop('checked')
    var xMochidashiAri = $("#idKanriTaisyo input[name=blnMochidashiAri]").prop('checked')

    if (xMochikomiAri == true){
        if (xMochidashiAri == true){
            $("#idKanriTaisyo input[name=blnMochidashiAri]").prop('checked',false);
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckMochidashiAri
'*  機能概要    : 持出し有りチェックボックスの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeCheckMochidashiAri() {
    var xMochikomiAri = $("#idKanriTaisyo input[name=blnMochikomiAri]").prop('checked')
    var xMochidashiAri = $("#idKanriTaisyo input[name=blnMochidashiAri]").prop('checked')

    if (xMochikomiAri == true){
        if (xMochidashiAri == true){
            $("#idKanriTaisyo input[name=blnMochikomiAri]").prop('checked',false);
        }
    }
}



<%
'******
'*----- 明細表示部のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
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
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk40/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
           apMeisaiParameter.addFormDefById("lngMenuCode_" + xIdx);
           apMeisaiParameter.addFormDefById("idKanriTaisyo_0_" + xIdx); <%'ラジオボタンは同じnameのどれか１つのid'%>
           apMeisaiParameter.addFormDefById("blnMochikomiAri_" + xIdx);
           apMeisaiParameter.addFormDefById("blnMochidashiAri_" + xIdx);
           apMeisaiParameter.addFormDefById("hidSyokuzaiCode_" + xIdx);
           apMeisaiParameter.addFormDefById("hidSyokuzaiName_" + xIdx);
        }
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_NO_MENU_DATA) %>:
        <%' メニューマスタにデータ無し '%>
        asShowMessage("<% Response.Write (Replace(MSG_INF005, "{0}", "メニュー")) %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write MSG_ERR057 %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        
        var xKanriTaisyo = $("#idKanriTaisyo_" + xIdx + " input[name=lngKanriTaisyo_" + xIdx + "]:checked").val();
        var xMochikomiAri = $("#idKanriTaisyo_" + xIdx + " input[name=blnMochikomiAri_" + xIdx + "]").prop('checked');
        
        if ($("#hidSyokuzaiCode_" + xIdx).val() == ""){
            switch (xKanriTaisyo) {
                case "<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>":
                    alert("持込み用食材が設定されていない持込み対象メニューが存在します");
                    return false;
                    break;
                case "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>":
                    if (xMochikomiAri == true){
                        alert("持込み用食材が設定されていない持込み対象メニューが存在します");
                        return false;
                    }
                    break;
            }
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
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    
    <%'入力値を検証する '%>
    if (!afValidateInput_MeisaiSearch()) {
        if (vObj.tagName.toLowerCase() == "select") {
            vObj.value = vObj.prevValue;
        }
        return;
    }
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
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
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmfk40/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tmfk40/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}
<%
'************************************************************************
'*  JS関数名    : afClickIkkatsuSettei
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afClickIkkatsuSettei() {
    var xKanriTaisyo = $("#idKanriTaisyoAll input[name=lngKanriTaisyoAll]:checked").val();
    var xMochikomiAri = $("#idKanriTaisyoAll input[name=blnMochikomiAriAll]").prop('checked');
    var xMochidashiAri = $("#idKanriTaisyoAll input[name=blnMochidashiAriAll]").prop('checked');
    var xKanreiTaisyoName
    var xSyokuzaiClearFlag = false;
    var xMessage = "" ;
    switch (xKanriTaisyo) {
        case "<% cwStr(P_CON_KANRITAISYO_TAISYOGAI) %>":
            xKanreiTaisyoName = "対象外"
            xSyokuzaiClearFlag = true;
            break;
        case "<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>":
            xKanreiTaisyoName = "持込みのみ"
            break;
        case "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>":
            if (xMochikomiAri == true){
                xKanreiTaisyoName = "店舗生産（持込み有り）"
            }else{
                if (xMochidashiAri == true){
                    xKanreiTaisyoName = "店舗生産（持出し有り）"
                    xSyokuzaiClearFlag = true;
                }else{
                    xKanreiTaisyoName = "店舗生産"
                    xSyokuzaiClearFlag = true;
                }
            }
            break;
    }
 
    xMessage = "現在表示されているメニューの管理対象を全て\n[" + xKanreiTaisyoName + "]に変更します。\nよろしいですか？"
    if (xSyokuzaiClearFlag == true){
        xMessage = xMessage + " \n※持込み用食材情報もクリアされます。"
    }
    if (!confirm(xMessage)){
        return;
    }
 
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        
        $("#idKanriTaisyo_" + xIdx + " input[name=lngKanriTaisyo_" + xIdx + "]").val([xKanriTaisyo]);
        if (xKanriTaisyo == "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>"){
            $("#idKanriTaisyo_" + xIdx + " input[name=blnMochikomiAri_" + xIdx + "]").prop("checked", xMochikomiAri);
            $("#idKanriTaisyo_" + xIdx + " input[name=blnMochidashiAri_" + xIdx + "]").prop("checked", xMochidashiAri);
        }else{
            $("#idKanriTaisyo_" + xIdx + " input[name=blnMochikomiAri_" + xIdx + "]").prop("checked",false);
            $("#idKanriTaisyo_" + xIdx + " input[name=blnMochidashiAri_" + xIdx + "]").prop("checked",false);
        }
        asChangeKanriTaisyoMeisai("_" + xIdx, false)
    }
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKanriTaisyoMeisai
'*  機能概要    : 管理対象ラジオボタンの変更時処理
'*  引数        : vIdx                行番号
'*  引数        : vMessageDisplayFlag 食材クリアの確認メッセージを表示するかのフラグ
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeKanriTaisyoMeisai(vIdx, vMessageDisplayFlag) {
    var xKanriTaisyo_prev  = $("#hidKanriTaisyo" + vIdx).val();
    var xKanriTaisyo = $("#idKanriTaisyo" + vIdx + " input[name=lngKanriTaisyo" + vIdx + "]:checked").val();
    var xMochikomiAri = $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked')
    var xSyokuzaiDisplayFlag = false
    
    <%'食材選択ボタン表示判定'%>
   if (vIdx != 'All'){
       switch (xKanriTaisyo) {
           case "<% cwStr(P_CON_KANRITAISYO_MOCHIKOMI) %>":
               xSyokuzaiDisplayFlag = true;
               break;
           case "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>":
               if (xMochikomiAri == true){
                   xSyokuzaiDisplayFlag = true;
                   break;
               }
       }
   
      <%'食材クリアの確認'%>
        if (xSyokuzaiDisplayFlag == false){
            if ($("#hidSyokuzaiCode" + vIdx).val()!=''){
                if (vMessageDisplayFlag == true){
                    if (confirm("選択されている持込み用食材情報がクリアされます。よろしいですか？")){
                        $("#hidSyokuzaiCode" + vIdx).val('')
                        $("#lblSyokuzaiName" + vIdx).text('')
                        $("#hidSyokuzaiName" + vIdx).val('')
                        $("#divClear" + vIdx).css("display", "none");
                    }else{
                        $("#idKanriTaisyo" + vIdx + " input[name=lngKanriTaisyo" + vIdx + "]").val([xKanriTaisyo_prev]);
                        return false;
                    }
                }else{
                    $("#hidSyokuzaiCode" + vIdx).val('')
                    $("#lblSyokuzaiName" + vIdx).text('')
                    $("#hidSyokuzaiName" + vIdx).val('')
                    $("#divClear" + vIdx).css("display", "none");
                }
            }
        }
        $("#hidKanriTaisyo" + vIdx).val(xKanriTaisyo);
    
        if (xSyokuzaiDisplayFlag == true){
            $("#divSentaku" + vIdx).css("display", "block");
        }else{  
            $("#divSentaku" + vIdx).css("display", "none");
        }
    }

    switch (xKanriTaisyo) {
        case "<% cwStr(P_CON_KANRITAISYO_TENPOSEISAN) %>":
            //店舗生産選択　持込み有り＆持ち出し有り　活性化
            $("#blnMochikomiAri" + vIdx).prop("disabled", false);
            $("#blnMochidashiAri" + vIdx).prop("disabled", false);
            $("#txtMochikomiAri" + vIdx).css("color","black");
            $("#txtMochidashiAri" + vIdx).css("color","black");
            break;
        default:
            //店舗生産以外選択　持込み有り＆持ち出し有り　非活性化
            $("#blnMochikomiAri" + vIdx).prop("disabled", true);
            $("#blnMochidashiAri" + vIdx).prop("disabled", true);
            $("#txtMochikomiAri" + vIdx).css("color","gray");
            $("#txtMochidashiAri" + vIdx).css("color","gray");
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckMochikomiAriMeisai
'*  機能概要    : 持込み有りチェックボックスの変更時処理
'*  引数        : vIdx 行番号 (All or _行番号)
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeCheckMochikomiAriMeisai(vIdx) {
    var xMochikomiAri = $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked')
    var xMochidashiAri = $("#idKanriTaisyo" + vIdx + " input[name=blnMochidashiAri" + vIdx + "]").prop('checked')

    <%'食材クリアの確認'%>
    if (vIdx != 'All'){
        if (xMochikomiAri == false){
            if ($("#hidSyokuzaiCode" + vIdx).val()!=''){
                if (confirm("選択されている持込み用食材情報がクリアされます。よろしいですか？")){
                    $("#hidSyokuzaiCode" + vIdx).val('')
                    $("#lblSyokuzaiName" + vIdx).text('')
                    $("#hidSyokuzaiName" + vIdx).val('')
                    $("#divClear" + vIdx).css("display", "none");
                }else{
                    <%'チェックを元に戻す'%>
                    $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop("checked", true);
                    return false;
                }
            }
        }
    }
    if (xMochikomiAri == true){
        if (xMochidashiAri == true){
            $("#idKanriTaisyo" + vIdx + " input[name=blnMochidashiAri" + vIdx + "]").prop('checked',false);
        }
    } 

    if (vIdx != 'All'){
        if ($("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked')==true){
            $("#divSentaku" + vIdx).css("display", "block");    
        }else{
            $("#divSentaku" + vIdx).css("display", "none");        
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCheckMochidashiAriMeisai
'*  機能概要    : 持出し有りチェックボックスの変更時処理
'*  引数        : vIdx 行番号 (All or _行番号)
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeCheckMochidashiAriMeisai(vIdx) {
    var xMochikomiAri = $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked')
    var xMochidashiAri = $("#idKanriTaisyo" + vIdx + " input[name=blnMochidashiAri" + vIdx + "]").prop('checked')

    if (xMochikomiAri == true){
        if (xMochidashiAri == true){
            <%'食材クリアの確認'%>
            if (vIdx != 'All'){
                if ($("#hidSyokuzaiCode" + vIdx).val()!=''){
                    if (confirm("選択されている持込み用食材情報がクリアされます。よろしいですか？")){
                        $("#hidSyokuzaiCode" + vIdx).val('')
                        $("#lblSyokuzaiName" + vIdx).text('')
                        $("#hidSyokuzaiName" + vIdx).val('')
                        $("#divClear" + vIdx).css("display", "none");
                    }else{
                        <%'チェックを元に戻す'%>
                        $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop("checked", true);
                        $("#idKanriTaisyo" + vIdx + " input[name=blnMochidashiAri" + vIdx + "]").prop('checked',false);
                        return false;
                    }
                }
            }
            $("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked',false);
        }
    }

    if (vIdx != 'All'){
        if ($("#idKanriTaisyo" + vIdx + " input[name=blnMochikomiAri" + vIdx + "]").prop('checked')==true){
            $("#divSentaku" + vIdx).css("display", "block");    
        }else{
            $("#divSentaku" + vIdx).css("display", "none");        
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : afSyokuzaiClear
'*  機能概要    : 食材クリアボタン押下時処理
'*  引数        : vIdx 行番号
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afSyokuzaiClear(vIdx) {
    if (!confirm("持込み食材情報をクリアします。よろしいですか？")){
        return false;
    }
    $("#hidSyokuzaiCode_" + vIdx).val('')
    $("#lblSyokuzaiName_" + vIdx).text('')
    $("#hidSyokuzaiName_" + vIdx).val('')
    $("#divClear_" + vIdx).css("display", "none");
    cfClosePopup();
}

<%
'******
'*----- 複写登録レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitiate_Copy
'*  機能概要    : 複写レイヤ画面の初期化
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    %>
function asInitiate_Copy(){
    document.frmFukushaLayer.reset();
    $("#lngTenpoCode_FukushaMoto").val($("#lngTenpo").val());
    cfLoadSelect_lngTenpoCode_FukushaSaki();
}
<%'
'************************************************************************
'*  JS関数名    : afValidateInput_Copy
'*  機能概要    : 入力検索条件を検証する(複写登録レイヤ検索時)
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
    %>
function afValidateInput_Copy(){
    if( $("#lngTenpoCode_FukushaSaki").val() == null ){
        alert("複写先店舗を選択してください");
        $("#lngTenpoCode_FukushaSaki").focus();
        return false;
    }
    return true;
}
    
<%'
'************************************************************************
'*  JS関数名    : asFukushaSearch
'*  機能概要    : 複写登録レイヤの検索処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asFukushaSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idFukushaKensaku").hide();
    $("#idMessageBlock_Copy").hide();
    $("#imgUpdate_Copy").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()    
    <%'パラメータ取得 '%>
    var xDataMap = apFukushaParameter.getDataMap();
    xDataMap["strTenpoName_FukushaMoto"] = afAjaxSearch_EscapeSJIS($("#lngTenpoCode_FukushaMoto :selected").html());
    asDebugShowMap(xDataMap, "asFukushaSearch");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idFukushaArea_MeisaiWrapper"
        ,name       : "asFukushaSearch"
        ,url        : "../tmfk40/kensakuAjax_copyLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asFukushaSearch_success
        ,error      : asFukushaSearch_error
        ,complete   : asFukushaSearch_complete
    });
}

function asFukushaSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_Fukusha").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#idFukushaArea_MeisaiWrapper").show();    
            $("#imgUpdate_Copy").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apFukushaMeisaiParameter.initialize();
            apFukushaMeisaiParameter.addFormDefById("intCurrentPage_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("intMeisaiDisplayCount_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("strWorkCreateDate_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("lngRecordCnt_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("hidCurrentPage_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("hidMaxPage_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("strSourceId_Fukusha");
            apFukushaMeisaiParameter.addFormDefById("lngTenpoCode_FukushaMoto");
            apFukushaMeisaiParameter.addFormDefById("strTenpoName_FukushaMoto");
            apFukushaMeisaiParameter.addFormDefById("lngGyotaiCode_FukushaMoto");
            apFukushaMeisaiParameter.addFormDefById("strGyotaiName_FukushaMoto");
            apFukushaMeisaiParameter.addFormDefById("lngFukushaMotoSetteiKensu");
            apFukushaMeisaiParameter.addFormDefById("intFukushaMeisaiCheckedFlg");
            var xlngRecordCnt = $("#lngRecordCnt_Fukusha").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apFukushaMeisaiParameter.addFormDefById("blnFukushaSentakuFlg_" + xIdx);
                apFukushaMeisaiParameter.addFormDefById("lngFukushaSakiTenpoCode_" + xIdx);
                apFukushaMeisaiParameter.addFormDefById("lngFukushaSakiShiyouMenuKubun_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
                asShowMessage_Fukusha("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_NO_DATA_FUKUSYA) %>:
            <%' データ無し '%>
            asShowMessage_Fukusha("<% Response.Write P_CON_MSG_ERR001 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Fukusha("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asFukushaSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Fukusha("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#idFukushaArea_MeisaiWrapper").html(responseText);
    $("#idFukushaArea_MeisaiWrapper").show();
    <%End If%>
    }
function asFukushaSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    $("#idFukushaKensaku").hide();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_FukushaSearch
'*  機能概要    : 複写明細再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asReDisplay_FukushaSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId_Fukusha").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val() - 1);
                break;
            case "intCurrentPage_Fukusha":              <%'指定ページへ移動'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val() - 0 + 1);
                break;
        }
    }
    <%' 明細Divを非表示 '%>
    $("#idFukushaArea_MeisaiWrapper").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apFukushaMeisaiParameterの初期化(パラメータ項目探索)は、asFukushaSearch_success内で実施。'%>
    var xDataMap = apFukushaMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount_Fukusha"] = xDataMap["intMeisaiDisplayCount_Fukusha"];
    xDataMap["intCurrentPage_Fukusha"] = xDataMap["hidCurrentPage_Fukusha"];
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_FukushaSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_FukushaSearch"
        ,name       : "asReDisplay_FukushaSearch"
        ,url        : "../tmfk40/kensakuAjax_copyLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asFukushaSearch_success
        ,error      : asFukushaSearch_error
        ,complete   : asFukushaSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asInsert_Fukusha
'*  機能概要    : 複写登録処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInsert_Fukusha(vObj) {

    <%'入力検索条件を検証する '%>
    if (!afValidateInput_FukushaInsert()) {
        return;
    }
    if (!confirm("複写登録します。よろしいですか？\n\n複写登録は、現在の設定内容を全て削除し、複写元の設定内容で上書きされます。\n（使用ﾒﾆｭｰが同一かどうかは関係なく、ﾒﾆｭｰｺｰﾄﾞで判断して複写を行います）")){
        return;
    }

    if (vObj != undefined) {
        $("#strSourceId_Fukusha").val(vObj.id);
    }
    <%' 検索・明細Divを非表示 '%>
    $("#idFukushaKensaku").hide();
    $("#idFukushaArea_MeisaiWrapper").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apFukushaMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apFukushaMeisaiParameter.getDataMap();
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_FukushaSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idFukushaArea_MeisaiWrapper"
        ,name       : "asInsert_Fukusha"
        ,url        : "../tmfk40/kensakuAjax_copyLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asFukushaInsert_success
        ,error      : asFukushaInsert_error
        ,complete   : asFukushaInsert_complete
    });
}
function asFukushaInsert_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_Fukusha").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#idFukushaArea_MeisaiWrapper").show();    
            $("#imgUpdate_Copy").hide();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Fukusha("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Fukusha("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asFukushaInsert_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Fukusha("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#idFukushaArea_MeisaiWrapper").html(responseText);
    $("#idFukushaArea_MeisaiWrapper").show();
    <%End If%>
    }
function asFukushaInsert_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    $("#idFukushaKensaku").hide();
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_FukushaInsert
'*  機能概要    : 入力条件を検証する(複写登録レイヤ登録前)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput_FukushaInsert(){

    <%' 複写先店舗チェックボックス必須チェック '%>
    var xFlg_Checked = 0;
    for( var xIdx = 0 ; xIdx < $(".blnFukushaSentakuFlg").length ; xIdx++ ){
        if( $(".blnFukushaSentakuFlg")[xIdx].checked == true ){
            xFlg_Checked = 1
        }
    }
    if($("#intFukushaMeisaiCheckedFlg").val() == 0 && xFlg_Checked == 0 ){
        alert("複写先店舗を１つ以上選択してください");
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Fukusha
'*  機能概要    : 指定メッセージを表示する（複写）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowMessage_Fukusha(vMessage) {
    $("#spanJyokenMessage_Fukusha").html(vMessage);
    $("#idCommonMessageBlock_Fukusha").show();
    $("#imgUpdate_Copy").hide();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize_Copy
'*  機能概要    : 複写登録レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize_Copy(vResetFlg) {
    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#idFukushaKensaku").show();
}




<%
'******
'*----- 食材検索レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSyokuzaiSearchLayer
'*  機能概要    : 持込み用食材検索レイヤ表示(ajax)
'*  引数        : vIdx 行番号 
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asOpenPopupSyokuzaiSearchLayer(vIdx) {
    $("#lngSyokuzaiIndex").val(vIdx);
    <%' 検索条件部初期化 '%>
    asInitialize_SyokuzaiSearch();
    <%' 食材検索処理実行 '%>
    asSyokuzaiSearch();
    asShowLayer("divSyokuzaiSearchLayer");
}
<%'
'************************************************************************
'*  JS関数名    : asSyokuzaiSearch
'*  機能概要    : 食材検索レイヤの検索処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asSyokuzaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idSyokuzaiSearch_MeisaiWrapper").hide();    
    $("#idCommonMessageBlock_SyokuzaiSearch").hide();
    $("#hidCurrentPage_SyokuzaiSearch").val(1);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()    
    <%'パラメータ取得 '%>
    var xDataMap = apSyokuzaiSearchParameter.getDataMap();
    xDataMap["lngTenpoCode_SyokuzaiSearch"] = $("#lngTenpo").val();
    asDebugShowMap(xDataMap, "apSyokuzaiSearchParameter");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#idSyokuzaiSearch_MeisaiWrapper"
        ,name       : "asSyokuzaiSearch"
        ,url        : "../tmfk40/kensakuAjax_syokuzaiSearchLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asSyokuzaiSearch_success
        ,error      : asSyokuzaiSearch_error
        ,complete   : asSyokuzaiSearch_complete
    });
}

function asSyokuzaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult_SyokuaiSearch").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Divを表示 '%>
            $("#idSyokuzaiSearch_MeisaiWrapper").show();    
            break;
        case <% cwStr(P_CON_RESULT_CODE_NO_DATA_SHOKUZAIMASTER) %>:
            <%' データ無し '%>
            asShowMessage_SyokuzaiSearch("<% Response.Write P_CON_MSG_INF001 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_SyokuzaiSearch("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_SyokuzaiSearch("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_SyokuzaiSearch("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asSyokuzaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_SyokuzaiSearch("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#idSyokuzaiSearch_MeisaiWrapper").html(responseText);
    $("#idSyokuzaiSearch_MeisaiWrapper").show();
    <%End If%>
    }
function asSyokuzaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_SyokuzaiSearch
'*  機能概要    : 食材検索明細再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asReDisplay_SyokuzaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId_SyokuzaiSearch").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_SyokuzaiSearch":   <%'先頭ページに戻る'%>
                $("#hidCurrentPage_SyokuzaiSearch").val(1);
                break;
            case "imgPagePrev_SyokuzaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage_SyokuzaiSearch").val($("#intCurrentPage_SyokuzaiSearch").val() - 1);
                break;
            case "intCurrentPage_SyokuzaiSearch":              <%'指定ページへ移動'%>
                $("#hidCurrentPage_SyokuzaiSearch").val($("#intCurrentPage_SyokuzaiSearch").val());
                break;
            case "imgPageNext_SyokuzaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage_SyokuzaiSearch").val($("#intCurrentPage_SyokuzaiSearch").val() - 0 + 1);
                break;
            case "imgPageNext2_SyokuzaiSearch":   <%'最終ページに進む'%>
                $("#hidCurrentPage_SyokuzaiSearch").val($("#hidMaxPage_SyokuzaiSearch").val());
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idSyokuzaiSearch_MeisaiWrapper").hide();    
    $("#idCommonMessageBlock_SyokuzaiSearch").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()    
    <%'パラメータ取得 '%>
    var xDataMap = apSyokuzaiSearchParameter.getDataMap();
    xDataMap["lngTenpoCode_SyokuzaiSearch"]     = $("#lngTenpo").val();
    xDataMap["intDisplayCount_SyokuzaiSearch"]  = $("#hidDisplayCount_SyokuzaiSearch").val();
    xDataMap["strSyokuzaiCodeFrom"]             = $("#hidSyokuzaiCodeFrom").val();
    xDataMap["strSyokuzaiCodeTo"]               = $("#hidSyokuzaiCodeTo").val();
    xDataMap["strSyokuzaiCode"]                 = $("#hidSyokuzaiCode").val();
    xDataMap["lngSyokuzaiCodeShiteiMethod"]     = $("#hidSyokuzaiCodeShiteiMethod").val();
    xDataMap["strSyokuzaiName"]                 = afAjaxSearch_EscapeSJIS($("#hidSyokuzaiName").val());
    asDebugShowMap(xDataMap, "apSyokuzaiSearchParameter");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idSyokuzaiSearch_MeisaiWrapper"
        ,name       : "asSyokuzaiSearch"
        ,url        : "../tmfk40/kensakuAjax_syokuzaiSearchLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asSyokuzaiSearch_success
        ,error      : asSyokuzaiSearch_error
        ,complete   : asSyokuzaiSearch_complete
    });

}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_SyokuzaiSearch
'*  機能概要    : 指定メッセージを表示する（食材検索）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asShowMessage_SyokuzaiSearch(vMessage) {
    $("#spanJyokenMessage_SyokuzaiSearch").html(vMessage);
    $("#idCommonMessageBlock_SyokuzaiSearch").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize_SyokuzaiSearch
'*  機能概要    : 食材検索レイヤの表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asInitialize_SyokuzaiSearch(){
    document.frmSyokuzaiSearchLayer.reset();
    asChangeSyokuzaiCodeShiteiMethod();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
    var xSyokuzaiCodeShiteiMethod = $("#idSyokuzaiCodeShiteiMethod input[name=lngSyokuzaiCodeShiteiMethod]:checked").val();
    switch (xSyokuzaiCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定 or 前方一致
            $("#strSyokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strSyokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strSyokuzaiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idSyokuzaiCodeTextArea").hide();
            $("#idSyokuzaiCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strSyokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strSyokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strSyokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idSyokuzaiCodeText").hide();
            $("#idSyokuzaiCodeTextArea").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strSyokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strSyokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strSyokuzaiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idSyokuzaiCodeTextArea").hide();
            $("#idSyokuzaiCodeText").show();
            break;
    }
}<%
'************************************************************************
'*  JS関数名    : afValidateInput_Syokuzai
'*  機能概要    : 入力検索条件を検証する(食材検索レイヤ検索時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afValidateInput_Syokuzai(){
       
    <%'コード：半角文字数チェック(13)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idSyokuzaiCodeShiteiMethod input[name=lngSyokuzaiCodeShiteiMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strSyokuzaiCodeFrom");
            $xObj2 = $("#strSyokuzaiCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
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
            $xObj = $("#strSyokuzaiCode");
            $xObj2 = $("#strSyokuzaiCodeTemp");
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
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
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
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strSyokuzaiName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afOnClickLink_SyokuzaiSearch
'*  機能概要    : 食材検索結果リンク選択時処理
'*  引数        : vSyokuzaiCode : リンク押下食材CD
'*              : vSyokuzaiName : リンク押下食材名称
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
%>
function afOnClickLink_SyokuzaiSearch(vSyokuzaiCode,vSyokuzaiName) {
    var vOpenIndex
    vOpenIndex = $("#lngSyokuzaiIndex").val();
    $("#hidSyokuzaiCode_" + vOpenIndex).val(vSyokuzaiCode)
    $("#hidSyokuzaiName_" + vOpenIndex).val(vSyokuzaiName)
    $("#lblSyokuzaiName_" + vOpenIndex).text(vSyokuzaiName)
    $("#divClear_" + vOpenIndex).css("display", "block");
    cfClosePopup();
}

// -->
</script>
<%
End Sub
%>
