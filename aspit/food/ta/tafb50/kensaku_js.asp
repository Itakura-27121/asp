<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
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
    apKensakuParameter.addCookieDef("rdoDateType");
    apKensakuParameter.addCookieDef("rdoDateKikan");
    apKensakuParameter.addCookieDef("rdoDispOrder");
    

    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apUpdateDateFrom = cfCreateDateObj("dateUpdateDateFrom", "対象From");
    apUpdateDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apUpdateDateTo = cfCreateDateObj("dateUpdateDateTo", "対象To");
    apUpdateDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function(){
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgUpdateDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apUpdateDateFrom.showCalendar();
            break;
        case "imgUpdateDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            apUpdateDateTo.showCalendar();
            break;
        case "imgClear_Receipt":    <%' 『クリア』（ボタン） '%>
            if (confirm(MSG_COMF010) == true) {
                $("#idTextAreaReason").val("");
            }
            break;

        case "imgUpdate_Receipt":    <%' 『更新』（ボタン） '%>

        var $xReason = $("#idTextAreaReason");
            if (!cfValidateZenkakuLength_jQueryObj($xReason, 200)) {
                break;
            }
            if ($xReason.val().indexOf('\'') != -1){
                alert("不正な文字が使用されています");
                break;
            }
            if ($xReason.val().indexOf('\,') != -1){
                alert("不正な文字が使用されています");
                break;
            }
            if (confirm(MSG_COMF003)) {
                asUpdate_Meisai();
            }
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
                asChangeDateType();
                asChangeDateKikan();
            }
            break;
        }
        


        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $("#idTantoushaCodeShiteiMethod input[name=lngTantoushaCodeShiteiMethod]").live("click",asChangeTantoushaCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $("#dateUpdateDateFrom_Y, #dateUpdateDateFrom_M, #dateUpdateDateFrom_D").live("click", apUpdateDateFrom.setWeekName);
    $("#dateUpdateDateTo_Y, #dateUpdateDateTo_M, #dateUpdateDateTo_D").live("click", apUpdateDateTo.setWeekName);

    <%'表示初期化処理 '%>
    asInitialize(false);
})

// 指定日時の単位を変更時
$("*[name=rdoDateType]").click(function(){
    asChangeDateType();
})

// 指定日時の期間を変更時
$("*[name=rdoDateKikan]").click(function(){
    asChangeDateKikan();
})

// 開始日の曜日取得
function afGetYoubi_From() {
    <% csGetDayname "$('#dateUpdateDateFrom_Y')[0]", "$('#dateUpdateDateFrom_M')[0]", "$('#dateUpdateDateFrom_D')[0]","dateUpdateDateFrom_W" %>
    }

// 終了日の曜日取得
function afGetYoubi_To() {
    <% csGetDayname "$('#dateUpdateDateTo_Y')[0]", "$('#dateUpdateDateTo_M')[0]", "$('#dateUpdateDateTo_D')[0]","dateUpdateDateTo_W" %>
    }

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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    var xValue;
    xValue = csLoadCookie("rdoDateType", 3);
    $("#rdoDateType_" + xValue).attr('checked', 'checked');
    $("#rdoDateType_" + xValue).click();
    xValue = csLoadCookie("rdoDateKikan", 2);
    $("#rdoDateKikan_" + xValue).attr('checked', 'checked');
    $("#rdoDateKikan_" + xValue).click();
    xValue = csLoadCookie("rdoDispOrder", 1);
    $("#rdoDispOrder_" + xValue).attr('checked', 'checked');
    $("#rdoDispOrder_" + xValue).click();
    <%'表示制御 '%>
    asChangeTantoushaCodeShiteiMethod();
    apUpdateDateFrom.setWeekName();
    apUpdateDateTo.setWeekName();
    asToggleDivKensaku(true);
    afGetYoubi_From();
    afGetYoubi_To();
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

        <% If request("hidDispCount") <> "" Then %>


            // 年度・月度・日
            <% If apArrSearchJouken("rdoDateJyoken") = P_CON_DATE_TYPE_NENDO Then %>
                $("#rdoDateType_2").attr('checked', 'checked');
                $("#rdoDateType_2").click();
            <% Else %>
                $("#rdoDateType_" + "<%=apArrSearchJouken("rdoDateJyoken")%>").attr('checked', 'checked');
                $("#rdoDateType_" + "<%=apArrSearchJouken("rdoDateJyoken")%>").click();
            <% End If %>
            
            // 単日指定・範囲指定
            <% If apArrSearchJouken("rdoDateJyoken") = P_CON_DATE_TYPE_NENDO Then %>
                $("#rdoDateKikan_2").attr('checked', 'checked');
                $("#rdoDateKikan_2").click();
            <% Else %>
                $("#rdoDateKikan_" + "<%=apArrSearchJouken("rdoDateKikan")%>").attr('checked', 'checked');
                $("#rdoDateKikan_" + "<%=apArrSearchJouken("rdoDateKikan")%>").click();
            <% End If %>
			
            //表示期間From
            //前画面が年度設定だった場合、月度
            <% If apArrSearchJouken("rdoDateJyoken") = P_CON_DATE_TYPE_NENDO Then %>
                $("#dateUpdateDateFrom_M").val("<%=apPageMoveDateFrom%>");
            <% Else %>
                $("#dateUpdateDateFrom_M").val("<%=apArrSearchJouken("selFromMonth")%>");
            <% End If %>
            $("#dateUpdateDateFrom_Y").val("<%=apArrSearchJouken("selFromYear")%>");
            $("#dateUpdateDateFrom_D").val("<%=apArrSearchJouken("selFromDay")%>");
            //表示期間To
            <% If apArrSearchJouken("rdoDateJyoken") = P_CON_DATE_TYPE_NENDO Then %>
                $("#dateUpdateDateTo_Y").val("<%=apPageMoveDateToYear%>");
                $("#dateUpdateDateTo_M").val("<%=apPageMoveDateToMonth%>");
            <% Else %>
                $("#dateUpdateDateTo_Y").val("<%=apArrSearchJouken("selToYear")%>");
                $("#dateUpdateDateTo_M").val("<%=apArrSearchJouken("selToMonth")%>");
            <% End If %>
            $("#dateUpdateDateTo_D").val("<%=apArrSearchJouken("selToDay")%>");
            //売上日報で押下されたリンクにより、チェックボックスの設定変更
            <% If apArrSearchJouken("chkTaishouTorikeshi") <> P_CON_TORIKESHI_ALL Then %>
                $("#chkTaishouTorikeshi_1").attr('checked', '');
                $("#chkTaishouTorikeshi_2").attr('checked', '');
                $("#chkTaishouTorikeshi_3").attr('checked', '');
                $("#chkTaishouTorikeshi_4").attr('checked', '');
                $("#chkTaishouTorikeshi_" + "<%=apArrSearchJouken("chkTaishouTorikeshi")%>").attr('checked', 'checked');
            <% End If%>
            asPageMoveMeisaiSearch();

        <% End If %>


    }
}

<%'
'************************************************************************
'*  JS関数名    : asPageMoveMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asPageMoveMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    $("#strSourceId").val("")
    apMeisaiParameter = cfCreateParameterObj();
    var xDataMap = {
         rdoDateType                 : "<% cwStr(apstrDateType) %>"
        ,rdoDateKikan                : "<% cwStr(apstrDateKikan) %>"
        ,lngTenpo                    : "<% cwStr(apPageMoveTenpoDispNo) %>"
        ,strTantoushaCodeFrom        : ""
        ,strTantoushaCodeTo          : ""
        ,strTantoushaCode            : ""
        ,lngTantoushaCodeShiteiMethod: ""
        ,strTantoushaName            : ""
        ,dateUpdateDateFrom          : $("#dateUpdateDateFrom_Y").val() + '/' + $("#dateUpdateDateFrom_M").val() + '/' + $("#dateUpdateDateFrom_D").val()
        ,dateUpdateDateTo            : $("#dateUpdateDateTo_Y").val() + '/' + $("#dateUpdateDateTo_M").val() + '/' + $("#dateUpdateDateTo_D").val()
        ,lngDisplayCount             : csLoadCookie("lngDisplayCount", 10)
        ,rdoDispOrder                : csLoadCookie("rdoDispOrder", 1)
        ,rdoReason                   : 1
        ,blnIsError                  : "False"
        ,strWorkCreateDate           : ""
        ,strSourceId                 : ""
        ,idSelect_Common_KitenDay    : "<%=apstrKitenDay%>"
        ,idSelect_Common_GatsudoFlg  : "<%=aplngGatsudoFlg%>"
        ,idSelect_Common_KessanDay   : "<%=aplngKessanDay%>"
        ,chkTaishouTorikeshi_1       : "<%=apchkKbn_Handy_Menu%>"
        ,chkTaishouTorikeshi_2       : "<%=apchkKbn_POS_Menu%>"
        ,chkTaishouTorikeshi_3       : "<%=apchkKbn_Before_Kaikei%>" 
        ,chkTaishouTorikeshi_4       : "<%=apchkKbn_After_Kaikei%>"
        ,hidSearchTenpo              : "<%=apstrTenpoDispNo%>"
    }
    asDebugShowMap(xDataMap, "asPageMoveMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asPageMoveMeisaiSearch"
        ,url        : "../tafb50/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    
    <%'更新日付：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateUpdateDateFrom_Y");
    var $xFromM = $("#dateUpdateDateFrom_M");
    var $xFromD = $("#dateUpdateDateFrom_D");
    var $xToY = $("#dateUpdateDateTo_Y");
    var $xToM = $("#dateUpdateDateTo_M");
    var $xToD = $("#dateUpdateDateTo_D");
    if ($("input[name=rdoDateType]:checked").val()=="<%= P_CON_DATE_TYPE_DAY%>") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if ($("input[name=rdoDateKikan]:checked").val()=="<%= P_CON_DATE_KIKAN_MULTI%>") {
        if ($("input[name=rdoDateType]:checked").val()=="<%= P_CON_DATE_TYPE_DAY%>") {
            if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
                return false;
            }
        }
        if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
            return false;
        }
    }
    <% If request("hidDispCount") = "" Then %>
        <% If apstrWkComType <> CON_TENPO Then%>
            <%'店舗セレクト必須チェック '%>
            if (document.frmKensaku.lngTenpo.value==''){
                alert("店舗名を選択してください");
                return false;
            }
        <% End If%>
    <% End If%>

    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idTantoushaCodeShiteiMethod input[name=lngTantoushaCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strTantoushaCodeFrom");
        $xObj2 = $("#strTantoushaCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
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
        $xObj = $("#strTantoushaCode");
        $xObj2 = $("#strTantoushaCodeTemp");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        var xNewArray = [];
        for (var xIdx in xArray) {
            if (xArray[xIdx] != "") {
                xNewArray.push(xArray[xIdx]);
            }
        }
        xArray = xNewArray;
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

    <%'取消方法必須チェック'%>
    var blnTorikeshiCheckFlg = false;
    for (var xIdx = 0; xIdx < 4 ; xIdx++) {
        if( $(".chkTaishouTorikeshi")[xIdx].checked == true ){
            blnTorikeshiCheckFlg = true;
        }
    }
    if (blnTorikeshiCheckFlg == false) {
        alert("取消方法を１つ以上選択してください");
        return false;
    }

    <%'名称：禁則チェック・全角文字数チェック(20) '%>
    $xObj = $("#strTantoushaName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 20)) {
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asSearchPreProcess
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asSearchPreProcess() {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
            
    <%'入力検索条件を検証する '%>
    if (!afValidateInput()) {
        return false;
    }
            
    <%'クッキー値保存 '%>
    apKensakuParameter.saveCookie();
    
    <%'検索実行 '%>
    asMeisaiSearch(0);
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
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
'*  JS関数名    : asChangeTantoushaCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asChangeTantoushaCodeShiteiMethod() {
    var xTantoushaCodeShiteiMethod = $("#idTantoushaCodeShiteiMethod input[name=lngTantoushaCodeShiteiMethod]:checked").val();
    switch (xTantoushaCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strTantoushaCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strTantoushaCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strTantoushaCode").prop("disabled", true).addClass("txtDisabled");
        $("#idTantoushaCodeTextArea").hide();
        $("#idTantoushaCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strTantoushaCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strTantoushaCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strTantoushaCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idTantoushaCodeText").hide();
        $("#idTantoushaCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strTantoushaCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strTantoushaCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strTantoushaCode").prop("disabled", true).addClass("txtDisabled");
        $("#idTantoushaCodeTextArea").hide();
        $("#idTantoushaCodeText").show();
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch(vFlg) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    $("#strSourceId").val("")
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj();
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tafb50/kensakuLoad_meisai.asp"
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
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        
        apMeisaiParameter.initialize();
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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strTantoushaName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngTantoushaAmount_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#curTantoushaRate_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strTantoushaFileName_" + xIdx);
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
'*  JS関数名    : asReDisplay_Meisai_ChangeTenpo_PreProcess
'*  機能概要    : 店舗変更時明細再表示前処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_Meisai_ChangeTenpo_PreProcess(vFlg) {

    switch (vFlg) {
        case 1: <%'選択店舗検索'%>
            $("#hidSearchTenpo").val($("#selMeisaiTenpo option:selected").val());
            break;
        case 2: <%'前の店舗検索'%>
            $("#hidSearchTenpo").val($("#selMeisaiTenpo option:selected").prev().val());
            break;
        case 3: <%'次の店舗検索'%>
            $("#hidSearchTenpo").val($("#selMeisaiTenpo option:selected").next().val());
            break;
    }
    $("#hidCurrentPage").val(1);
    asReDisplay_Meisai();
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Popuplayer
'*  機能概要    : 新規登録レイヤの表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asInitialize_Popuplayer() {
        
    <%'閉じる前の確認要求(共通関数を上書き) '%>
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        if ($("#idTextAreaReason").val() != $("#idTextAreaReasonTemp").val()){
            if (confirm("変更内容はクリアされます。よろしいですか？") == false){
                return false;
            }
        }
        cfConfirmClosePopup = function() {return true};
        return true;
    };
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Meisai_ChangePage_PreProcess
'*  機能概要    : ページ変更時明細再表示前処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_Meisai_ChangePage_PreProcess(vObj) {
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
        case "imgUpdate_Receipt":
            $("#hidCurrentPage").val($("#hidReceiptPage").val());
            break;
        }
        $("#hidSearchTenpo").val($("#selMeisaiTenpo option:selected").val());
        asReDisplay_Meisai();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Meisai
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_Meisai() {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj();
    var xDataMap = apKensakuParameter.getDataMap();
    //検索ボタン押下時の条件引き継ぎ
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["hidSearchTenpo"] = xDataMap["hidSearchTenpo"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["rdoDateType"] = xDataMap["hidDateType"];
    xDataMap["rdoDateKikan"] = xDataMap["hidDateKikan"];
    xDataMap["lngTenpo"] = xDataMap["hidTenpoDispNo"];
    xDataMap["strTantoushaCodeFrom"] = xDataMap["hidTantoushaCodeFrom"];
    xDataMap["strTantoushaCodeTo"] = xDataMap["hidTantoushaCodeTo"];
    xDataMap["strTantoushaCode"] = xDataMap["hidTantoushaCode"];
    xDataMap["lngTantoushaCodeShiteiMethod"] = xDataMap["hidTantoushaCodeMethod"];
    xDataMap["strTantoushaName"] = xDataMap["hidTantoushaName"];
    xDataMap["dateUpdateDateFrom"] = xDataMap["hidDateFrom"];
    xDataMap["dateUpdateDateTo"] = xDataMap["hidDateTo"];
    xDataMap["rdoDispOrder"] = xDataMap["hidDispOrder"];
    xDataMap["rdoReason"] = xDataMap["hidReasonKensaku"];
    xDataMap["chkTaishouTorikeshi_1"] = xDataMap["hidKbn_Handy_Menu"];
    xDataMap["chkTaishouTorikeshi_2"] = xDataMap["hidKbn_POS_Menu"];
    xDataMap["chkTaishouTorikeshi_3"] = xDataMap["hidKbn_Before_Kaikei"];
    xDataMap["chkTaishouTorikeshi_4"] = xDataMap["hidKbn_After_Kaikei"];

    asDebugShowMap(xDataMap, "asReDisplay_Meisai");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_Meisai_ChangeTenpo"
        ,url        : "../tafb50/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Meisai_AfterUpdate
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_Meisai_AfterUpdate() {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj("frmReceipt");
    var xDataMap = apKensakuParameter.getDataMap();
    var xDataMap_Second = apMeisaiParameter.getDataMap();
    //検索ボタン押下時の条件引き継ぎ
    xDataMap["lngDisplayCount"] = xDataMap_Second["hidDisplayCount_Second"];
    xDataMap["lngCurrentPage"] = xDataMap_Second["hidCurrentPage_Second"];
    xDataMap["hidSearchTenpo"] = xDataMap_Second["hidSelTenpo_Second"];
    xDataMap["rdoDateType"] = xDataMap_Second["hidDateType_Second"];
    xDataMap["rdoDateKikan"] = xDataMap_Second["hidDateKikan_Second"];
    xDataMap["lngTenpo"] = xDataMap_Second["hidTenpoDispNo_Second"];
    xDataMap["strTantoushaCodeFrom"] = xDataMap_Second["hidTantoushaCodeFrom_Second"];
    xDataMap["strTantoushaCodeTo"] = xDataMap_Second["hidTantoushaCodeTo_Second"];
    xDataMap["strTantoushaCode"] = xDataMap_Second["hidTantoushaCode_Second"];
    xDataMap["lngTantoushaCodeShiteiMethod"] = xDataMap_Second["hidTantoushaCodeMethod_Second"];
    xDataMap["strTantoushaName"] = xDataMap_Second["hidTantoushaName_Second"];
    xDataMap["dateUpdateDateFrom"] = xDataMap_Second["hidDateFrom_Second"];
    xDataMap["dateUpdateDateTo"] = xDataMap_Second["hidDateTo_Second"];
    xDataMap["rdoDispOrder"] = xDataMap_Second["hidDispOrder_Second"];
    xDataMap["rdoReason"] = xDataMap_Second["hidReasonKensaku_Second"];
    xDataMap["strSourceId"] = xDataMap_Second["strSourceId"];
    xDataMap["chkTaishouTorikeshi_1"] = xDataMap_Second["hidKbn_Handy_Menu_Second"];
    xDataMap["chkTaishouTorikeshi_2"] = xDataMap_Second["hidKbn_POS_Menu_Second"];
    xDataMap["chkTaishouTorikeshi_3"] = xDataMap_Second["hidKbn_Before_Kaikei_Second"];
    xDataMap["chkTaishouTorikeshi_4"] = xDataMap_Second["hidKbn_After_Kaikei_Second"];
    asDebugShowMap(xDataMap, "asReDisplay_Meisai_ChangeTenpo");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_Meisai_ChangeTenpo"
        ,url        : "../tafb50/kensakuLoad_meisai.asp"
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
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asUpdate_Meisai() {
    $(window).scrollTop(0);
    <%' 明細Div・コマンドボタンを非表示 '%>
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    apMeisaiParameter = cfCreateParameterObj("frmReceipt");
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tafb50/meisaiAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apMeisaiParameter.initialize();
            asReDisplay_Meisai_AfterUpdate();
            $("#idLabelMessage").html(json.strResultMessage);
            $("#divmessageBlock").removeClass("nodisp");
            $("#idTextAreaReasonTemp").val($("#idTextAreaReason").val());
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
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

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeDateType
'*  機能概要    : 指定日時の単位が変更する時の処理
'*  引数        : 
'*  備考        : ラベルの変更
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asChangeDateType(){
    var xlblDateType
    var xlblDateKikan
    
    //クッキー値の代入
    $("#dateUpdateDateFrom_Y").val(csLoadCookie("dateUpdateDateFrom_Y", <% cwStr(cfYear(apdateUpdateDateFrom)) %>));
    $("#dateUpdateDateFrom_D").val(("00" + csLoadCookie("dateUpdateDateFrom_D", <% cwStr(cfDay(apdateUpdateDateFrom)) %>)).slice(-2));
    $("#dateUpdateDateTo_Y").val(csLoadCookie("dateUpdateDateTo_Y", <% cwStr(cfYear(apdateUpdateDateTo)) %>));
    $("#dateUpdateDateTo_D").val(("00" + csLoadCookie("dateUpdateDateTo_D", <% cwStr(cfDay(apdateUpdateDateTo)) %>)).slice(-2));

    if ($("input[name=rdoDateType]:checked").val()=="<%= P_CON_DATE_TYPE_GATSUDO%>") {
        xlblDateType = "月度"
        xlblDateKikan = "単月指定"
        $("#dateUpdateDateFrom_M").val("<% cwStr(cfMonth(apstrGatsudo)) %>");
        $("#dateUpdateDateTo_M").val("<% cwStr(cfMonth(apstrGatsudo)) %>");
        document.getElementById("dateUpdateDateFrom_D").style.display="none";
        document.getElementById("lbldateUpdateDateFrom_D").style.display="none";
        document.getElementById("dateUpdateDateTo_D").style.display="none";
        document.getElementById("lbldateUpdateDateTo_D").style.display="none";
        document.getElementById("imgUpdateDateTo_Calender_1").style.display="none";
        document.getElementById("imgUpdateDateTo_Calender_2").style.display="none";
        document.getElementById("dateUpdateDateFrom_W").style.display="none";
        document.getElementById("dateUpdateDateTo_W").style.display="none";
    }else {
        xlblDateType = "月"
        xlblDateKikan = "単日指定"
        $("#dateUpdateDateFrom_M").val(("00" + csLoadCookie("dateUpdateDateFrom_M", <% cwStr(cfMonth(apdateUpdateDateFrom)) %>)).slice(-2));
        $("#dateUpdateDateTo_M").val(("00" + csLoadCookie("dateUpdateDateTo_M", <% cwStr(cfMonth(apdateUpdateDateTo)) %>)).slice(-2));
        document.getElementById("dateUpdateDateFrom_D").style.display="inline";
        document.getElementById("lbldateUpdateDateFrom_D").style.display="inline";
        document.getElementById("dateUpdateDateTo_D").style.display="inline";
        document.getElementById("lbldateUpdateDateTo_D").style.display="inline";
        document.getElementById("imgUpdateDateTo_Calender_1").style.display="inline";
        document.getElementById("imgUpdateDateTo_Calender_2").style.display="inline";
        document.getElementById("dateUpdateDateFrom_W").style.display="inline";
        document.getElementById("dateUpdateDateTo_W").style.display="inline";
    }
    $("#lbldateUpdateDateFrom_M").html(xlblDateType);
    $("#lbldateUpdateDateTo_M").html(xlblDateType);
    $("#lblDateKikan_1").html(xlblDateKikan);
    afGetYoubi_From();
    afGetYoubi_To();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeDateKikan
'*  機能概要    : 指定日時の期間が変更する時の処理
'*  引数        : 
'*  備考        : To年月日の活性化、非活性化
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asChangeDateKikan(){
    if ($("input[name=rdoDateKikan]:checked").val()=="<%= P_CON_DATE_KIKAN_SINGLE%>") {
        $("#dateUpdateDateTo_Y").prop("disabled", true);
        $("#dateUpdateDateTo_M").prop("disabled", true);
        $("#dateUpdateDateTo_D").prop("disabled", true);
        $("#imgUpdateDateTo_Calender_2").prop("disabled", true);
        $("#imgUpdateDateTo_Calender_2").attr("src","<%= G_CON_IMG_CALENDER_DIS%>");
    }else {
        $("#dateUpdateDateTo_Y").prop("disabled", false);
        $("#dateUpdateDateTo_M").prop("disabled", false);
        $("#dateUpdateDateTo_D").prop("disabled", false);
        $("#imgUpdateDateTo_Calender_2").prop("disabled", false);
        $("#imgUpdateDateTo_Calender_2").attr("src","<%= G_CON_IMG_CALENDER%>");

    }
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupReceiptLayer
'*  機能概要    : レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asOpenPopupReceiptLayer(vKigyoCD, vTenpoCD, vUriagebi, vReceiptNo, vTorikeshiKbn, vReceiptPage, vKaikeiDate, vRegisterNo) {
    asInitialize_Popuplayer();
    //レシート明細
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divReceiptLayer").hide();
    $("#hidKigyoCD").val(vKigyoCD);
    $("#hidTenpoCD").val(vTenpoCD);
    $("#hidUriagebi").val(vUriagebi);
    $("#hidReceiptNo").val(vReceiptNo);
    $("#hidReceiptPage").val(vReceiptPage);
    $("#hidKaikeiDate").val(vKaikeiDate); 
    $("#hidRegisterNo").val(vRegisterNo); 
    $("#hidTorikeshiKbn").val(vTorikeshiKbn);
    $("#hidTabMode").val(1);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = apKensakuParameter
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupReceiptLayer")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divMain_Receipt"
        ,name       : "asOpenPopupReceiptLayer"
        ,url        : "../tafb50/meisaiAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidMeisaiSearchResult_registLayer").val()) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
            }
            apMeisaiParameter.initialize();
            asShowLayer("divReceiptLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divReceiptLayer").html(jqXHR.responseText);
            $("#divReceiptLayer").show();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asjChangeTab
'*  機能概要    : タブ操作
'*  引数        : vMode : クリックされたタブ
'*              :        (1:P_CON_TAB_RECEIPTINFO(レシート詳細),
'*              :         2:P_CON_TAB_MEISAI(明細),
'*              :         3:P_CON_TAB_REASON(理由))
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asjChangeTab(vMode) {

    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    $(".tbl_Tab").toggle(false);
    $("#imgClear_Receipt").addClass("img_hidden");
    $("#imgUpdate_Receipt").addClass("img_hidden");
    $(".cell_tab").removeClass("cell_tab_on");
    $(".cell_tab").removeClass("cell_tab_off");
    $(".cell_tab").addClass("cell_tab_off");
    switch(vMode){
        case <% cwstr(P_CON_TAB_RECEIPTINFO) %>:
            $("#tbl_ReceiptInfo").toggle(true);
            $("#cell_ReceiptInfo").removeClass("cell_tab_off");
            $("#cell_ReceiptInfo").addClass("cell_tab_on");
            break;
        case <% cwStr(P_CON_TAB_MEISAI) %>:
            $("#tbl_Meisai").toggle(true);
            $("#cell_Meisai").removeClass("cell_tab_off");
            $("#cell_Meisai").addClass("cell_tab_on");
            break;
        case <% cwStr(P_CON_TAB_REASON) %>:
            $("#tbl_Reason").toggle(true);
            $("#imgClear_Receipt").removeClass("img_hidden");
            $("#imgUpdate_Receipt").removeClass("img_hidden");
            $("#cell_Reason").removeClass("cell_tab_off");
            $("#cell_Reason").addClass("cell_tab_on");
            break;
        default:
    }
}

<%'
'************************************************************************
'*  JS関数名    : asRePopupReceiptLayer
'*  機能概要    : レイヤ表示(ajax)
'*  引数        : vMode : クリックされたタブ
'*              :        (1:P_CON_TAB_RECEIPTINFO(レシート詳細),
'*              :         2:P_CON_TAB_MEISAI(明細),
'*              :         3:P_CON_TAB_REASON(理由))
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
%>
function asRePopupReceiptLayer(vMode) {

    if ($("#idTextAreaReason").val() != $("#idTextAreaReasonTemp").val()){
        if (confirm("変更内容はクリアされます。よろしいですか？") == false){
            return false;
        }
    }
    if ($("#hidTabMode_Second").val() == vMode){
            return false;
    }
    //レシート明細
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'モード値を保持 '%>
    $("#hidTabMode_Second").val(vMode);
    apMeisaiParameter = cfCreateParameterObj("frmReceipt");
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asRePopupReceiptLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divMain_Receipt"
        ,name       : "asRePopupReceiptLayer"
        ,url        : "../tafb50/meisaiAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidMeisaiSearchResult_registLayer").val()) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
            }
            apMeisaiParameter.initialize();
            asjChangeTab(vMode);
            asShowLayer("divReceiptLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divReceiptLayer").html(jqXHR.responseText);
            $("#divReceiptLayer").show();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

// -->
</script>
<%
End Sub
%>
