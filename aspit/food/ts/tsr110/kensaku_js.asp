<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '仕入先セレクトを使用
    Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki", agblnDebugMode)
    Call csIncludeShiiresakiSearchHeader_Param(True, agblnDebugMode)
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("arrMultiTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
    '食材大分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("arrMultiDaiBunrui", agblnDebugMode)
    Call csIncludeShokuzaiDaiBunruiSearchHeader_Param(True, agblnDebugMode)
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
    apMeisaiParameter = cfCreateParameterObj();
    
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
        case "imgCmdPreview":    <%'『プレビュー』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'プレビュー実行'%>
            asPreview(this);
            break;
        case "imgCmdDownload":    <%'『ダウンロード』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }

            <%'ダウンロード実行'%>
            asDownload(this);
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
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
    
    <%' 出力単位変更時  ラベル内容変更'%>
    $(document).on("click", "input[name=lngSyutsuryokuTanni]", asControlDisp_Chikukei);
    
    <%'コード・指定方法 '%>
    $(document).on("click", "#idShokuzaiCodeShiteiMethod input[name=lngShokuzaiCodeShiteiMethod]", asChangeShokuzaiCodeShiteiMethod);
    
    <%' 実績種別(金額)チェックボックス変更時  構成比 活性非活性制御'%>
    $(document).on("click", "#blnIsCheck_JissekiSyubetsuKingaku", asControlDisp_Kouseihi);
    
    <%' 実績種別チェックボックス変更時  表示順 活性非活性制御'%>
    $(document).on("click", "input[name=chkJissekiSyubetsu]", asControlDisp_Hyojijun);

    <%' 実績種別チェックボックス変更時  表示単価 活性非活性制御'%>
    $(document).on("click", "input[name=chkJissekiSyubetsu]", asControlDisp_HyojiTanka);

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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'表示制御 '%>
    asControlDisp_Chikukei();
    asChangeShokuzaiCodeShiteiMethod();
    asControlDisp_Kouseihi();
    asControlDisp_Hyojijun();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdInsert]").show();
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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*              : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
%>
function afValidateInput(){

    <%' 管理者ログインの場合は日付の数値チェック/範囲チェック '%>
    <% If apblnIsAspit Then %>
        if (!cfValidateIsNumeric_jQueryObj($("#dateShiireDateFrom_Y"))) {
            return false;
        }
        if( $("#dateShiireDateFrom_Y").val()-0 < 1900 || $("#dateShiireDateFrom_Y").val()-0 > 2999 ){
            alert(MSG_ERR012);
            $("#dateShiireDateFrom_Y").focus();
            return false;
        }
        
        if (!cfValidateIsNumeric_jQueryObj($("#dateShiireDateTo_Y"))) {
            return false;
        }
        if( $("#dateShiireDateTo_Y").val()-0 < 1900 || $("#dateShiireDateTo_Y").val()-0 > 2999 ){
            alert(MSG_ERR012);
            $("#dateShiireDateTo_Y").focus();
            return false;
        }
    <% End If %>

    <%'仕入日：日付妥当性チェック・大小比較チェック '%>
    if( ($("#dateShiireDateFrom_Y").val() + $("#dateShiireDateFrom_M").val()) > ($("#dateShiireDateTo_Y").val() + $("#dateShiireDateTo_M").val()) ){
        alert(MSG_ERR015);
        csFocus($("#dateShiireDateFrom_Y"));
        return false;
    }

    <%'仕入日：13ヶ月以内チェック '%>
    var xDateFromAfterTwelveMonth = new Date($("#dateShiireDateFrom_Y").val(),$("#dateShiireDateFrom_M").val()-0+1);
    var xDateTo = new Date($("#dateShiireDateTo_Y").val(),$("#dateShiireDateTo_M").val()-0+1);
    xDateFromAfterTwelveMonth.setMonth(xDateFromAfterTwelveMonth.getMonth() -0 + 13)
    if( xDateFromAfterTwelveMonth <= xDateTo ){
        alert("仕入日は13ヶ月以内の範囲で入力してください。");
        return false;
    }
    
    <%' 明細単位/地区計業態計/総合計  全て無し選択不可チェック '%>
    if( $("input[name=lngMeisaiTanni]:checked").val() == "<% cwStr(P_CON_MEISAI_NASHI) %>"
      && $("input[name=lngChikuKei]:checked").val() == "<% cwStr(P_CON_CHIKUKEI_NASHI) %>"
      && $("input[name=lngSouGoukei]:checked").val() == "<% cwStr(P_CON_SOUGOUKEI_NASHI) %>" ){
          alert("明細単位、地区計/業態計、および総合計全てに無は選択出来ません。");
          return false;
    }

    <%' 実績種別  全てチェック無し不可チェック '%>
      if( $("#blnIsCheck_JissekiSyubetsuKingaku").prop("checked") == false
        && $("#blnIsCheck_JissekiSyubetsuSuryo").prop("checked") == false
        && $("#blnIsCheck_JissekiSyubetsuHeikinTanka").prop("checked") == false){
          alert("実績種別を選択してください。");
          return false;
      }
    <% If apstrComType = CON_HONBU or apstrComType = CON_SV Then %>
    <%' 表示単価  全てチェック無し不可チェック '%>
    if( $("#blnIsCheck_HyojiTankaHonbu").prop("checked") == false
       && $("#blnIsCheck_HyojiTankaTenpo").prop("checked") == false){
          alert("表示単価を選択してください。");
         return false;
    }
    <% End If %>
    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idShokuzaiCodeShiteiMethod input[name=lngShokuzaiCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strShokuzaiCodeFrom");
        $xObj2 = $("#strShokuzaiCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"食材コード",true)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"食材コード",true)) {
            return false;
        }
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
        $xObj = $("#strShokuzaiCode");
        $xObj2 = $("#strShokuzaiCodeTemp");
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
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"食材コード",true)) {
                    $xObj.focus();
                    return false;
                }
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
    $xObj = $("#strShokuzaiName");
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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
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
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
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
'*  JS関数名    : asControlDisp_Chikukei
'*  機能概要    : 地区計の表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asControlDisp_Chikukei() {
    if( $("input[name=lngSyutsuryokuTanni]:checked").val() == "<% cwStr(P_CON_SYUTSURYOKU_CHIKUBETSU) %>" ){
        $("#lblChikuOrGyotaiKei").html("地区計");
    }else{
        $("#lblChikuOrGyotaiKei").html("業態計");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asControlDisp_Chikukei
'*  機能概要    : 構成比の表示制御[活性/非活性制御]
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asControlDisp_Kouseihi() {
    if( $("#blnIsCheck_JissekiSyubetsuKingaku").prop("checked")){
        $("input[name=lngKouseihi]").prop("disabled",false);
    }else{
        $("input[name=lngKouseihi]").prop("disabled",true);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asControlDisp_Hyojijun
'*  機能概要    : 表示順の表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asControlDisp_Hyojijun() {
	<%' 表示順(金額順) '%>
    if( $("#blnIsCheck_JissekiSyubetsuKingaku").prop("checked")){
        $("#lngHyojijun_<% cwStr(P_CON_HYOJIJUN_KINGAKU) %>").prop("disabled",false);
    }else{
        $("#lngHyojijun_<% cwStr(P_CON_HYOJIJUN_KINGAKU) %>").prop("disabled",true);
        <%' 非活性制御時、金額順が選択されていた場合は食材CDへ戻す '%>
        if( $("input[name=lngHyojijun]:checked").val() == "<% cwStr(P_CON_HYOJIJUN_KINGAKU) %>" ){
            $("input[name=lngHyojijun]").val([<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>]);
        }
    }
    <%' 表示順(数量順) '%>
    if( $("#blnIsCheck_JissekiSyubetsuSuryo").prop("checked")){
        $("#lngHyojijun_<% cwStr(P_CON_HYOJIJUN_SURYO) %>").prop("disabled",false);
    }else{
        $("#lngHyojijun_<% cwStr(P_CON_HYOJIJUN_SURYO) %>").prop("disabled",true);
        <%' 非活性制御時、数量が選択されていた場合は食材CDへ戻す '%>
        if( $("input[name=lngHyojijun]:checked").val() == "<% cwStr(P_CON_HYOJIJUN_SURYO) %>" ){
            $("input[name=lngHyojijun]").val([<% cwStr(P_CON_HYOJIJUN_SHOKUZAI_CODE) %>]);
        }
    }
    }
<%'
'************************************************************************
'*  JS関数名    : asControlDisp_HyojiTanka
'*  機能概要    : 表示単価の表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
%>
function asControlDisp_HyojiTanka() {
    <%'実績種別:金額と平均単価を選択していないとき非活性'%>
    if( $("#blnIsCheck_JissekiSyubetsuKingaku").prop("checked") || $("#blnIsCheck_JissekiSyubetsuHeikinTanka").prop("checked")){
        $("input[name=chkHyojiTanka]").prop("disabled",false);
    }else{
        $("input[name=chkHyojiTanka]").prop("disabled",true);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asChangeShokuzaiCodeShiteiMethod() {
    var xShokuzaiCodeShiteiMethod = $("#idShokuzaiCodeShiteiMethod input[name=lngShokuzaiCodeShiteiMethod]:checked").val();
    switch (xShokuzaiCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCodeTextArea").hide();
        $("#idShokuzaiCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idShokuzaiCodeText").hide();
        $("#idShokuzaiCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCodeTextArea").hide();
        $("#idShokuzaiCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strShiiresakiName"] = afAjaxSearch_EscapeSJIS($("#lngShiiresaki :selected").html());
    xDataMap["arrMultiDaiBunruiName"] = afAjaxSearch_EscapeSJIS($("#arrMultiDaiBunrui :selected").html());
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tsr110/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
        apMeisaiParameter.addFormDefById("hidLngMonthCnt");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("strTenpoCd_Meisai");
        if( $("#hidIsExistMeisaiBumonSelect").val() == "<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>" ){
            apMeisaiParameter.addFormDefById("strBumonCd_Meisai");
        }
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("hidblnJisseki_Suryo");
        apMeisaiParameter.addFormDefById("hidblnJisseki_Kingaku");
        apMeisaiParameter.addFormDefById("hidblnJisseki_HeikinTanka");
        apMeisaiParameter.addFormDefById("hiddateShiireDateFrom");
        apMeisaiParameter.addFormDefById("hiddateShiireDateTo");
        apMeisaiParameter.addFormDefById("hidShiiresakiName");
        apMeisaiParameter.addFormDefById("hidMultiDaiBunrui");
        apMeisaiParameter.addFormDefById("hidMultiDaiBunruiName");
        apMeisaiParameter.addFormDefById("hidHyojijun");
        apMeisaiParameter.addFormDefById("hidMeisaiTanni");
        apMeisaiParameter.addFormDefById("hidlngKouseihi");
        apMeisaiParameter.addFormDefById("hidblnHyojiTanka_Flag");
        apMeisaiParameter.addFormDefById("hidblnHyojiTanka_Honbu");
        apMeisaiParameter.addFormDefById("hidblnHyojiTanka_Tenpo");
        asConsoleLog("明細ParameterObjの初期化完了");

        <%'次のデータ・前のデータボタン  表示制御 '%>
        asImgPrevDataImgNextDataDispControl();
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

<%'
'************************************************************************
'*  JS関数名    : asImgPrevDataImgNextDataDispControl
'*  機能概要    : 次のデータ・前のデータボタン  表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asImgPrevDataImgNextDataDispControl() {

    <%'店舗セレクトで先頭行が選択されていないか判断'%>
    if( $("#strTenpoCd_Meisai").prop("selectedIndex") > 0){
        $("#imgPrevData").show();
    }else if( $("#hidIsExistMeisaiBumonSelect").val() == "<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>"){
        <%'部門セレクトで先頭行が選択されていないか判断'%>
        if( $("#strBumonCd_Meisai").prop("selectedIndex") > 0 ){
            $("#imgPrevData").show();
        }
    }
        
    <%'店舗セレクトで最終行が選択されていないか判断'%>
    if( $("#strTenpoCd_Meisai").prop("selectedIndex") < $("#strTenpoCd_Meisai").prop("length") - 1 ){
        $("#imgNextData").show();
    }else if( $("#hidIsExistMeisaiBumonSelect").val() == "<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>"){
        if( $("#strBumonCd_Meisai").prop("selectedIndex") < $("#strBumonCd_Meisai").prop("length") - 1 ){
            <%'部門セレクトで最終行が選択されていないか判断'%>
            $("#imgNextData").show();
        }
    }
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    var xTenpoBreakFlg = 0;   <%' 店舗CDが変わるかどうかを判断するフラグ(部門セレクトの変動によっても店舗が変わるパターンがあるため) '%>
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "strTenpoCd_Meisai":       <%'明細上部 店舗セレクト'%>
            xTenpoBreakFlg = 1;
            break;
        case "imgPrevData":       <%'前のデータ'%>
            if( $("#hidIsExistMeisaiBumonSelect").val() == "<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>" && $("#strBumonCd_Meisai").prop("selectedIndex") > 0 ){
                <%' 部門セレクトの値を前の値へ'%>
                $("#strBumonCd_Meisai").val($("#strBumonCd_Meisai :selected").prev().val());
            }else{
                <%' 店舗セレクトの値を前の値へ'%>
                $("#strTenpoCd_Meisai").val($("#strTenpoCd_Meisai :selected").prev().val());
                xTenpoBreakFlg = 1;
            }
            break;
        case "imgNextData":       <%'次のデータ'%>
            if( $("#hidIsExistMeisaiBumonSelect").val() == "<% cwStr(P_CON_BUMON_SELECT_DISP_ON) %>" 
              && $("#strBumonCd_Meisai").prop("selectedIndex") < $("#strBumonCd_Meisai").prop("length") - 1 ){
                <%' 部門セレクトの値を次の値へ'%>
                $("#strBumonCd_Meisai").val($("#strBumonCd_Meisai :selected").next().val());
            }else{
                <%' 店舗セレクトの値を次の値へ'%>
                $("#strTenpoCd_Meisai").val($("#strTenpoCd_Meisai :selected").next().val());
                xTenpoBreakFlg = 1;
            }
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    <%' 店舗CDが変わる場合は部門セレクトの値を渡さない(空文字)'%>
    if(xTenpoBreakFlg == 1){
        xDataMap["strBumonCd_Meisai"] = "";
    }
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tsr110/kensakuLoad_meisai.asp"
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
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
function asPreview(vObj) {
    var xDataMap;
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xName = $(vObj).attr("name");
    $("#strSourceId").val(xName);
    switch (xName) {
        case "imgCmdPreview":           <%'プレビュー(コマンドボタン)'%>
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            xDataMap = apKensakuParameter.getDataMap();
            break;
        case "imgAllDataPreview":       <%'全データ出力(明細部)'%>
            xDataMap = apMeisaiParameter.getDataMap();
            break;
        case "imgSelectDataPreview":    <%'選択データ出力(明細部)'%>
            xDataMap = apMeisaiParameter.getDataMap();
            break;
    }
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tsr110/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tsr110/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
                break;
            default:
                <%' エラー '%>
                asShowMessage(json.strResultMessage);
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
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDownload
'*  機能概要    : csvダウンロード処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
%>
function asDownload(vObj) {
    $("#divMeisai").html("");
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["intShoriMode"] = "<% = P_CON_SHORI_MODE_DOWNLOAD %>";
    $("#divMeisai").load
        (  "../tsr110/kensakuLoad_meisai.asp"
	           , xDataMap
	           , function(text, status) {asMeisaiSearch_Download_CallBack(text, status);}
	            );
}
function asMeisaiSearch_Download_CallBack(text, status) {
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
    if (status == "success") {
        switch (text) {
            case 'err':	// エラー
                asShowMessage("<%= MSG_ERR001%>");
                break;
            case 'data_none':	// 検索データ無し
                asShowMessage("<%= MSG_INF007%>");
                break;
            default:	// 正常終了
                //ダウンロード・抽出条件の取得
                var jMonthCnt = $("#hidMonthCnt").val();
                var jWorkCreateDate = $("#hidWorkCreateDate").val();
                var jKingaku = $("#hidJissekiKingaku").val();
                var jSuryo = $("#hidJissekiSuryo").val();
                var jHeikinTanka = $("#hidJissekiHeikinTanka").val();
                var jHyojiTanka_Honbu = $("#hidblnHyojiTanka_Honbu").val();
                var jHyojiTanka_Tenpo = $("#hidblnHyojiTanka_Tenpo").val();
                var jDay = $("#hidDay").val();
                var jSyuturyokuTanni = $("#hidSyuturyokuTanni").val();
                location.href = "../tsr110/download.asp?hidMonthCnt=" + jMonthCnt + "&hidWorkCreateDate=" + jWorkCreateDate
                                + "&hidJissekiKingaku=" + jKingaku + "&hidJissekiSuryo=" + jSuryo + "&hidJissekiHeikinTanka=" + jHeikinTanka
                                + "&hidblnHyojiTanka_Honbu=" + jHyojiTanka_Honbu + "&hidblnHyojiTanka_Tenpo=" + jHyojiTanka_Tenpo
                                + "&hidDay=" + jDay + "&hidSyuturyokuTanni=" + jSyuturyokuTanni ;
                // 明細Divを表示化
                $("#divMeisai").show();
                afAjaxWaitHide();
                break;
        }
    } else {
        // ajaxエラー
        asShowMessage("<%= MSG_ERR001%>");
        <%If agblnDebugMode Then%>
        // エラー内容をHTML表示
		$("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        }
    asToggleDivKensaku(false);


}

// -->
</script>
<%
End Sub
%>
