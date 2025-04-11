<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

    '店舗検索レイヤを使用
    Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)

%>

<%'初期表示に検索実行を行うため、日本語のAjax変換に必要なファイルを読んでおく'%>
<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apSettingParameter;
<%'企業仕入先設定レイヤ用'%>
var apKigyoTekikakuSeikyusho_DateZigyosyaNo;
var apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun;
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
    apKensakuParameter.addCookieDef("intDisplayCount");
    apMeisaiParameter = cfCreateParameterObj(); 
    <%'DateObj取得'%>       
    apKigyoTekikakuSeikyusho_DateZigyosyaNo = cfCreateDateObj("lngKigyoTekikakuSeikyusho_DateZigyosyaNo", "企業発行適格請求書_事業者登録番号出力適用日");
    apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun = cfCreateDateObj("lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun", "企業発行適格請求書_新事業者区分開始日");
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
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgSettingShokuzai":    <%'『設定』（食材レイヤ・ボタン） '%>
            var xIdx = $("img[name=imgSettingShokuzai]").index(this);    <%'インデックスをセット '%>
            asShokuzaiSetting(xIdx);
            break;
        case "imgShokuzaiShoninRouteSetting":    <%'『食材承認ルート設定画面へ』（企業仕入先設定レイヤ・ボタン） '%>
        case "imgShokuzaiShoninRouteSetting_NewMasterRegist":    <%'『食材承認ルート設定画面へ』（企業仕入先設定レイヤ・初回更新完了画面） '%>
            <%'食材承認ルート設定画面をポップアップ表示する '%>
            asPopup_ShoninRouteSettings();
            break;
        case "imgShoninRouteAllUpdate":    <%'『承認ルート一括更新』（企業仕入先設定レイヤ・ボタン） '%>
            
            <%'承認ルート一括更新前チェックを行う '%>
            if($("#selShokuzaiShoninRouteAllUpdate").val() == "0"){
                alert("一括更新する承認ルートを選択してください。");
                $("#selShokuzaiShoninRouteAllUpdate").focus();
                break;
            }
            if (confirm("対象仕入先に紐づく食材の承認ルートを一括更新します。\nよろしいですか？")) {
                <%'承認ルート一括更新処理へ進む '%>
                asShoninRouteAllUpdate();
            }
            break;
        case "imgSetting_Insert":    <%'『登録』（企業仕入先設定レイヤ・ボタン） '%>
            asOnClickKigyoShiiresakiUpdate(xName);
            break;
        case "imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender":    <%' 『企業発行適格請求書_事業者登録番号出力適用日』（企業仕入先設定レイヤ・カレンダー） '%>
            apKigyoTekikakuSeikyusho_DateZigyosyaNo = cfCreateDateObj("lngKigyoTekikakuSeikyusho_DateZigyosyaNo", "企業発行適格請求書_事業者登録番号出力適用日", "", $("#hidTekikakuSeikyuStartDate").val().substr(0,4), $("#hidKigyoTekikakuSeikyusho_DateZigyosyaNo_MaxYear").val(), ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").offset().top) - <% cwStr(P_CON_TOP_KIGYO_TEKIKAKU_SEIKYUSYO_DATE_ZIGYOSYA_TOUROKU_NUM_CALENDER) %>);
            apKigyoTekikakuSeikyusho_DateZigyosyaNo.showCalendar();
            $(".titleBgColor").css("font-size","9pt");
            break;
        case "imgKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Calender":    <%' 『企業発行適格請求書_新事業者区分開始日』（企業仕入先設定レイヤ・カレンダー） '%>
            apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun = cfCreateDateObj("lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun", "企業発行適格請求書_新事業者区分開始日", "", $("#hidShinZigyosyaKubunStartDate").val().substr(0,4), $("#hidKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_MaxYear").val(), ($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").offset().top) - <% cwStr(P_CON_TOP_KIGYO_TEKIKAKU_SEIKYUSYO_DATE_ZIGYOSYA_TOUROKU_NUM_CALENDER) %>);
            apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun.showCalendar();
            break;
        case "imgSetting_Delete":    <%'『削除』（企業仕入先設定レイヤ・ボタン） '%>
            if (!confirm(MSG_COMF004)) {
                break;
            }
            <%'削除実行 '%>
            asSetting_Update(xName);
            break;
        case "imgReset_Insert": <%' 『入力リセット』（企業仕入先設定レイヤ・ボタン） '%>
            asInitialize_Setting(true);
            break;
        case "imgShokuzaiKensaku_Shokuchi": <%' 諸口区分の食材検索 '%>
            asOpenPopupShokuzaiLayer(<% cwStr(P_CON_SHOKUZAI_KENSAKU_SHOKUCHI) %>);
            break;
        case "imgShokuzaiKensaku_CenterFee_Normal": <%' ｾﾝﾀｰﾌｨｰの食材検索(標準税率) '%>
            asOpenPopupShokuzaiLayer(<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_NORMAL) %>);
            break;
        case "imgShokuzaiKensaku_CenterFee_Keigen": <%' ｾﾝﾀｰﾌｨｰの食材検索(軽減税率) '%>
            asOpenPopupShokuzaiLayer(<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_KEIGEN) %>);
            break;
        case "imgShokuzaiKensaku_CenterFee_Hikazei": <%' ｾﾝﾀｰﾌｨｰの食材検索(非課税) '%>
            asOpenPopupShokuzaiLayer(<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_HIKAZEI) %>);
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'企業仕入先設定レイヤの税額算定区分の表示設定'%>
    $(document).on("change", "#selKigyoTekikakuSeikyusho_ZigyosyaKubun", function() {
        let xShowFlag = true;
        if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() == 1) {
            xShowFlag = false;
        }
        asToggle_TaxSanteiKubun_SelectView(xShowFlag);
    });

    <%'企業仕入先設定レイヤの新税額算定区分の表示設定'%>
    $(document).on("change", "#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun", function() {
        let xShowFlag = true;
        if ($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() == 1) {
            xShowFlag = false;
        }
        asToggle_ShinTaxSanteiKubun_SelectView(xShowFlag);
    });

    <%'企業仕入先設定レイヤの新事業者区分の表示設定'%>
    $(document).on("change", ".dateZigyosyaStart", function() {
        const xShowFlag = ($(this).val() == "");
        $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val(0);
        <%'企業仕入先設定レイヤの新税額算定区分の表示設定'%>
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(xShowFlag);
        asToggle_ShinTaxSanteiKubun_SelectView(true);
    });

    $(document).on("click", "#imgKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Calender", function() {
        const xShowFlag = ($(this).val() !== "");
        $("#idZigyosyaKubun_BaseNew").val(0);
        <%'企業仕入先設定レイヤの新税額算定区分の表示設定'%>
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(xShowFlag);
        asToggle_ShinTaxSanteiKubun_SelectView(true);
    });

    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        return true;
    };

    <%'コード・指定方法(仕入先コード) '%>
    $("input[name=intShiiresakiCodeShiteiMethod]").click(asChangeShiiresakiCodeShiteiMethod);

    <%'コード・指定方法(自社仕入先コード) '%>
    $("input[name=intJishaShiiresakiCodeShiteiMethod]").click(asChangeJishaShiiresakiCodeShiteiMethod);

    <%' 企業仕入先マスタを閉じるときにTMFL70の画面も閉じる '%>
    $(window).on("unload", function () {
        if (apWindowShoninRouteSettings) {
            apWindowShoninRouteSettings.close();
        }
    });
    
    <%'カレンダーの設定 '%>
    $(document).on("change", "#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y, #lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M, #lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D", apKigyoTekikakuSeikyusho_DateZigyosyaNo.setWeekName);
    $(document).on("change", "#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y, #lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M, #lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D", apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun.setWeekName);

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
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    asChangeShiiresakiCodeShiteiMethod();
    asChangeJishaShiiresakiCodeShiteiMethod();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        <%'検索実行を初期表示で行う '%>
        $("img[name=imgCmdSearch]").click();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'************************************************************************
%>
function afValidateInput(){
    var $xObj;
    var $xObj2;
    var xMethod;

    <%'仕入先コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    $xObj = $("#strShiiresakiCodeFrom");
    $xObj2 = $("#strShiiresakiCodeTo");
    xMethod = $("input[name=intShiiresakiCodeShiteiMethod]:checked").val();
    if( !afValidateCheck_Code($xObj,$xObj2,xMethod,8,true)) {
        return false;
    }

    <%'自社仕入先コード：コードチェック・半角文字数チェック(4)・大小比較チェック '%>
    $xObj = $("#strJishaShiiresakiCodeFrom");
    $xObj2 = $("#strJishaShiiresakiCodeTo");
    xMethod = $("input[name=intJishaShiiresakiCodeShiteiMethod]:checked").val();
    if( !afValidateCheck_Code($xObj,$xObj2,xMethod,8,false) ) {
        return false;
    }

    <%'名称：禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#strShiiresakiName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}


<%
'************************************************************************
'*  JS関数名    : afValidateCheck_Code
'*  機能概要    : 入力検索条件内のコードに関する値を検証する
'*   引数       : $vObjFrom : コードFrom
'*              :   $vObjTo : コードTo
'*              :   vMethod : コードの検索指定
'*              :   vKetasu : 桁数
'*              :vNumChkFlg : 数値チェックﾌﾗｸﾞ
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
function afValidateCheck_Code($vObjFrom,$vObjTo,vMethod,vKetasu,vNumChkFlg){
    switch(vMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            cfValidateSQL_jQueryObj($vObjFrom);
            if( vNumChkFlg ){
                if (!cfValidateIsCode_jQueryObj($vObjFrom)) {
                    return false;
                }
            }
            if (!cfValidateHankakuLength_jQueryObj($vObjFrom, vKetasu)) {
                return false;
            }
            if (vMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($vObjTo);
                if( vNumChkFlg ){
                    if (!cfValidateIsCode_jQueryObj($vObjTo)) {
                        return false;
                    }
                }
                if (!cfValidateHankakuLength_jQueryObj($vObjTo, vKetasu)) {
                    return false;
                }

                if ($vObjFrom.val() != "" && $vObjTo.val() != "") {
                    if( vNumChkFlg ){
                        if ($vObjFrom.val()-0 > $vObjTo.val()-0) {
                            alert("コードの範囲指定が誤っています");
                            $vObjFrom.focus();
                            return false;
                        }
                    }else{
                        if ($vObjFrom.val() > $vObjTo.val()) {
                            alert("コードの範囲指定が誤っています");
                            $vObjFrom.focus();
                            return false;
                        }
                    }
                }
            } else {
                $vObjTo.val("");
            }
            break;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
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
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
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
'*  JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理(仕入先コード)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'************************************************************************
%>
function asChangeShiiresakiCodeShiteiMethod() {
    var xPrototypeCodeShiteiMethod = $("#idShiiresakiCodeShiteiMethod input[name=intShiiresakiCodeShiteiMethod]:checked").val();
    switch (xPrototypeCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        //値指定
        $("#strShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShiiresakiCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShiiresakiCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShiiresakiCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeJishaShiiresakiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理(自社仕入先コード)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13 新規作成 by 藤本
'************************************************************************
%>
function asChangeJishaShiiresakiCodeShiteiMethod() {
    var xPrototypeCodeShiteiMethod = $("#idJishaShiiresakiCodeShiteiMethod input[name=intJishaShiiresakiCodeShiteiMethod]:checked").val();
    switch (xPrototypeCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
            //値指定
            $("#strJishaShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strJishaShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strJishaShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idJishaShiiresakiCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strJishaShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strJishaShiiresakiCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strJishaShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idJishaShiiresakiCodeText").show();
            break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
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
        ,url        : "../tmf400/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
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
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            <%'検索条件保持%>
            apMeisaiParameter.addFormDefById("hidShiiresakiCodeFrom");
            apMeisaiParameter.addFormDefById("hidShiiresakiCodeTo");
            apMeisaiParameter.addFormDefById("hidShiiresakiCodeShiteiMethod");
            apMeisaiParameter.addFormDefById("hidJishaShiiresakiCodeFrom");
            apMeisaiParameter.addFormDefById("hidJishaShiiresakiCodeTo");
            apMeisaiParameter.addFormDefById("hidJishaShiiresakiCodeShiteiMethod");
            apMeisaiParameter.addFormDefById("hidShiiresakiName");
            apMeisaiParameter.addFormDefById("hidShiiresakiNameShiteiMethod");
            apMeisaiParameter.addFormDefById("hidSettingShiteiMethod");
            apMeisaiParameter.addFormDefById("hidHyojijunShiteiMethod");
            apMeisaiParameter.addFormDefById("hidblnPrecedence");

            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apMeisaiParameter.addFormDefById("lngShiiresakiCode_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' タイムアウトエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' サーバーエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
    asConsoleLog(responseText, "asMeisaiSearch");
    if (responseText && responseText.length > 1024) {
        asConsoleLog(responseText.substr(responseText.length - 1024), "asMeisaiSearch");
    }
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
            break;
        case "intCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "intMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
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
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmf400/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });

}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSettingLayer
'*  機能概要    : 企業仕入先設定レイヤ表示(ajax)
'*  引数        : ShiiresakiCode : 仕入先コード
'*              : vSetteiZumiFlg : 既に企業仕入先マスタ登録済みかどうかのﾌﾗｸﾞ
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'************************************************************************
%>
function asOpenPopupSettingLayer(ShiiresakiCode,vSetteiZumiFlg) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {  "strLogName" : $("#strLogName").val() 
                     ,"lngShiiresakiCode"    : ShiiresakiCode
                     ,"intSetteiZumiFlg"     : vSetteiZumiFlg
                    }
    asDebugShowMap(xDataMap, "asOpenPopupSettingLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divMain_Setting").html("");
    $("#idMessageBlock_Setting").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Setting"
        ,name       : "asOpenPopupSettingLayer"
        ,url        : "../tmf400/kensakuAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidMeisaiSearchResult_registLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    asInitialize_Setting(false);
                    asShowLayer("divSettingLayer");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_Setting").html(responseText);
            $("#divMain_Setting").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupSettingLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupSettingLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}


<%
'******
'*----- 企業仕入先設定レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Setting
'*  機能概要    : 企業仕入先設定レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*          　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
%>
function asInitialize_Setting(vResetFlg) {
    if (vResetFlg) {

        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmSetting.reset();

        <%'諸口置換・ｾﾝﾀｰﾌｨｰにおける食材名・食材コードの初期化'%>
        asInitialize_Setting_ShokuzaiCodeAndName();
    }

    <%'新事業者区分の表示制御 '%>
    if  ($(".dateZigyosyaStart").val() == "") {
        var xDate = $(".dateZigyosyaStart").val("");
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(true);
    } else {
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(false);
    }
    

    <%'税額算定区分の表示制御 '%>
    if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>) {
        asToggle_TaxSanteiKubun_SelectView(false);
    } else {
        asToggle_TaxSanteiKubun_SelectView(true);
    }

    <%'新税額算定区分の表示制御 '%>
    if ($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>) {
        asToggle_ShinTaxSanteiKubun_SelectView(false);
    } else {
        asToggle_ShinTaxSanteiKubun_SelectView(true);
    }

    <%'仕入先登録番号、事業者登録番号出力適用日の表示制御 '%>
     if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %> 
        || $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>) {
        asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(false);
    }
    else{
        asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(true);	
    }
    if (!vResetFlg) {
        <%'閉じる前の確認要求(共通関数を上書き) '%>
        cfConfirmClosePopup = function() {
            var xFlgModify = false;
            <%'二段目のレイヤであれば、閉じる前の確認要求は不要のため、処理を抜ける'%>
            if( $(".PopupWrapperSecond").is(":visible") ){
                return true;
            }
            if ($("#strShiiresakiRyakuName").val() !== cfConfirmClosePopup.strShiiresakiRyakuName) {
                xFlgModify = true;
            }
            if ($("#strJishaShiiresakCode").val() !== cfConfirmClosePopup.strJishaShiiresakCode) {
                xFlgModify = true;
            }
            if ($("#selShimebiList").val() !== cfConfirmClosePopup.selShimebiList) {
                xFlgModify = true;
            }
            if ($("#selShiharaiSite").val() !== cfConfirmClosePopup.selShiharaiSite) {
                xFlgModify = true;
            }
            if ($("#selShiharaibiList").val() !== cfConfirmClosePopup.selShiharaibiList) {
                xFlgModify = true;
            }
            if ($("input[name=intShiharaiKubun]:checked").val() !== cfConfirmClosePopup.intShiharaiKubun) {
                xFlgModify = true;
            }
            if ($("#selShiharaiHouhou").val() !== cfConfirmClosePopup.selShiharaiHouhou) {
                xFlgModify = true;
            }
            if ($("#selGokeiHasuKetasu").val() !== cfConfirmClosePopup.selGokeiHasuKetasu) {
                xFlgModify = true;
            }
            if ($("#selGokeiHasuShoriKubun").val() !== cfConfirmClosePopup.selGokeiHasuShoriKubun) {
                xFlgModify = true;
            }
            if ($("#selShohizeiKubun").val() !== cfConfirmClosePopup.selShohizeiKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngDaihyoTaxrateKubun]:checked").val() !== cfConfirmClosePopup.lngDaihyoTaxrateKubun) {
                xFlgModify = true;
            }
            if ($("#selShohizeiKeisanKubun").val() !== cfConfirmClosePopup.selShohizeiKeisanKubun) {
                xFlgModify = true;
            }
            if ($("#selShohizeiHasuKetasu").val() !== cfConfirmClosePopup.selShohizeiHasuKetasu) {
                xFlgModify = true;
            }
            if ($("#selShohizeiHasuShoriKubun").val() !== cfConfirmClosePopup.selShohizeiHasuShoriKubun) {
                xFlgModify = true;
            }
            if ($("#selTaxKeisanHouhouKirikaeGatsudo_Y").val() !== cfConfirmClosePopup.selTaxKeisanHouhouKirikaeGatsudo_Y) {
                xFlgModify = true;
            }
            if ($("#selTaxKeisanHouhouKirikaeGatsudo_M").val() !== cfConfirmClosePopup.selTaxKeisanHouhouKirikaeGatsudo_M) {
                xFlgModify = true;
            }
            if ($("input[name=lngTaxKeisanHouhouKubun]:checked").val() !== cfConfirmClosePopup.lngTaxKeisanHouhouKubun) {
                xFlgModify = true;
            }
            if ($("#selShiharaiTuuchishoMeisaiKubun").val() !== cfConfirmClosePopup.selShiharaiTuuchishoMeisaiKubun) {
                xFlgModify = true;
            }
            if ($("#selDenpyoControlKubun").val() !== cfConfirmClosePopup.selDenpyoControlKubun) {
                xFlgModify = true;
            }
            if ($("#selSoubahinUseKubun").val() !== cfConfirmClosePopup.selSoubahinUseKubun) {
                xFlgModify = true;
            }
            if ($("#selGyoshaInin").val() !== cfConfirmClosePopup.selGyoshaInin) {
                xFlgModify = true;
            }
            if ($("#selKaikakeshimeShoninKubun").val() !== cfConfirmClosePopup.selKaikakeshimeShoninKubun) {
                xFlgModify = true;
            }
            if ($("#selShokuzaiJidoShoninKubun").val() !== cfConfirmClosePopup.selShokuzaiJidoShoninKubun) {
                xFlgModify = true;
            }
            if ($("#selMasterTankaJidoHaneiKubun").val() !== cfConfirmClosePopup.selMasterTankaJidoHaneiKubun) {
                xFlgModify = true;
            }
            if ($("#selTenpoShiireTankaSetteiKubun").val() !== cfConfirmClosePopup.selTenpoShiireTankaSetteiKubun) {
                xFlgModify = true;
            }
            if ($("#selOBmaintKubun").val() !== cfConfirmClosePopup.selOBmaintKubun) {
                xFlgModify = true;
            }
            if ($("#selChoseiDenpyoOutputTenpo").val() !== cfConfirmClosePopup.selChoseiDenpyoOutputTenpo) {
                xFlgModify = true;
            }
            if ($("#selChoseiDenpyoOutputBumon").val() !== cfConfirmClosePopup.selChoseiDenpyoOutputBumon) {
                xFlgModify = true;
            }
            if ($("#selChoseiDenpyoOutputKamoku").val() !== cfConfirmClosePopup.selChoseiDenpyoOutputKamoku) {
                xFlgModify = true;
            }
            if ($("#selHacchuMishiyoKubun").val() !== cfConfirmClosePopup.selHacchuMishiyoKubun) {
                xFlgModify = true;
            }
            if ($("#selDenpyoTankaControlKubun").val() !== cfConfirmClosePopup.selDenpyoTankaControlKubun) {
                xFlgModify = true;
            }
            if ($("#selShokuzaiJidoKirikaeKubun").val() !== cfConfirmClosePopup.selShokuzaiJidoKirikaeKubun) {
                xFlgModify = true;
            }
            if ($("#selShokuchiToriatukaiKubun").val() !== cfConfirmClosePopup.selShokuchiToriatukaiKubun) {
                xFlgModify = true;
            }
            if ($("input[name=rdoShiiresakiUseShokuzaiSettingKubun]:checked").val() !== cfConfirmClosePopup.rdoShiiresakiUseShokuzaiSettingKubun) {
                xFlgModify = true;
            }
            if ($("input[name=rdoShokuzaiShoninRouteUseKubun]:checked").val() !== cfConfirmClosePopup.rdoShokuzaiShoninRouteUseKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]:checked").val() !== cfConfirmClosePopup.lngTekikakuSeikyushoJigyoshaNumberOutputKubun) {
                xFlgModify = true;
            }
            if ($("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val() !== cfConfirmClosePopup.strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber) {
                xFlgModify = true;
            }
            if ($("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y) {
                xFlgModify = true;
            }
            if ($("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M) {
                xFlgModify = true;
            }
            if ($("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D) {
                xFlgModify = true;
            }
            if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() !== cfConfirmClosePopup.selKigyoTekikakuSeikyusho_ZigyosyaKubun) {
                xFlgModify = true;
            }
            if ($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() !== cfConfirmClosePopup.selKigyoTekikakuSeikyusho_ShinZigyosyaKubun) {
                xFlgModify = true;
            }
            if ($("input[name=intKigyoTekikakuSeikyusho_TaxSanteiKubun]:checked").val() !== cfConfirmClosePopup.intKigyoTekikakuSeikyusho_TaxSanteiKubun) {
                xFlgModify = true;
            }
            if ($("input[name=intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun]:checked").val() !== cfConfirmClosePopup.intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun) {
                xFlgModify = true;
            }
            if ($("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y) {
                xFlgModify = true;
            }        
            if ($("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M) {
                xFlgModify = true;
            }        
            if ($("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").val() !== cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D) {
                xFlgModify = true;
            }        
            if ($("#strKigyoTekikakuSeikyusho_Message").val() !== cfConfirmClosePopup.strKigyoTekikakuSeikyusho_Message) {
                xFlgModify = true;
            }
            if ($("input[name=rdoZenginFormatTesuryoKubun]:checked").val() !== cfConfirmClosePopup.rdoZenginFormatTesuryoKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateSettingsUseKubun]:checked").val() !== cfConfirmClosePopup.lngRebateSettingsUseKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateKingakuTaxrateKubun]:checked").val() !== cfConfirmClosePopup.lngRebateKingakuTaxrateKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateDenpyoCreateKubun]:checked").val() !== cfConfirmClosePopup.lngRebateDenpyoCreateKubun) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateDenpyoOutputKubun]:checked").val() !== cfConfirmClosePopup.lngRebateDenpyoOutputKubun) {
                xFlgModify = true;
            }
            if ($("#strShokuzaiCode_CenterFee_Normal").val() !== cfConfirmClosePopup.strShokuzaiCode_CenterFee_Normal) {
                xFlgModify = true;
            }
            if ($("#strShokuzaiCode_CenterFee_Keigen").val() !== cfConfirmClosePopup.strShokuzaiCode_CenterFee_Keigen) {
                xFlgModify = true;
            }
            if ($("#strShokuzaiCode_CenterFee_Hikazei").val() !== cfConfirmClosePopup.strShokuzaiCode_CenterFee_Hikazei) {
                xFlgModify = true;
            }
            if ($("#lngTenpo").val() !== cfConfirmClosePopup.lngTenpo) {
                xFlgModify = true;
            }
            if ($("#lngBumon").val() !== cfConfirmClosePopup.lngBumon) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateCalculateTiming]:checked").val() !== cfConfirmClosePopup.lngRebateCalculateTiming) {
                xFlgModify = true;
            }
            if ($("input[name=lngRebateTankaKetaSu]:checked").val() !== cfConfirmClosePopup.lngRebateTankaKetaSu) {
                xFlgModify = true;
            }
            if ($("#lngRebateTankaHasuShori").val() !== cfConfirmClosePopup.lngRebateTankaHasuShori) {
                xFlgModify = true;
            }
            if ($("#lngRebateKingakuCalculateTanni").val() !== cfConfirmClosePopup.lngRebateKingakuCalculateTanni) {
                xFlgModify = true;
            }
            if ($("#lngRebateKingakuHasuShori").val() !== cfConfirmClosePopup.lngRebateKingakuHasuShori) {
                xFlgModify = true;
            }
            if ($("input[name=intAutoSyukkaKubun]:checked").val() !== cfConfirmClosePopup.intAutoSyukkaKubun) {
                xFlgModify = true;
            }
            if ($("input[name=rdoKenpinControlKubun]:checked").val() !== cfConfirmClosePopup.rdoKenpinControlKubun) {
                xFlgModify = true;
            }

            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
            cfConfirmClosePopup = function() {return true};
            return true;
        };
        apKigyoTekikakuSeikyusho_DateZigyosyaNo.setWeekName();
        apKigyoTekikakuSeikyusho_DateShinZigyosyaKubun.setWeekName();
        cfConfirmClosePopup.strShiiresakiRyakuName = $("#strShiiresakiRyakuName").val();
        cfConfirmClosePopup.strJishaShiiresakCode = $("#strJishaShiiresakCode").val();
        cfConfirmClosePopup.selShimebiList = $("#selShimebiList").val();
        cfConfirmClosePopup.selShiharaiSite = $("#selShiharaiSite").val();
        cfConfirmClosePopup.selShiharaibiList = $("#selShiharaibiList").val();
        cfConfirmClosePopup.intShiharaiKubun = $("input[name=intShiharaiKubun]:checked").val();
        cfConfirmClosePopup.selShiharaiHouhou = $("#selShiharaiHouhou").val();
        cfConfirmClosePopup.selGokeiHasuKetasu = $("#selGokeiHasuKetasu").val();
        cfConfirmClosePopup.selGokeiHasuShoriKubun = $("#selGokeiHasuShoriKubun").val();
        cfConfirmClosePopup.selShohizeiKubun = $("#selShohizeiKubun").val();
        cfConfirmClosePopup.lngDaihyoTaxrateKubun = $("input[name=lngDaihyoTaxrateKubun]:checked").val();
        cfConfirmClosePopup.selShohizeiKeisanKubun = $("#selShohizeiKeisanKubun").val();
        cfConfirmClosePopup.selShohizeiHasuKetasu = $("#selShohizeiHasuKetasu").val();
        cfConfirmClosePopup.selShohizeiHasuShoriKubun = $("#selShohizeiHasuShoriKubun").val();
        cfConfirmClosePopup.selTaxKeisanHouhouKirikaeGatsudo_Y = $("#selTaxKeisanHouhouKirikaeGatsudo_Y").val();
        cfConfirmClosePopup.selTaxKeisanHouhouKirikaeGatsudo_M = $("#selTaxKeisanHouhouKirikaeGatsudo_M").val();
        cfConfirmClosePopup.lngTaxKeisanHouhouKubun = $("input[name=lngTaxKeisanHouhouKubun]:checked").val();
        cfConfirmClosePopup.selShiharaiTuuchishoMeisaiKubun = $("#selShiharaiTuuchishoMeisaiKubun").val();
        cfConfirmClosePopup.selDenpyoControlKubun = $("#selDenpyoControlKubun").val();
        cfConfirmClosePopup.selSoubahinUseKubun = $("#selSoubahinUseKubun").val();
        cfConfirmClosePopup.selGyoshaInin = $("#selGyoshaInin").val();
        cfConfirmClosePopup.selKaikakeshimeShoninKubun = $("#selKaikakeshimeShoninKubun").val();
        cfConfirmClosePopup.selShokuzaiJidoShoninKubun = $("#selShokuzaiJidoShoninKubun").val();
        cfConfirmClosePopup.selMasterTankaJidoHaneiKubun = $("#selMasterTankaJidoHaneiKubun").val();
        cfConfirmClosePopup.selTenpoShiireTankaSetteiKubun = $("#selTenpoShiireTankaSetteiKubun").val();
        cfConfirmClosePopup.selOBmaintKubun = $("#selOBmaintKubun").val();
        cfConfirmClosePopup.selChoseiDenpyoOutputTenpo = $("#hidSelChoseiDenpyoOutputTenpo").val();
        cfConfirmClosePopup.selChoseiDenpyoOutputBumon = $("#hidSelChoseiDenpyoOutputBumon").val();
        cfConfirmClosePopup.selChoseiDenpyoOutputKamoku = $("#hidSelChoseiDenpyoOutputKamoku").val();
        cfConfirmClosePopup.selHacchuMishiyoKubun = $("#selHacchuMishiyoKubun").val();
        cfConfirmClosePopup.selDenpyoTankaControlKubun = $("#selDenpyoTankaControlKubun").val();
        cfConfirmClosePopup.selShokuzaiJidoKirikaeKubun = $("#selShokuzaiJidoKirikaeKubun").val();
        cfConfirmClosePopup.selShokuchiToriatukaiKubun = $("#selShokuchiToriatukaiKubun").val(); 
        cfConfirmClosePopup.rdoShiiresakiUseShokuzaiSettingKubun = $("input[name=rdoShiiresakiUseShokuzaiSettingKubun]:checked").val();
        cfConfirmClosePopup.rdoShokuzaiShoninRouteUseKubun = $("input[name=rdoShokuzaiShoninRouteUseKubun]:checked").val();
        cfConfirmClosePopup.lngTekikakuSeikyushoJigyoshaNumberOutputKubun = $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]:checked").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D").val();
        cfConfirmClosePopup.selKigyoTekikakuSeikyusho_ZigyosyaKubun = $("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val();
        cfConfirmClosePopup.selKigyoTekikakuSeikyusho_ShinZigyosyaKubun = $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val();
        cfConfirmClosePopup.intKigyoTekikakuSeikyusho_TaxSanteiKubun = $("input[name=intKigyoTekikakuSeikyusho_TaxSanteiKubun]:checked").val();
        cfConfirmClosePopup.intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun = $("input[name=intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun]:checked").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").val();
        cfConfirmClosePopup.lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").val();
        cfConfirmClosePopup.strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber = $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val();
        cfConfirmClosePopup.strKigyoTekikakuSeikyusho_Message = $("#strKigyoTekikakuSeikyusho_Message").val();
        cfConfirmClosePopup.rdoZenginFormatTesuryoKubun = $("input[name=rdoZenginFormatTesuryoKubun]:checked").val();
        cfConfirmClosePopup.lngRebateSettingsUseKubun = $("input[name=lngRebateSettingsUseKubun]:checked").val();
        cfConfirmClosePopup.lngRebateKingakuTaxrateKubun = $("input[name=lngRebateKingakuTaxrateKubun]:checked").val();
        cfConfirmClosePopup.lngRebateDenpyoCreateKubun = $("input[name=lngRebateDenpyoCreateKubun]:checked").val();
        cfConfirmClosePopup.lngRebateDenpyoOutputKubun = $("input[name=lngRebateDenpyoOutputKubun]:checked").val();
        cfConfirmClosePopup.strShokuzaiCode_CenterFee_Normal = $("#strShokuzaiCode_CenterFee_Normal").val();
        cfConfirmClosePopup.strShokuzaiCode_CenterFee_Keigen = $("#strShokuzaiCode_CenterFee_Keigen").val();
        cfConfirmClosePopup.strShokuzaiCode_CenterFee_Hikazei = $("#strShokuzaiCode_CenterFee_Hikazei").val();
        cfConfirmClosePopup.lngTenpo = $("#hidTenpo").val();
        cfConfirmClosePopup.lngBumon = $("#hidBumon").val();
        cfConfirmClosePopup.lngRebateCalculateTiming = $("input[name=lngRebateCalculateTiming]:checked").val();
        cfConfirmClosePopup.lngRebateTankaKetaSu = $("input[name=lngRebateTankaKetaSu]:checked").val();
        cfConfirmClosePopup.lngRebateTankaHasuShori = $("#lngRebateTankaHasuShori").val();
        cfConfirmClosePopup.lngRebateKingakuCalculateTanni = $("#lngRebateKingakuCalculateTanni").val();
        cfConfirmClosePopup.lngRebateKingakuHasuShori = $("#lngRebateKingakuHasuShori").val();
        cfConfirmClosePopup.intAutoSyukkaKubun = $("input[name=intAutoSyukkaKubun]:checked").val();
        cfConfirmClosePopup.intAutoSyukkaKubun = $("input[name=intAutoSyukkaKubun]:checked").val();
        cfConfirmClosePopup.rdoKenpinControlKubun = $("input[name=rdoKenpinControlKubun]:checked").val();
        cfConfirmClosePopup.intSetteiKengenKubun_BeforeChange = $("#intSetteiKengenKubun_BeforeChange").val();
    }
    <%'消費税計算区分のセレクトボックスchange処理を実行'%>
    asShohizeiKeisanKubunChange();
    <%'伝票制御区分のセレクトボックスchange処理を実行'%>
    asDenpyoControlKubunChange();
    <%'企業発行適格請求書 仕入先登録番号のテキストボックスchange処理を実行'%>
    asKigyoTekikakuSeikyushoShiiresakiTourokuNumberChange();
    <%'食材自動承認区分のセレクトボックスchannge処理を実行'%>
    asShokuzaiJidoShoninKubunChange(false);
    <%'食材承認ルート使用有無区分のラジオボタンchannge処理を実行'%>
    asShokuzaiShoninRouteUseKubunChange(false);
    <%'タブ初期化処理'%>
    asjChangeTab(<% cwStr(P_CON_TAB_SHIIRESAKI) %>);
    <%'クッキー値の適用...今回対象無し'%>
    <%'諸口置換のセレクトボックスのchange処理を実行'%>
    asShokuchiChikanKubunChange();
    <%'割戻設定使用区分ラジオボタンのchange処理を実行'%>
    asRebateSettingsUseKubunChange();
    <%'割戻伝票出力区分ラジオボタンのchange処理を実行'%>
    asRebateDenpyoOutputKubunChange();
    <%'店舗毎単価使用区分ラジオボタンのdisabled処理を実行'%>
    asTenpogotoTankaUseKubunDisabled();
    <%'表示制御'%>
    $("#divMain_Setting").show();
}


<%'
'************************************************************************
'*  JS関数名    : asInitialize_Setting_ShokuzaiCodeAndName
'*  機能概要    : 企業仕入先設定レイヤ内の食材コードと食材名に関する表示初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asInitialize_Setting_ShokuzaiCodeAndName() {
    $("#strShokuzaiCode_Shokuchi").val($("#hidShokuzaiCode_Shokuchi_InitValue").val());
    $("#strShokuzaiName_Shokuchi").text($("#hidShokuzaiName_Shokuchi_InitValue").val());
    $("#strShokuzaiCode_CenterFee_Normal").val($("#hidShokuzaiCode_CenterFee_Normal_InitValue").val());
    $("#strShokuzaiName_CenterFee_Normal").text($("#hidShokuzaiName_CenterFee_Normal_InitValue").val());
    $("#strShokuzaiCode_CenterFee_Keigen").val($("#hidShokuzaiCode_CenterFee_Keigen_InitValue").val());
    $("#strShokuzaiName_CenterFee_Keigen").text($("#hidShokuzaiName_CenterFee_Keigen_InitValue").val());
    $("#strShokuzaiCode_CenterFee_Hikazei").val($("#hidShokuzaiCode_CenterFee_Hikazei_InitValue").val());
    $("#strShokuzaiName_CenterFee_Hikazei").text($("#hidShokuzaiName_CenterFee_Hikazei_InitValue").val());
}


<%
'************************************************************************
'*  JS関数名    : asjChangeTab
'*  機能概要    : タブ操作
'*  引数        : xKey : クリックされたタブ
'*              :        (1:P_CON_TAB_SHIIRESAKI(仕入先情報),
'*              :         2:P_CON_TAB_TORIHIKI(取引情報),
'*              :         3:P_CON_TAB_CENTER_FEE(ｾﾝﾀｰﾌｨｰ情報))
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*             : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
%>
function asjChangeTab(xKey) {            
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    $(".tbl_Tab").toggle(false);
    $(".cell_tab").removeClass("cell_tab_on, cell_tab_off");
    $(".cell_tab").addClass("cell_tab_off");
    switch(xKey){
        case <% cwstr(P_CON_TAB_SHIIRESAKI) %>:
            $("#tbl_Shiiresaki").toggle(true);
            $("#cell_Shiiresaki").removeClass("cell_tab_off");
            $("#cell_Shiiresaki").addClass("cell_tab_on");
            $(".sample-container").addClass("hidden-SettingKengenText");
            $(".sample-container").removeClass("visible-SettingKengenText");
            break;
        case <% cwStr(P_CON_TAB_TORIHIKI) %>:
            $("#tbl_Torihiki").toggle(true);
            $("#cell_Torihiki").removeClass("cell_tab_off");
            $("#cell_Torihiki").addClass("cell_tab_on");
            $(".sample-container").removeClass("hidden-SettingKengenText");
            $(".sample-container").addClass("visible-SettingKengenText");
            break;
        case <% cwStr(P_CON_TAB_CENTER_FEE) %>:
            $("#tbl_CenterFee").toggle(true);
            $("#cell_CenterFee").removeClass("cell_tab_off");
            $("#cell_CenterFee").addClass("cell_tab_on");
            $(".sample-container").addClass("hidden-SettingKengenText");
            $(".sample-container").removeClass("visible-SettingKengenText");
            break;
        default:
    }
    asShowLayer("divSettingLayer");
}

<%
'************************************************************************
'*  JS関数名    : asChangeselTaxKeisanHouhouKirikaeGatsudo()
'*  機能概要    : 消費税計算方法切替月度のセレクトボックス(年と月それぞれ)変更時の処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 19.3.27 No.18_041 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asChangeselTaxKeisanHouhouKirikaeGatsudo(){
    <%' セレクトボックスの年と月を"yyyy/MM"の形でhidden値にセットする '%>
    $("#selTaxKeisanHouhouKirikaeGatsudo").val($("#selTaxKeisanHouhouKirikaeGatsudo_Y").val() + "/" + $("#selTaxKeisanHouhouKirikaeGatsudo_M").val());
}

<%
'************************************************************************
'*  JS関数名    : asShohizeiKeisanKubunChange()
'*  機能概要    : 消費税計算区分のセレクトボックス変更時の処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 19.3.27 No.18_041 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'************************************************************************
%>
function asShohizeiKeisanKubunChange(){
    <%' 適格請求書発行事業者登録番号出力区分の制御処理を実施 '%>
    asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun();


    <% '消費税計算区分の選択値を取得 %>
    var selectedValShohizei = $("#selShohizeiKeisanKubun").val();
    <% '請求システム出力区分の選択中のインデックスを保持 %>
    var selectedIndexSeikyu = $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex");
    <% '請求システム出力区分の要素数を取得 %>
    var count = $("#strSeikyuSystemSyutsuryokuKubun").children().length;
    for (var i=0; i<count; i++) {
        <% '請求システム出力区分のカスタムデータ属性を取得 %>
        var seikyuKubun = $("#strSeikyuSystemSyutsuryokuKubun option:eq("+ i +")");
        if($.inArray(selectedValShohizei, seikyuKubun.data("val")) !== -1){
            <% 'カスタムデータ属性と消費税計算区分の選択値が一致していたらセレクトを表示 %>
            seikyuKubun.show();
        }else{
            <% 'セレクトを非表示 %>
            seikyuKubun.hide();
        }
    }
    <% '現在選択中の請求システム出力区分が表示されているか %>
    if($("#strSeikyuSystemSyutsuryokuKubun option:selected").css("display") == "none"){
        <% '表示されていない場合、消費税計算区分に応じて一番上の値を選択 %>
        switch (Number(selectedValShohizei)){
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 0);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 0);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 1);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 2);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 3);
                break;
        }
    }else{
        <% '表示されている場合、選択値はそのまま %>
        $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", selectedIndexSeikyu)
    }

    <% '消費税計算区分に応じて調整伝票出力店舗・部門・科目の制御処理を実施 %>
    asSelChoseiDenpyoOutputDisabled();
}
<%
'************************************************************************
'*  JS関数名    : asSelChoseiDenpyoOutputDisabled()
'*  機能概要    : 消費税計算区分のセレクトボックス変更による調整伝票出力店舗・部門・科目の活性制御
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'************************************************************************
%>
function asSelChoseiDenpyoOutputDisabled(){

    <% '消費税計算区分の選択値を取得 %>
    var selectedValShohizei = $("#selShohizeiKeisanKubun").val();

    <% '消費税計算区分に応じて調整伝票出力店舗・部門・科目の活性制御をする %>
    switch (Number(selectedValShohizei)){
        case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>:
            <% '店舗・部門・科目の活性 %>
            $("#selChoseiDenpyoOutputTenpo").prop("disabled",false);
            $("#selChoseiDenpyoOutputBumon").prop("disabled",false);
            $("#selChoseiDenpyoOutputKamoku").prop("disabled",false);
            break;
        case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>:
            <% '店舗・部門・科目の非活性 %>
            $("#selChoseiDenpyoOutputTenpo").prop("disabled",true);
            $("#selChoseiDenpyoOutputBumon").prop("disabled",true);
            $("#selChoseiDenpyoOutputKamoku").prop("disabled",true);
            break;
        case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO) %>:
            <% '科目の活性、店舗・部門の非活性 %>
            $("#selChoseiDenpyoOutputTenpo").prop("disabled",true);
            $("#selChoseiDenpyoOutputBumon").prop("disabled",true);
            $("#selChoseiDenpyoOutputKamoku").prop("disabled",false);
            break;
        case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON) %>:
            <% '科目の活性、店舗・部門の非活性 %>
            $("#selChoseiDenpyoOutputTenpo").prop("disabled",true);
            $("#selChoseiDenpyoOutputBumon").prop("disabled",true);
            $("#selChoseiDenpyoOutputKamoku").prop("disabled",false);
            break;
        case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO) %>:
            <% '科目の活性、店舗・部門の非活性 %>
            $("#selChoseiDenpyoOutputTenpo").prop("disabled",true);
            $("#selChoseiDenpyoOutputBumon").prop("disabled",true);
            $("#selChoseiDenpyoOutputKamoku").prop("disabled",false);
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asDenpyoControlKubunChange()
'*  機能概要    : 伝票制御区分のセレクトボックス変更時の処理(セレクト下部のラベルが変わる)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'************************************************************************
%>
function asDenpyoControlKubunChange(){
    switch($("#selDenpyoControlKubun").val() - 0){
        case <% cwstr(P_CON_DENPYO_CONTROL_KUBUN_NASHI) %>:
            $("#spanHacchuDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE) %>");
            $("#spanKigyoKihyoShinkiDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE) %>");
            $("#spanShiiresakiKihyoShinkiDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE) %>");

            <%'『検品制御区分』制御'%>
            $("input[name=rdoKenpinControlKubun]").prop('disabled',true);
            $("#rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_NOT_EXIST) %>").prop('checked', true);
            break;
        case <% cwstr(P_CON_DENPYO_CONTROL_KUBUN_HACCHUJOJI) %>:
            $("#spanHacchuDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_ALL_TIME) %>");
            $("#spanKigyoKihyoShinkiDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE) %>");
            $("#spanShiiresakiKihyoShinkiDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE) %>");
            
            <%'『検品制御区分』制御'%>
            $("input[name=rdoKenpinControlKubun]").prop('disabled',true);
            $("#rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_NOT_EXIST) %>").prop('checked', true);
            break;
        case <% cwstr(P_CON_DENPYO_CONTROL_KUBUN_SOHO_HACCHUJOJI) %>:
            $("#spanHacchuDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_ALL_TIME) %>");
            $("#spanKigyoKihyoShinkiDenpyo").html("<% = P_CON_MSG_DENPYO_UPD_NG_AFTER_SYUKKA_KANRYO %>");
            $("#spanShiiresakiKihyoShinkiDenpyo").html("<% = P_CON_MSG_DENPYO_UPD_NG_AFTER_KENPIN_KANRYO %>");
            
            <%'『検品制御区分』制御'%>
            $("input[name=rdoKenpinControlKubun]").prop('disabled',false);
            break;
        case <% cwstr(P_CON_DENPYO_CONTROL_KUBUN_SOHO) %>:
            $("#spanHacchuDenpyo").html("<% cwStr(P_CON_MSG_DENPYO_UPD_NG_AFTER_SYUKKA_KENPIN_KANRYO) %>");
            $("#spanKigyoKihyoShinkiDenpyo").html("<% = P_CON_MSG_DENPYO_UPD_NG_AFTER_SYUKKA_KANRYO %>");
            $("#spanShiiresakiKihyoShinkiDenpyo").html("<% = P_CON_MSG_DENPYO_UPD_NG_AFTER_KENPIN_KANRYO %>");
            
            <%'『検品制御区分』制御'%>
            $("input[name=rdoKenpinControlKubun]").prop('disabled',false);
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asKigyoTekikakuSeikyushoShiiresakiTourokuNumberChange()
'*  機能概要    : 企業発行適格請求書 仕入先登録番号のテキストボックス変更時の処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asKigyoTekikakuSeikyushoShiiresakiTourokuNumberChange(){
    <%' 適格請求書発行事業者登録番号出力区分の制御処理を実施 '%>
    asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun();
}

<%
'************************************************************************
'*  JS関数名    : asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun()
'*  機能概要    : 適格請求書発行事業者登録番号出力区分の活性・非活性制御
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 以下３項目の値状態より制御が確定する
'*              : ・発注区分  
'*              : ・消費税計算区分 
'*              : ・企業発行適格請求書 仕入先登録番号 
'*  更新履歴    : Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'************************************************************************
%>
function asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun(){

    <%' 発注区分によって適格請求書仕入先登録番号の取得を判断分けする '%>
    var xTaishoTourokuNumber;
    switch($("#intShiiresakiHacchuKubun").val()){
        case "<% cwStr(P_CON_HACCHU_KUBUN_FAX) %>":
        case "<% cwStr(P_CON_HACCHU_KUBUN_MISANKA) %>":
            xTaishoTourokuNumber = $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val();
            break;
        default:
            xTaishoTourokuNumber = $("#strTekikakuSeikyushoJigyoshaNumber").val();
            break;
    }
    
    var $control = $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]");
    if(xTaishoTourokuNumber == ""){
        <%' 適格請求書仕入先登録番号が空だった場合は適格請求書発行事業者登録番号出力区分を全非活性とする '%>
        <%' (強制的に「出力しない」に戻す)' %>
        $control.prop("disabled",true);
        $control.val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
    }else{
        $control.prop("disabled",false);

        <%' 消費税計算区分が1(：伝票単位)以外だった場合は適格請求書発行事業者登録番号出力区分のうち[納品明細書に出力]のみを非活性とする '%>
        <%' (非活性後、選択されていたら強制的に「出力しない」に戻す)' %>
        
        var xTaxKeisanKubun = $("#selShohizeiKeisanKubun").val();
        $control = $("#lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>");
        if(xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>"){
            $control.prop("disabled",true);
            if($control.prop("checked")){
                $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]").val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
            }
        }else{
            $control.prop("disabled",false);
        }

        <%' 消費税計算区分が企業請求単位、伝票単位のいずれでも無い場合は適格請求書発行事業者登録番号出力区分のうち[支払通知書に出力]のみを非活性とする '%>
        <%' (非活性後、選択されていたら強制的に「出力しない」に戻す)' %>

        $control = $("#lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>");

        if(xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>" && xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>" ){
            $control.prop("disabled",true);
            if($control.prop("checked")){
                $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]").val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
            }
        }else{
            $control.prop("disabled",false);
        }

    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView
'*  機能概要    : 企業仕入先設定レイヤの仕入先登録番号、事業者登録番号出力適用日の表示制御（企業仕入先設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:非表示/非活性
'*                             false:表示/活性
'*  備考        : レイヤ読み込み時・事業者区分セレクトボックス変更時に使用
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*             : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(vActiveFlag){
    if($("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y").val() != ""  && $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M").val() != "" && $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D").val() != ""){
        var $xDateZigyosyaStart = "" + $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y").val() + "/" + $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M").val() + "/" + $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D").val() + "";
        var $xnowDate = $("#strWorkCreateDate").val().substring(0, 10);

        //新事業者区分開始日 <= システム日付の場合
        if($xDateZigyosyaStart <= $xnowDate){
            if($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val()-0 != 1){
                <% '事業者登録番号出力適用日の表示制御 %>
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").prop("disabled",true);
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").prop("disabled",true);
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").prop("disabled",true);     
                $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").hide();
                <% '仕入先登録番号の表示制御 %>
                $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled",true);
            }
            else{
                <% '事業者登録番号出力適用日の表示制御 %>
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").prop("disabled",false);
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").prop("disabled",false);
                $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").prop("disabled",false);     
                $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").show();
                <% '仕入先登録番号の表示制御 %>
                $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled",false);
            }
        }
        else{
            <% '事業者登録番号出力適用日の表示制御 %>
            $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").prop("disabled",vActiveFlag);
            $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").prop("disabled",vActiveFlag);
            $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").prop("disabled",vActiveFlag);
            if (vActiveFlag) {
                $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").hide();
            } else {
                $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").show();
            }
            <% '仕入先登録番号の表示制御 %>
            $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled",vActiveFlag);

        }
    }
    else{
        <% '事業者登録番号出力適用日の表示制御 %>
        $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y").prop("disabled",vActiveFlag);
        $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M").prop("disabled",vActiveFlag);
        $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D").prop("disabled",vActiveFlag);
        if (vActiveFlag) {
            $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").hide();
        } else {
            $("#imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender").show();
        }
        <% '仕入先登録番号の表示制御 %>
        $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled",vActiveFlag);
    }
}

<%
'************************************************************************
'*  JS関数名    : asShokuzaiShoninRouteUseKubunChange()
'*  機能概要    : 食材承認ルート使用有無区分のラジオボタン変更時の処理
'*  引数        : vIsChangeEvent : イベント発火元が対象ラジオボタンのOnChangeイベントであった場合true , 初期化処理より呼び出された場合はfalse
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>
function asShokuzaiShoninRouteUseKubunChange(vIsChangeEvent){
    if($("input[name=rdoShokuzaiShoninRouteUseKubun]:checked").length > 0){
        <%' 食材承認ルート関連項目("食材承認ルート設定画面へ"ボタンと"食材承認ルート一括更新"列)の表示切替を行う '%>
        switch($("input[name=rdoShokuzaiShoninRouteUseKubun]:checked").val() - 0){
            case <% cwstr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON) %>:
                $("img[name=imgShokuzaiShoninRouteSetting]").show();
                $("#trShoninRouteAllUpdate").show();
                break;
            default:
                $("img[name=imgShokuzaiShoninRouteSetting]").hide();
                $("#trShoninRouteAllUpdate").hide();
                break;
        }
    }
    
    <%' ラジオボタン変更時に食材承認ルート機能に関する警告出力判断を行う '%>
    if(vIsChangeEvent){
        asAlertShoninRouteSettingsInvalid();
    }
}


<%'
'************************************************************************
'*  JS関数名    : asPopup_ShokuzaiShoninRouteSettings
'*  機能概要    : 食材承認ルート設定画面をポップアップ表示する
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>
var apWindowShoninRouteSettings;
function asPopup_ShoninRouteSettings(){
    <%'既に遷移先のポップアップを開いている場合は閉じる '%>
    if (apWindowShoninRouteSettings != null && !apWindowShoninRouteSettings.closed) {
        apWindowShoninRouteSettings.close();
    }
    apWindowShoninRouteSettings
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowShoninRouteSettings"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes,width=1250,height=550");
    document.formPopupShoninRouteSettings.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asShoninRouteAllUpdate
'*  機能概要    : 食材承認ルート一括更新処理を実施
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>
function asShoninRouteAllUpdate(){
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {   
        "strLogName" : $("#strLogName").val() 
      , "lngShiiresakiCode"  : $("#lngShiiresakiCode").val() 
      , "lngShoninRouteCode" : $("#selShokuzaiShoninRouteAllUpdate").val() 
    }
    asDebugShowMap(xDataMap, "asShoninRouteAllUpdate")
    $("#idMessageBlock_Setting").hide();
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asShoninRouteAllUpdate"
        ,url        : "../tmf400/kensakuAjax_shoninRouteAllUpdate.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 成功時処理 '%>
                    alert("<% cwStr(MSG_INF003) %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Insert(json.strResultMessage);
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asShokuzaiJidoShoninKubunChange()
'*  機能概要    : 食材自動承認区分のセレクトボックス変更時の処理(食材自動切替区分の活性/非活性の制御)
'*  引数        : vIsChangeEvent : イベント発火元が対象セレクトのOnChangeイベントであった場合true , 初期化処理より呼び出された場合はfalse
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
function asShokuzaiJidoShoninKubunChange(vIsChangeEvent){
    switch($("#selShokuzaiJidoShoninKubun").val() - 0){
        case <% cwstr(P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL) %>:
            $("#selShokuzaiJidoKirikaeKubun").prop("disabled",false);
            break;
        default:
            $("#selShokuzaiJidoKirikaeKubun").prop("disabled",true);
            break;
    }

    <%' セレクトボックス変更時に食材承認ルート機能に関する警告出力判断を行う '%>
    if(vIsChangeEvent){
        asAlertShoninRouteSettingsInvalid();
    }
}

<%
'************************************************************************
'*  JS関数名    : asAlertShoninRouteSettingsInvalid()
'*  機能概要    : 食材承認ルート設定内容の機能動作に関する警告文の表示判断を行う
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>
function asAlertShoninRouteSettingsInvalid() {
    <%'以下の場合に警告表示を行う  '%>
    <%'  ・食材自動承認区分　　　　　：承認有り（新規登録・更新両方）'%>
    <%'  ・食材承認ルート使用有無区分：使用する  '%>
    if($("#selShokuzaiJidoShoninKubun").val() - 0 == <% cwstr(P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL) %>){
        if( $("input[name=rdoShokuzaiShoninRouteUseKubun]:checked").val() - 0 == <% cwstr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON) %>){
            alert("食材自動承認区分が「承認有り（新規食材・更新食材両方）」に設定されているため、食材承認ルートの設定内容は機能しません。");
        }
    }

}

<%
'************************************************************************
'*  JS関数名    : asRebateSettingsUseKubunChange()
'*  機能概要    : 割戻設定使用区分のラジオボタン変更時の処理(割戻関連項目の活性/非活性の制御)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : rebate-settings      : 割戻関連項目部品(セレクトボックス、ラジオボタンetc..)に付与するクラス
'*              : rebate-settings-img  : 割戻関連項目画像(店舗検索虫眼鏡、食材表示ボタンetc..)に付与するクラス
'*              : rebate-settings-span : 割戻関連項目ラベル(食材選択時の食材ラベル)に付与するクラス
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asRebateSettingsUseKubunChange(){
    switch($("input[name=lngRebateSettingsUseKubun]:checked").val() - 0){
        case <% cwstr(P_CON_REBATE_SETTINGS_USE_KUBUN_ON) %>:
            $(".rebate-settings").prop("disabled",false);
            <%' 最終月度の買掛締後から軽減税率開始日を含む月度の終了日までに伝票が存在する場合(旧税率伝票の存在)、割戻伝票作成区分の"作成する"は選択不可とする。("作成しない"強制選択) '%>
            if($("#lngOldTaxRateDenpyoExistsFlg").val() == "1"){
                $("#lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_ON) %>").prop("disabled",true);
                $("#lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF) %>").prop("checked",true);
            }
            $(".rebate-settings-img , .rebate-settings-span").removeClass("nodisp");
            $("#idTenpoSearch").addClass("TenpoSearchAreaOpenerSecond");
            asRebateDenpyoOutputKubunChange();
            break;
        default:
            $(".rebate-settings").prop("disabled",true);
            $(".rebate-settings-img , .rebate-settings-span").addClass("nodisp");
            $("#idTenpoSearch").removeClass("TenpoSearchAreaOpenerSecond");
            break;
    }
}


<%
'************************************************************************
'*  JS関数名    : asRebateDenpyoOutputKubunChange()
'*  機能概要    : 割戻伝票出力区分のラジオボタン変更時の処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asRebateDenpyoOutputKubunChange(){
    switch($("input[name=lngRebateDenpyoOutputKubun]:checked").val() - 0){
        case <% cwstr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO) %>:
            <%'「指定店舗」'%>
            $("#lngTenpo").prop("disabled",false);
            $("#idTenpoSearch").addClass("TenpoSearchAreaOpenerSecond");
            $("#idTenpoSearch > img[name=imgTenpoSearch]").removeClass("nodisp");
            $("#lngBumon").prop("disabled",false);
            break;
        default:
            <%'「店舗部門単位」'%>
            $("#lngTenpo").prop("disabled",true);
            $("#idTenpoSearch").removeClass("TenpoSearchAreaOpenerSecond");
            $("#idTenpoSearch > img[name=imgTenpoSearch]").addClass("nodisp");
            $("#lngBumon").prop("disabled",true);
            break;
    }
}


<%
'************************************************************************
'*  JS関数名    : asShokuchiChikanKubunChange()
'*  機能概要    : 諸口置換のセレクトボックス変更時の処理(企業食材の活性/非活性の制御)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
function asShokuchiChikanKubunChange(){
    switch($("#selShokuchiToriatukaiKubun").val() - 0){
        case <% cwstr(P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON) %>:
            $("img[name=imgShokuzaiKensaku_Shokuchi]").removeClass("nodisp");
            $("#strShokuzaiName_Shokuchi").removeClass("nodisp");
            break;
        default:
            $("img[name=imgShokuzaiKensaku_Shokuchi]").addClass("nodisp");
            $("#strShokuzaiName_Shokuchi").addClass("nodisp");
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asTenpogotoTankaUseKubunDisabled()
'*  機能概要    : 店舗毎単価使用区分のラジオボタン非活性処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 23.4.18   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'************************************************************************
%>
function asTenpogotoTankaUseKubunDisabled(){

    //取引設定マスタでＮ価を利用する場合のみ
    //「店舗毎単価使用区分」"使用しない"選択、非活性
    if($("#apblnTorihikiSetteiNkaUseKubun").val() - 0 == 1){
        $("#rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG) %>").prop({'checked':true,'disabled':true});
        $("#rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK) %>").prop('disabled', true);
    }else{
        $("#rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG) %>").prop('disabled', false);
        $("#rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK) %>").prop('disabled', false);
    }

}


<%
'************************************************************************
'*	JS関数名    : asOpenPopupShokuzaiLayer
'*	機能概要    : 食材検索レイヤ表示(ajax)
'*	引数        : vSetUpKubun : 0:P_CON_SHOKUZAI_KENSAKU_SHOKUCHI(諸口区分)
'*              :             : 1:P_CON_SHOKUZAI_KENSAKU_CENTER_FEE(ｾﾝﾀｰﾌｨｰ)
'*	備考        : 無し
'*  更新履歴    : Rev 15.7.13  新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asOpenPopupShokuzaiLayer(vSetUpKubun) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {          "strLogName" : $("#strLogName").val() 
                      ,"intSetUpKubun"     : vSetUpKubun
                      ,"lngShiiresakiCode" : $("#lngShiiresakiCode").val()
    }
    asDebugShowMap(xDataMap, "asOpenPopupShokuzaiLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divMain_ShokuzaiKensaku").html("");
    $("#idMessageBlock_ShokuzaiKensaku").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_ShokuzaiKensaku"
        ,name       : "asOpenPopupShokuzaiLayer"
        ,url        : "../tmf400/kensakuAjax_shokuzaiLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidMeisaiSearchResult_ShokuzaiLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    asShowLayerSecond("divShokuzaiKensakuLayer");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    asShowMessage_ShokuzaiKensaku("<% Response.Write MSG_INF007 %>");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_ShokuzaiKensaku("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_ShokuzaiKensaku("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_ShokuzaiKensaku("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_ShokuzaiKensaku").html(responseText);
            $("#divMain_ShokuzaiKensaku").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupShokuzaiLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupShokuzaiLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });

}


<%'
'************************************************************************
'*  JS関数名    : asSyokuzaiSetting
'*  機能概要    : 食材設定(ajax)
'*  引数        : vIdx：押下されたIndex
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.13 新規作成 by 藤本
'*              : Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asShokuzaiSetting(vIdx) {
    //食材名称を表示、食材CDをhidden値に入れる
    //起動元が[取引情報タブ]の諸口区分か[割戻設定タブ]内の食材表示各ボタンかを判定
    switch($("#hidSetUpKubun").val()){
        case "<% cwStr(P_CON_SHOKUZAI_KENSAKU_SHOKUCHI) %>":
            $("#strShokuzaiName_Shokuchi").text($("input[name=hidstrShokuzaiName]").eq(vIdx).val());
            $("#strShokuzaiCode_Shokuchi").val($("input[name=hidstrShokuzaiCode]").eq(vIdx).val());
            break;
        case "<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_NORMAL) %>":
            $("#strShokuzaiName_CenterFee_Normal").text($("input[name=hidstrShokuzaiName]").eq(vIdx).val());
            $("#strShokuzaiCode_CenterFee_Normal").val($("input[name=hidstrShokuzaiCode]").eq(vIdx).val());
            break;
        case "<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_KEIGEN) %>":
            $("#strShokuzaiName_CenterFee_Keigen").text($("input[name=hidstrShokuzaiName]").eq(vIdx).val());
            $("#strShokuzaiCode_CenterFee_Keigen").val($("input[name=hidstrShokuzaiCode]").eq(vIdx).val());
            break;
        case "<% cwStr(P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_HIKAZEI) %>":
            $("#strShokuzaiName_CenterFee_Hikazei").text($("input[name=hidstrShokuzaiName]").eq(vIdx).val());
            $("#strShokuzaiCode_CenterFee_Hikazei").val($("input[name=hidstrShokuzaiCode]").eq(vIdx).val());
            break;
    }
	
    //食材レイヤー閉じる
    cfClosePopupSecond();
}

<%
'************************************************************************
'*  JS関数名    : asOnClickKigyoShiiresakiUpdate
'*  機能概要    : 企業仕入先設定更新処理(企業仕入先設定レイヤ)
'*  引数        : vButtonName：押下されたボタン名
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*             : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function asOnClickKigyoShiiresakiUpdate(vButtonName) {
    <%'入力値を検証する '%>
    if (!afValidateInput_Setting()) {
        return false;
    }

    <%'アラートを表示する '%>
    switch ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val()) {
    case "<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) '未設定 %>":
        alert("事業者区分が未設定で更新されます。");
        break;
    }
    
    if (!confirm(MSG_COMF003)) {
        return false;
    }
            
    <%'登録実行 '%>
    if($("#selTaxKeisanHouhouKirikaeGatsudo_Before").val() == $("#selTaxKeisanHouhouKirikaeGatsudo").val()
        && $("#lngTaxKeisanHouhouKubun_Before").val() == $("input[name=lngTaxKeisanHouhouKubun]:checked").val()){
        asSetting_Update(vButtonName);
    }else{
        asSetting_Update_WithLastConfirm(vButtonName);
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Setting
'*  機能概要    : 入力検索条件を検証する(企業仕入先設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function afValidateInput_Setting() {
    var $xObj;

    <%'仕入先略称：禁則チェック・必須チェック・全角文字数チェック(25) '%>
    $xObj = $("#strShiiresakiRyakuName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "仕入先略称")) {
        asjChangeTab(<% cwStr(P_CON_TAB_SHIIRESAKI) %>);
        $xObj.focus();
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
        asjChangeTab(<% cwStr(P_CON_TAB_SHIIRESAKI) %>);
        $xObj.focus();
        return false;
    }

    <%'自社仕入先コード：禁則チェック・半角文字数チェック(8) '%>
    $xObj = $("#strJishaShiiresakCode");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
        asjChangeTab(<% cwStr(P_CON_TAB_SHIIRESAKI) %>);
        $xObj.focus();
        return false;
    }

    if($("#hidSelectExistsFlg_TaxKeisanHouhouKirikaeGatsudo").val() == "1"){
        <%'消費税計算方法切替月度 範囲チェック'%>
        var xGatsudo = $("#selTaxKeisanHouhouKirikaeGatsudo").val();
        if(xGatsudo < $("#strTaxKeisanHouhouKirikaeGatsudoFrom").val() || xGatsudo > $("#strTaxKeisanHouhouKirikaeGatsudoTo").val()){
            alert('<%=Replace(MSG_ERR003_1, "{0}", "消費税計算方法切替月度")%>');
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $("#selTaxKeisanHouhouKirikaeGatsudo_Y").focus();
            return false;
        }

        <%'消費税計算方法切替月度 買掛締済み月度 非選択チェック'%>
        if(xGatsudo <= $("#strKaikakeShimeMaxNengetsu").val()){
            alert('消費税計算方法切替月度に買掛締済みの月度を選択する事は出来ません。');
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $("#selTaxKeisanHouhouKirikaeGatsudo_Y").focus();
            return false;
        }
    }

    <%'仕入先登録番号：禁則チェック・半角文字数チェック(13)・数字チェック (※項目表示時のみ実施) '%>
    if($("#hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val() == "1"){
        $xObj = $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber");
        cfValidateSQL_jQueryObj($xObj);
        if(!cfValidateIsHankaku_jQueryObj($xObj, "仕入先登録番号")) {
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj.focus();
            return false;
        }

        <%'事業者区分が「課税事業者」かつ適格請求書発行事業者番号が未設定の場合 '%>
        if($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>
            && $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val() == "") {
            alert("事業者区分が「課税事業者」の場合は、仕入先登録番号を入力してください。");
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj.focus();
            return false;
        }

        <%'新事業者区分が「課税事業者」かつ適格請求書発行事業者番号が未設定の場合 '%>
        if($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>
            && $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val() == "") {
            alert("新事業者区分が「課税事業者」の場合は、仕入先登録番号を入力してください。");
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj.focus();
            return false;
        }

        <%'半角13文字チェック '%>
        //活性　または　非活性かつ1桁以上の場合のみチェック
       if(!$("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled") || ($("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").prop("disabled") && $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val().length >= 1)){
           if($("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber").val().length !== 13) {
               alert("仕入先登録番号は半角13文字で入力してください。");
               asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
               $xObj.focus();
               return false;
           }
       }

        <%'数字以外が入力されていた場合はエラーとする (共通関数ではゼロサプレス制御が入るため個別にて実施) '%>
        if($xObj.val().trim() !== "" && $xObj.val().trim().match(/^\d+$/) == null){
            alert("仕入先登録番号に正しい数値を入力してください。");
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj.focus();
            return false;
        }
        $xObj.val($xObj.val().trim());
    }

    <%'確認メッセージ：禁則チェック・全角文字数チェック(100) '%>
    $xObj = $("#strKigyoTekikakuSeikyusho_Message");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100, "確認メッセージ")) {
        asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
        $xObj.focus();
        return false;
    }

    <%'割戻設定 入力チェック'%>
    if( $("input[name=lngRebateSettingsUseKubun]:checked").val() == "<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_ON) %>" ){

        <%'割戻金額税率区分が「税率毎の請求額で按分」「取引税率に準拠 」の場合は、食材(軽減税率)および食材(非課税)も必須チェック対象とする '%>
        if($("input[name=lngRebateKingakuTaxrateKubun]:checked").val() == "<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN) %>" 
            || $("input[name=lngRebateKingakuTaxrateKubun]:checked").val() == "<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE) %>"){
            
            <%'値引計上に使用する食材(標準税率)：必須チェック '%>
            if($("#lngShokuzaiExistsFlg_Normal").val() == "1"){
                $xObj = $("#strShokuzaiCode_CenterFee_Normal");
                if (!cfValidateIsBlank_jQueryObj($xObj, "値引計上に使用する食材(標準税率)")) {
                    asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                    return false;
                }
            }

            <%'値引計上に使用する食材(軽減税率)：必須チェック '%>
            if($("#lngShokuzaiExistsFlg_Keigen").val() == "1"){
                $xObj = $("#strShokuzaiCode_CenterFee_Keigen");
                if (!cfValidateIsBlank_jQueryObj($xObj, "値引計上に使用する食材(軽減税率)")) {
                    asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                    return false;
                }
            }
        
            <%'値引計上に使用する食材(非課税)：必須チェック '%>
            if($("#lngShokuzaiExistsFlg_Hikazei").val() == "1"){
                $xObj = $("#strShokuzaiCode_CenterFee_Hikazei");
                if (!cfValidateIsBlank_jQueryObj($xObj, "値引計上に使用する食材(非課税)")) {
                    asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                    return false;
                }
            }
        } else {
        
            <%'値引計上に使用する食材(標準税率)：必須チェック '%>
            $xObj = $("#strShokuzaiCode_CenterFee_Normal");
            if (!cfValidateIsBlank_jQueryObj($xObj, "値引計上に使用する食材(標準税率)")) {
                asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                return false;
            }

        }
    
        <%'店舗セレクトおよび部門セレクト必須チェックは、割戻伝票出力区分が「指定店舗」の場合のみ実施 '%>
        if ($("input[name=lngRebateDenpyoOutputKubun]:checked").val() == "<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO) %>"){
            <%'店舗：必須チェック '%>
            $xObj = $("#lngTenpo");
            if ( $xObj.val() == "0" ) {
                alert('<%=Replace(MSG_ERR004, "{0}", "店舗")%>');
                asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                $xObj.focus();
                return false;
            }

            <%'部門：必須チェック '%>
            $xObj = $("#lngBumon");
            if ( $xObj.children().length != 1 && $("#lngBumon option:selected" ).val() == "0" ) {
                alert('<%=Replace(MSG_ERR004, "{0}", "部門")%>');
                asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);
                $xObj.focus();
                return false;
            }
        }
    }

    <%'事業者登録番号出力適用日：日付妥当性チェック '%>
    switch($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0){
        case <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) %>:
            <% '企業発行適格請求書_事業者区分が未設定の場合 %>
            break;
        default:
            if($("#hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateZigyosyaNo").val() == "1"){
                var $xKigyoTekikakuSeikyushoDateZigyosyaNoY = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y");
                var $xKigyoTekikakuSeikyushoDateZigyosyaNoM = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M");
                var $xKigyoTekikakuSeikyushoDateZigyosyaNoD = $("#lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D");
                if ($xKigyoTekikakuSeikyushoDateZigyosyaNoY.val() != "" && $xKigyoTekikakuSeikyushoDateZigyosyaNoM.val() != "" && $xKigyoTekikakuSeikyushoDateZigyosyaNoD.val() != "") {
                    if (!cfValidateIsDate_jQueryObj($xKigyoTekikakuSeikyushoDateZigyosyaNoY, $xKigyoTekikakuSeikyushoDateZigyosyaNoM, $xKigyoTekikakuSeikyushoDateZigyosyaNoD)) {
                        return false;
                    }
                }
            }
            break;
    }

    <%'新事業者区分開始日：日付妥当性チェック '%>
    if($("#hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateShinZigyosyaKubun").val() == "1"){
        $xObj = $("#strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber");
        var $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y");
        var $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M");
        var $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D");
        if ($xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD.val() !== "") {
            if (!cfValidateIsDate_jQueryObj($xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY, $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM, $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD)) {
                asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
                $xObj = $("#lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y");
                $xObj.focus();
                return false;
            }
        }
        if ($xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.val() == "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM.val() == "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD.val() == "") {
            return true;
        }
        if ($xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.val() == "" || $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM.val() == "" || $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD.val() == "")  {
            alert("日付の設定が誤っています。");
            $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.focus();
            return false;
        }

        <%'事業者区分が「未設定」で新事業者区分開始日が設定されているかチェック '%>
        if($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) %>
            && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD.val() !== "" ) {
            alert("事業者区分が未設定で新事業者区分開始日が設定されています。");
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj = $("#selKigyoTekikakuSeikyusho_ZigyosyaKubun");
            $xObj.focus();
            return false;
        }

        <%'新事業者区分が「未設定」かつ新事業者開始日が設定されているかチェック '%>
        if($("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) %>
            && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunY.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunM.val() !== "" && $xKigyoTekikakuSeikyushoDateShinZigyosyaKubunD.val() !== "" ) {
            alert("新事業者区分が未設定です。");
            asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);
            $xObj = $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun");
            $xObj.focus();
            return false;
        }
    }

    return true;
}

    
<%'
'************************************************************************
'*  JS関数名    : asSetting_Update_WithLastConfirm
'*  機能概要    : 登録処理（企業仕入先設定レイヤ）
'*  引数        : xName : クリックしたオブジェクトのname
'*  備考        : 無し
'*  更新履歴    : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asSetting_Update_WithLastConfirm(xName){
    const MSG_DENPYO_EXISTS = "消費税計算方法切替月度の変更により、消費税額が変わる可能性がある伝票が存在します。既存伝票に変更後の消費税計算方法を反映させる場合は、伝票更新を行う必要があります。\n\nこのまま設定を変更してもよろしいですか？"
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = {          
        "strLogName"        : $("#strLogName").val() 
      , "lngShiiresakiCode" : $("#lngShiiresakiCode").val()
      , "selTaxKeisanHouhouKirikaeGatsudo_Before" : $("#selTaxKeisanHouhouKirikaeGatsudo_Before").val()
      , "selTaxKeisanHouhouKirikaeGatsudo_After"  : $("#selTaxKeisanHouhouKirikaeGatsudo").val()
      , "lngTaxKeisanHouhouKubun_Before"          : $("#lngTaxKeisanHouhouKubun_Before").val()
      , "lngTaxKeisanHouhouKubun_After"           : $("input[name=lngTaxKeisanHouhouKubun]:checked").val()
      , "selShimebiList"                          : $("#selShimebiList").val()
    }

    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asSetting_Update_WithLastConfirm");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetting_Update_WithLastConfirm"
        ,url        : "../tmf400/kensakuAjax_checkChangeTaxDenpyo.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(xResult, textStatus, jqXHR) { // 正常系処理
            try {
                <%'結果メッセージ表示'%>
                if (xResult.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'伝票データが存在していれば確認メッセージを表示する'%>
                    if(xResult.lngDenpyoExistsFlg == 1){
                        if(!confirm(MSG_DENPYO_EXISTS)){
                            return false;
                        }
                    }
                    asSetting_Update(xName);
                }else{
                    asShowMessage_Insert(xResult.strResultMessage);
                }
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
                asConsoleLog(e, "asSetting_Update");
            }
         }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_Setting").html(jqXHR.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(jqXHR);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            csSessionCheck_Ajax(jqXHR.responseText);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }

});

}

<%'
'************************************************************************
'*  JS関数名    : asSetting_Update
'*  機能概要    : 登録処理（企業仕入先設定レイヤ）
'*  引数        : xName : クリックしたオブジェクトのname
'*  備考        : 無し
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
%>
function asSetting_Update(xName) {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' パラメータ取得のためのオブジェクトをフレームより作成 '%>
    apSettingParameter = cfCreateParameterObj("frmSetting");
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apSettingParameter.getDataMap();
    xDataMap["strSourceId"] = xName;

    <%' 割戻設定使用区分が[使用しない]であった場合、hidden値として設定されている[値引計上に使用する食材]の値を削除する '%>
    if($("input[name=lngRebateSettingsUseKubun]:checked").val() == "<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_OFF) %>"){
        xDataMap["strShokuzaiCode_CenterFee_Normal"] = ""
        xDataMap["strShokuzaiCode_CenterFee_Keigen"] = ""
        xDataMap["strShokuzaiCode_CenterFee_Hikazei"] = ""
    }
    
    <%' 割戻伝票出力区分が[店舗部門単位]であった場合、非活性となっている店舗CDおよび部門CDの値を削除する '%>
    if($("input[name=lngRebateDenpyoOutputKubun]:checked").val() == "<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON) %>"){
        xDataMap["lngTenpo"] = "0"
        xDataMap["lngBumon"] = "0"
    }

    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asSetting_Update");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetting_Update"
        ,url        : "../tmf400/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(xResult, textStatus, jqXHR) { // 正常系処理
            try {
                <%'結果メッセージ表示'%>
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'現在のページで、再検索を実行 '%>
                    var xObj = new Object;
                    xObj.id = "intCurrentPage";
                    asReDisplay_MeisaiSearch(xObj);
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Setting").hide();
                    cfConfirmClosePopup = function() {return true};
                
                    <%'新規登録の場合かつ食材承認ルート使用有無区分が「使用する」だった場合に「食材承認ルート設定画面へ」ボタンの表示を行う'%>
                    if(xResult.lngNewMasterRegistFlg == 1 && xResult.lngShokuzaiShoninRouteUseKubun == 1){
                        $("#imgShokuzaiShoninRouteSetting_NewMasterRegist").show();
                    }else{
                        $("#imgShokuzaiShoninRouteSetting_NewMasterRegist").hide();
                    }
                }
                asShowMessage_Insert(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
                asConsoleLog(e, "asSetting_Update");
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMain_Setting").html(jqXHR.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(jqXHR);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            csSessionCheck_Ajax(jqXHR.responseText);
            <%' ajaxWait画面非表示化 '%>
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
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Setting").html(vMessage);
    $("#idMessageBlock_Setting").show();
    asShowLayer("divSettingLayer");
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_ShokuzaiKensaku
'*  機能概要    : 食材検索レイヤに指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
function asShowMessage_ShokuzaiKensaku(vMessage) {
    $("#spanMessage_ShokuzaiKensaku").html(vMessage);
    $("#idMessageBlock_ShokuzaiKensaku").show();
    asShowLayerSecond("divShokuzaiKensakuLayer");
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingZigyosyaKubun_BaseSelectNew
'*  機能概要    : 企業仕入先設定レイヤの新事業者区分の表示制御（企業仕入先設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:非表示/非活性
'*                             false:表示/活性
'*  備考        : 
'*  更新履歴    : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(vActiveFlag){
    $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").prop("disabled",vActiveFlag);
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_TaxSanteiKubun_SelectView
'*  機能概要    : 企業仕入先設定レイヤの税額算定区分の表示制御（企業仕入先設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:非表示/非活性
'*                             false:表示/活性
'*  備考        : 
'*  更新履歴    : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function asToggle_TaxSanteiKubun_SelectView(vActiveFlag){
    $("input[name='intKigyoTekikakuSeikyusho_TaxSanteiKubun']").prop("disabled",vActiveFlag);
    <%'事業者登録番号出力適用日の表示制御 '%>
    if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %> 
        || $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>) {
            asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(false);
    } else {
        asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_ShinTaxSanteiKubun_SelectView
'*  機能概要    : 企業仕入先設定レイヤの新税額算定区分の表示制御（企業仕入先設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:非表示/非活性
'*                             false:表示/活性
'*  備考        : 
'*  更新履歴    : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'************************************************************************
%>
function asToggle_ShinTaxSanteiKubun_SelectView(vActiveFlag){
    $("input[name='intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun']").prop("disabled",vActiveFlag);
    <%'事業者登録番号出力適用日の表示制御 '%>
    if ($("#selKigyoTekikakuSeikyusho_ZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %> 
        || $("#selKigyoTekikakuSeikyusho_ShinZigyosyaKubun").val() - 0 == <% cwstr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>) {
            asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(false);
    } else {
        asToggle_TaxSanteiKubun_DateZigyosyaNo_SelectView(true);
    }
}
// -->
</script>
<%
End Sub
%>
