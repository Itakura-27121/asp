<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'************************************************************************
    
    '--------------------------------------------------
    ' 明細画面JS関数
    ' (必要な関数を追加・削除してください)
    '--------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
        '企業検索レイヤーを利用
        Call csIncludeKigyoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    If apintFcMode <> G_CON_FC_MODE_NORMAL Or apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
        '店舗セレクトボックスを利用
        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
        '店舗検索レイヤーを利用
        Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apPrevTanaoroshiDate;
var apThisTanaoroshiDate;
var apTanaCal;

$(function(){
    <%'ParameterObj取得 '%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("intHeaderKey1");
    apKensakuParameter.addCookieDef("intHeaderKey2");
    apKensakuParameter.addCookieDef("intHeaderKey3");
    apKensakuParameter.addCookieDef("blnIsKaiPage");
    apKensakuParameter.addCookieDef("intKikanShiteiKubun");
    apKensakuParameter.addCookieDef("intOutputFormat");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得 '%>
    apPrevTanaoroshiDate = cfCreateDateObj("datePrevTanaoroshiDate", "前回棚卸日");
    apThisTanaoroshiDate = cfCreateDateObj("dateThisTanaoroshiDate", "今回棚卸日");
    <%'カレンダー初期化処理 '%>
    apTanaCal = cfGetTgCalenderObj(G_CON_TG_TANAOROSHI_COUNT);
    apTanaCal.strCalenderId  = "idTanaoroshiCount"; // 省略可
    apTanaCal.intFcMode      = $("#idSelect_Common_Mode").val();
    apTanaCal.intTenpoKbn    = $("#idSelect_Common_TenpoKubun").val();
    apTanaCal.strKitenDay    = $("#idSelect_Common_KitenDay").val();
    apTanaCal.strKigyoId     = "<% = cfIIf((apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER), "idKigyoSelector", "") %>";
    apTanaCal.strTenpoId     = "<% = cfIIf(apintLogonKubun = P_CON_LOGON_KUBUN_HONBU, "idTenpoSelector", "") %>";
    apTanaCal.strNameFrom    = "前回棚卸日";
    apTanaCal.strIdFromY     = "datePrevTanaoroshiDate_Y";
    apTanaCal.strIdFromM     = "datePrevTanaoroshiDate_M";
    apTanaCal.strIdFromD     = "datePrevTanaoroshiDate_D";
    apTanaCal.intMinYearFrom = <% = cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>;
    apTanaCal.intMaxYearFrom = <% = cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>;
    apTanaCal.callbackFrom   = apPrevTanaoroshiDate.setWeekName;
    apTanaCal.strNameTo      = "今回棚卸日";
    apTanaCal.strIdToY       = "dateThisTanaoroshiDate_Y";
    apTanaCal.strIdToM       = "dateThisTanaoroshiDate_M";
    apTanaCal.strIdToD       = "dateThisTanaoroshiDate_D";
    apTanaCal.intMinYearTo   = <% = cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>;
    apTanaCal.intMaxYearTo   = <% = cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>;
    apTanaCal.callbackTo     = apThisTanaoroshiDate.setWeekName;

    
    //---------------------------------------------------
    // 画像ボタン押下イベントに処理をバインド
    //---------------------------------------------------
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $(".img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdSearch":    <%'『検索』（コマンド） '%>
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
                
                <%'クッキー値保存 '%>
                apKensakuParameter.saveCookie();
                
                <%'プレビュー実行 '%>
                asPreview();
                break;

            case "imgPrevTanaoroshiDate_Calender": <%' 『更新日付(From)』（カレンダー） '%>
                apTanaCal.showFrom();
                break;
            case "imgThisTanaoroshiDate_Calender": <%' 『更新日付(To)』（カレンダー） '%>
                apTanaCal.showTo();
                break;
            case "imgReset":    <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $(".img_button").prop("disabled", false);
        
    });
    
    <%'第一キー変更時 '%>
    $("input[name = intHeaderKey1]").change(function (){
        asOnchangeHeaderKey1(this.value);
    });
    
    <%'第二キー変更時 '%>
    $("input[name = intHeaderKey2]").change(function (){
        asOnchangeHeaderKey2(this.value);
    });

    <%'月度指定／日付範囲指定 %>
    $("input[name = intKikanShiteiKubun]").change(function (){
        asOnchangeKikanShiteiRadio(this.value);
    });
    <%'カレンダーの設定 '%>
    $("#datePrevTanaoroshiDate_Y, #datePrevTanaoroshiDate_M, #datePrevTanaoroshiDate_D").change(apPrevTanaoroshiDate.setWeekName);
    $("#dateThisTanaoroshiDate_Y, #dateThisTanaoroshiDate_M, #dateThisTanaoroshiDate_D").change(apThisTanaoroshiDate.setWeekName);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
function asInitialize(vResetFlg) {
    var xHeaderKey1 = csLoadCookie("intHeaderKey1", "<% = apintHeaderKey_1 %>");
    var xHeaderKey2 = csLoadCookie("intHeaderKey2", "<% = apintHeaderKey_2 %>");
    var xHeaderKey3 = csLoadCookie("intHeaderKey3", "<% = apintHeaderKey_3 %>");
    
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("input[name='intKikanShiteiKubun']").val([csLoadCookie("intKikanShiteiKubun", <% = apintKikanShiteiKubun %>)]);
    $("input[name='intOutputFormat']").val([csLoadCookie("intOutputFormat", <% = apintOutputFormat %>)]);
    
    <%'**第一～第三キーの制御（クッキー値のものが無ければ初期値表示） %>
    if ($("#intHeaderKey1_" + xHeaderKey1).length == 1){
        $("input[name='intHeaderKey1']").val([xHeaderKey1]);
    }else{
        $("input[name='intHeaderKey1']").val(["<% = apintHeaderKey_1 %>"]);
    }
    asOnchangeHeaderKey1($("input[name='intHeaderKey1']:checked").val());
    if ($("#intHeaderKey2_" + xHeaderKey2).length == 1){
        $("input[name='intHeaderKey2']").val([xHeaderKey2]);
    }else{
        $("input[name='intHeaderKey2']").val(["<% = apintHeaderKey_2 %>"]);
    }
    asOnchangeHeaderKey2($("input[name='intHeaderKey2']:checked").val());
    if ($("#intHeaderKey3_" + xHeaderKey3).length == 1){
        $("input[name='intHeaderKey3']").val([xHeaderKey3]);
    }else{
        $("input[name='intHeaderKey3']").val(["<% = apintHeaderKey_3 %>"]);
    }
    if ($("#blnIsKaiPage").prop("disabled") == false){
        $("#blnIsKaiPage").val([csLoadCookie("blnIsKaiPage", "<% = apblnIsKaiPage %>")]);
    }

    <%'表示制御 '%>
    apPrevTanaoroshiDate.setWeekName();
    apThisTanaoroshiDate.setWeekName();
    asToggleDivKensaku(true);
    asOnchangeKikanShiteiRadio($("input[name='intKikanShiteiKubun']:checked").val());
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();

        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*  JS関数名    : asOnchangeHeaderKey1
'*  機能概要    : 第一キー変更時の処理（第二キーの表示制御）
'*  引数        : 第一キー選択値
'*  備考        : 
'*  更新履歴    : Rev14.8.6　新規作成 by 森川
'************************************************************************
%>
function asOnchangeHeaderKey1(vValue) {
    
    switch(vValue){
        case "<%=P_CON_HEADER_KEY_TENPO %>":
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %>).hide();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %>).show();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %>).show();
            <%If apblnBumonExist Then %>
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %>).show();
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %>).hide();
            <%End If %>
            
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %> +"']").hide();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %> +"']").show();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %> +"']").show();
            <%If apblnBumonExist Then %>
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %> +"']").show();
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %> +"']").hide();
            <%End If %>
            
            break;
        case "<%=P_CON_HEADER_KEY_TENPOBUMON %>":
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %>).hide();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %>).show();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %>).show();
            
            <%If apblnBumonExist Then %>
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %>).hide();
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %>).hide();
            <%End if %>
            
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %> +"']").hide();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %> +"']").show();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %> +"']").show();
            <%If apblnBumonExist Then %>
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %> +"']").hide();
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %> +"']").hide();
            <%End If %>
            
            break;
        case "<%=P_CON_HEADER_KEY_KAMOKU %>":
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %>).show();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %>).hide();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %>).show();         
            <%If apblnBumonExist Then %>
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %>).hide();
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %>).show();
            <%End if %>
            
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %> +"']").show();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %> +"']").hide();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %> +"']").show();
            <%If apblnBumonExist Then %>
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %> +"']").hide();
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %> +"']").show();
            <%End If %>
            
            
            break;
        case "<%=P_CON_HEADER_KEY_DAIBUNRUI %>":
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %>).show();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %>).hide();
            $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %>).hide();
            <%If apblnBumonExist Then %>
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %>).hide();
                $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %>).show();
            <%End if %>
            
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPO %> +"']").show();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_KAMOKU %> +"']").hide();
            $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %> +"']").hide();
            <%If apblnBumonExist Then %>
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_BUMON %> +"']").hide();
                $("label[for='intHeaderKey2_" + <%=P_CON_HEADER_KEY_TENPOBUMON %> +"']").show();
            <%End If %>           
            
            break;
    }
    <%'第二・三キーの表示初期化 %>
    $("#intHeaderKey2_" + <%=P_CON_HEADER_KEY_NONE %>).prop("checked", true);
    asOnchangeHeaderKey2("<%=P_CON_HEADER_KEY_NONE %>");
}

<%
'************************************************************************
'*  JS関数名    : asOnchangeHeaderKey2
'*  機能概要    : 第二キー変更時の処理（第三キーの表示制御）
'*  引数        : 第二キー選択値
'*  備考        : 
'*  更新履歴    : Rev14.8.6　新規作成 by 森川
'************************************************************************
%>
function asOnchangeHeaderKey2(vValue) {
    
    <%'◆第三キーの制御' %>
    <%'第三キーの"無し"以外を非表示にする %>
    $(".HeaderKey3").hide();
    
    switch(vValue){        
    case "<%=P_CON_HEADER_KEY_KAMOKU %>":
        $("#intHeaderKey3_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %>).show();     
        $("label[for='intHeaderKey3_" + <%=P_CON_HEADER_KEY_DAIBUNRUI %> +"']").show();
        break;
    case "<%=P_CON_HEADER_KEY_DAIBUNRUI %>":
        <%'第一キーが科目の場合のみ %>
        if ($("input[name='intHeaderKey1']:checked").val() == "<%=P_CON_HEADER_KEY_KAMOKU %>"){
            $("#intHeaderKey3_" + <%=P_CON_HEADER_KEY_TENPO %>).show();
            <%If apblnBumonExist Then %>
                $("#intHeaderKey3_" + <%=P_CON_HEADER_KEY_TENPOBUMON %>).show();
            <%End if %>
            $("label[for='intHeaderKey3_" + <%=P_CON_HEADER_KEY_TENPO %> +"']").show();       
            <%If apblnBumonExist Then %>
                $("label[for='intHeaderKey3_" + <%=P_CON_HEADER_KEY_TENPOBUMON %> +"']").show();
            <%End If %>
        }
        break;
    }
    
    <%'初期値設定' %>
    $("#intHeaderKey3_" + <%=P_CON_HEADER_KEY_NONE %>).prop("checked", true);
    
    <%'◆改ページチェックボックスの制御' %>
    if (vValue == "<%=P_CON_HEADER_KEY_NONE %>" ){
        $("#blnIsKaiPage").prop("checked", false);
        $("#blnIsKaiPage").prop("disabled", true);
    }else{
        $("#blnIsKaiPage").prop("disabled", false);
    }
    
}
<%
'************************************************************************
'*  JS関数名    : asOnchangeKikanShiteiRadio
'*  機能概要    : 対象期間指定変更時の処理
'*  引数        : 1:月度選択時　1以外:日付範囲選択時
'*  備考        : 
'*  更新履歴    : Rev14.8.6　新規作成 by 森川
'************************************************************************
%>
function asOnchangeKikanShiteiRadio(vFlg) {
    
    if (vFlg == "<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO %>"){
        <%'【月度指定】 %>
        $("#KikanShitei_Range").hide();
        $("#KikanShitei_Gatsudo").show();
        
        <%If apblnTheoreticalValueFlg Then %>
            <%'実棚未入力食材の活性化' %>
            if($("#hidTheoreticalValueFlg").val()==1){
                $("input[name='intNotInputDisplay']").prop("disabled", false);
            }
        <%End If%>
        
    } else {
        <%'【日付範囲指定】 %>
        $("#KikanShitei_Gatsudo").hide();
        $("#KikanShitei_Range").show();
        
        <%If apblnTheoreticalValueFlg Then %>
            <%'実棚未入力食材を『集計値に含まない』で固定する' %>
            $("#intNotInputDisplay_" + <%=P_CON_NOTINPUT_IGNORE%>).prop("checked", true);
            $("input[name='intNotInputDisplay']").prop("disabled", true);
        <%End If%>
    }
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
function afValidateInput(){
    var xShimeCheckMsg = '';
    
    xShimeCheckMsg = $("#hidZaikoShimeYM_Next").val() + "度の在庫締が行われていないため、\n"
    xShimeCheckMsg = xShimeCheckMsg + $("#hidZaikoShimeYM_CheckMsg").val() + "度までしか選択できません";
    
    if ($("input[name='intKikanShiteiKubun']:checked").val() == "<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO %>"){
        <%'対象期間(月度指定)：必須チェック '%>
        var $xGatsudoY = $("#idTaishoGatsudo_Y");
        var $xGatsudoM = $("#idTaishoGatsudo_M");
        <%if apstrComType = CON_ASPIT Then %>
            <%'From年・数値チェック %>
            if (!cfValidateIsNumeric_jQueryObj($xGatsudoY)) {
                return false;
            }
            <%'From年・範囲チェック %>
            if (!cfValidateYearRange_jQueryObj($xGatsudoY)) {
                return false;
            }
        <%End If %>
        <%'締年月チェック'%>
        if (eval($xGatsudoY.val() + $xGatsudoM.val()) >= eval($("#hidZaikoShimeYM_third").val())){
            alert(xShimeCheckMsg);
            csFocus($xGatsudoY);
            return false;
        }
        
    } else {
        <%'対象期間(日付範囲)：日付妥当性チェック・大小比較チェック '%>
        var $xFromY = $("#datePrevTanaoroshiDate_Y");
        var $xFromM = $("#datePrevTanaoroshiDate_M");
        var $xFromD = $("#datePrevTanaoroshiDate_D");
        var $xToY = $("#dateThisTanaoroshiDate_Y");
        var $xToM = $("#dateThisTanaoroshiDate_M");
        var $xToD = $("#dateThisTanaoroshiDate_D");
        var xFromDate;
        var xToDate;
        <%if apstrComType = CON_ASPIT Then %>
            <%'From年・数値チェック %>
            if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
                return false;
            }
            <%'From年・範囲チェック %>
            if (!cfValidateYearRange_jQueryObj($xFromY)) {
                return false;
            }
            <%'To年・数値チェック %>
            if (!cfValidateIsNumeric_jQueryObj($xToY)) {
                return false;
            }
            <%'To年・範囲チェック %>
            if (!cfValidateYearRange_jQueryObj($xToY)) {
                return false;
            }
        <%End If %>
        <%'From・妥当性チェック %>
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
        <%'To・妥当性チェック %>
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        <%'日付大小チェック (同一日も不可とする)%>
        if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
            return false;
        }
        xFromDate = $xFromY.val() + $xFromM.val() + $xFromD.val();
        xToDate = $xToY.val() + $xToM.val() + $xToD.val();
        if (xFromDate == xToDate){
            alert("日付の範囲指定が誤っています");
            csFocus($xFromY);
            return false;
        }
        
        <%'締年月チェック'%>
        if (eval($xFromY.val() + $xFromM.val() + $xFromD.val()) >= eval($("#hidZaikoShimeYM_third_F").val())){
            alert(xShimeCheckMsg);
            csFocus($xFromY);
            return false;
        }
        if (eval($xToY.val() + $xToM.val() + $xToD.val()) >= eval($("#hidZaikoShimeYM_third_F").val())){
            alert(xShimeCheckMsg);
            csFocus($xToY);
            return false;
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
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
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
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idSearchLayer").attr("title","検索条件を閉じる")
                           .attr("alt","検索条件を閉じる")
                           .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>");
                           
    } else {
        $("#idSearchLayer").attr("title","検索条件を開く")
                           .attr("alt","検索条件を開く")
                           .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asOnChangeKigyoSelect
'*  機能概要    : 企業セレクトの変更時処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6 新規作成  by 森川
'************************************************************************
%>
function asOnChangeKigyoSelect() {
    
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOnChangeKigyoSelect")
      
    <%' 対象期間Divをクリア '%>
    $("#TaishoKikan").html("");
    
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    $("#TaishoKikan").load
        (  "../tgr240/kigyochange_ajax.asp"
          , xDataMap
          , function(text, status) {asOnChangeKigyoSelect_CallBack(text, status);}
        );    

}

//対象期間取得(コールバック)
function asOnChangeKigyoSelect_CallBack(text, status) {
    if (!csSessionCheck_Ajax(text)) {
        return;
    } else {
        if (status == "success") {
             if ($("#hidKigyoChangeResult").val() - 0 == <% = G_CON_RESULT_CODE_NG %>) {
            //NG
                 afShowMessage("<%= MSG_ERR001 %>");
             }else{
                <%'カレンダーの設定 '%>
                $("#datePrevTanaoroshiDate_Y, #datePrevTanaoroshiDate_M, #datePrevTanaoroshiDate_D").change(apPrevTanaoroshiDate.setWeekName);
                $("#dateThisTanaoroshiDate_Y, #dateThisTanaoroshiDate_M, #dateThisTanaoroshiDate_D").change(apThisTanaoroshiDate.setWeekName);
                <%'曜日セット' %>
                apPrevTanaoroshiDate.setWeekName();
                apThisTanaoroshiDate.setWeekName();
                <%'対象期間表示制御' %>
                asOnchangeKikanShiteiRadio($("input[name='intKikanShiteiKubun']:checked").val());
                <%'検索項目活性制御' %>
                <%if apblnTheoreticalValueFlg Then %>
                if($("#hidTheoreticalValueFlg").val()==1 && $("input[name='intKikanShiteiKubun']:checked").val() == "<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO %>" ){
                    $("#intNotInputDisplay_<%=P_CON_NOTINPUT_THEORETICAL_VALUE%>").prop("disabled",false);
                    $("#intNotInputDisplay_<%=P_CON_NOTINPUT_IGNORE%>").prop("disabled",false);
                }else{
                    $("#intNotInputDisplay_<%=P_CON_NOTINPUT_THEORETICAL_VALUE%>").prop("checked",false).prop("disabled",true);
                    $("#intNotInputDisplay_<%=P_CON_NOTINPUT_IGNORE%>").prop("checked",true).prop("disabled",true);   
                }
                <%End If %>
                <%if apblnBumonExist Then %>
                if($("#hidBumonExist").val()==1){
                    $("#intHeaderKey1_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",false);
                    $("#intHeaderKey2_<%=P_CON_HEADER_KEY_BUMON%>").prop("disabled",false);
                    $("#intHeaderKey2_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",false);
                    $("#intHeaderKey3_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",false);
                }else{
                    <%'現在部門がキーに選択されている場合⇒キーから外す' %>
                    if ($("#intHeaderKey1_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("checked")){
                        $("#intHeaderKey1_<%=P_CON_HEADER_KEY_TENPO%>").prop("checked",true);
                        asOnchangeHeaderKey1(<%= P_CON_HEADER_KEY_TENPO%>);
                    }else if($("#intHeaderKey2_<%=P_CON_HEADER_KEY_BUMON%>").prop("checked") || $("#intHeaderKey2_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("checked")){
                        $("#intHeaderKey2_<%=P_CON_HEADER_KEY_NONE%>").prop("checked",true);
                        asOnchangeHeaderKey2(<%= P_CON_HEADER_KEY_NONE%>);
                    }else if($("#intHeaderKey3_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("checked")){
                        $("#intHeaderKey3_<%=P_CON_HEADER_KEY_NONE%>").prop("checked",true);
                    }
                    <%'部門項目の非活性化' %>
                    $("#intHeaderKey1_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",true);
                    $("#intHeaderKey2_<%=P_CON_HEADER_KEY_BUMON%>").prop("disabled",true);
                    $("#intHeaderKey2_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",true);
                    $("#intHeaderKey3_<%=P_CON_HEADER_KEY_TENPOBUMON%>").prop("disabled",true);
                }
                <%End If %>
                
             }
        }else{
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR001%>");
        
            if (window.console) {
                window.console.log(text);
            }
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiSearch() {
    <%'明細Divを非表示' %>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'明細Divをクリア' %>
    $("#divMeisai").html("");
    
    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' Ajax実行 '%>
        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
        $("#divMeisai").load
            (  "../tgr240/meisai_ajax_search.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
    };
    
    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch(null, xCallback);
}
function asMeisaiSearch_CallBack(text, status) {
     <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'ページ遷移ボタンの表示制御' %>
            if ($("#hidMeisaiKigyoListCnt").val() > 0 || $("#hidMeisaiKeyCDListCnt").val() > 0){
                asCtrl_PageMoveBtnDisplay();
            }
            <%'SVRﾛｸﾞｲﾝ時の対象期間ラベルの切り替え' %>
            <%If apintFcMode = G_CON_FC_MODE_SVR Then  %>
                $("#lblMeisaiTaishoKikan").text($("#hidMeisaiTaishoKikanLabel").val())
            <%End If %>
            <%'明細Divを表示' %>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
            apMeisaiParameter.addFormDefById("hidMeisaiHeaderKey1");
            apMeisaiParameter.addFormDefById("hidMeisaiHeaderKey2");
            apMeisaiParameter.addFormDefById("hidMeisaiHeaderKey3");
            apMeisaiParameter.addFormDefById("hidMeisaiOutputFormat");
            apMeisaiParameter.addFormDefById("hidMeisaiIsKaiPage");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("hidMeisaiSelKigyo");
            apMeisaiParameter.addFormDefById("hidMeisaiSelHeaderKey");
            apMeisaiParameter.addFormDefById("hidPrevKigyoFlg");
            apMeisaiParameter.addFormDefById("hidKikanShiteiKubun");
            apMeisaiParameter.addFormDefById("hidselTenpoIndex");
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            afShowMessage("<%= MSG_INF007%>");
            break;
        case <% cwStr(P_CON_ERROR_CODE_ZAIKOKIHON_NONE) %>:
            <%' 在庫基本マスタ無し '%>
            afShowMessage("<%= MSG_INF030%>");
            break;
        default :
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001%>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asCtrl_PageMoveBtnDisplay
'*  機能概要    : 明細部のページ遷移ボタンの表示制御を行う
'*  引数        : 無し
'*  備考        : 明細部のセレクトボックスの選択Indexで判断する
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asCtrl_PageMoveBtnDisplay() {
    var xKigyoListFlg = ($("#selKigyo_meisai").length==1);    //企業リスト存在フラグ
    
    
    <%'非表示にする' %>
    $("#btnPrevData").hide();
    $("#btnNextData").hide();
    
    <%'前のデータボタン' %>
    if($("#selHeaderKey").prop("selectedIndex") > 0){
        $("#btnPrevData").show();
    }
    if (xKigyoListFlg){
        if($("#selKigyo_meisai").prop("selectedIndex") > 0){
           $("#btnPrevData").show();
        }    
    }
    
    <%'次のデータボタン' %>
    if($("#selHeaderKey").prop("selectedIndex") < $('#selHeaderKey option').length-1){
        $("#btnNextData").show();
    }
    if (xKigyoListFlg){
        if($("#selKigyo_meisai").prop("selectedIndex") < $('#selKigyo_meisai option').length-1){
           $("#btnNextData").show();
        }    
    }
    
}
<%
'************************************************************************
'*  JS関数名    : asOnclick_PageMoveBtn
'*  機能概要    : 明細部のページ遷移ボタンの表示制御を行う
'*  引数        : vObj_Id : イベント発生元オブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asOnclick_PageMoveBtn(vObj_Id) {
    var xKigyoListFlg = ($("#selKigyo_meisai").length==1);    //企業リスト存在フラグ
    var xKeyCDListFlg = ($("#selHeaderKey").length==1);       //第一キーリスト存在フラグ
    var xKigyoListLastIdx;  //企業リストの最終Index
    var xKeyCDListLastIdx;  //第一キーリストの最終Index
    var xIdx;
    
    if (xKigyoListFlg){
        xKigyoListLastIdx = $('#selKigyo_meisai option').length-1;
    }
    
    if (xKeyCDListFlg){
        xKeyCDListLastIdx = $('#selHeaderKey option').length-1;
    }
    
    switch(vObj_Id){
    case "btnPrevData":
        <%'前のデータボタン' %>
        if (xKeyCDListFlg){
            <%'--第一キーリスト存在時' %>
            if($("#selHeaderKey").prop("selectedIndex") > 0){
                xIdx = $("#selHeaderKey").prop("selectedIndex") - 1;
                $("#selHeaderKey").prop("selectedIndex", xIdx);
                $("#selHeaderKey").trigger("change");
            }else if(xKigyoListFlg){
                <%'---第一キーリストの最初まで戻った場合→企業リストがあれば前の企業のデータへ' %>
                if ($("#selKigyo_meisai").prop("selectedIndex") > 0){
                    xIdx = $("#selKigyo_meisai").prop("selectedIndex") - 1;
                    $("#selKigyo_meisai").prop("selectedIndex", xIdx);
                    <%'前の企業フラグを立てる' %>
                    $("#hidPrevKigyoFlg").val(1);
                    $("#selKigyo_meisai").trigger("change");
                }
            }
            
        }else if(xKigyoListFlg){
            <%'--第一キーリストなし And 企業リスト存在時' %>
            if ($("#selKigyo_meisai").prop("selectedIndex") > 0){
                xIdx = $("#selKigyo_meisai").prop("selectedIndex") - 1;
                $("#selKigyo_meisai").prop("selectedIndex", xIdx);
                $("#selKigyo_meisai").trigger("change");
            }
        }
        
        break;
    case "btnNextData":
        <%'次のデータボタン' %>
        if (xKeyCDListFlg){
            <%'--第一キーリスト存在時' %>
            if($("#selHeaderKey").prop("selectedIndex") < xKeyCDListLastIdx){
                xIdx = $("#selHeaderKey").prop("selectedIndex") + 1;
                $("#selHeaderKey").prop("selectedIndex", xIdx);
                $("#selHeaderKey").trigger("change");
            }else if(xKigyoListFlg){
                <%'---第一キーリストの最後まで進んだ場合→企業リストがあれば次の企業のデータへ' %>
                if ($("#selKigyo_meisai").prop("selectedIndex") < xKigyoListLastIdx){
                    xIdx = $("#selKigyo_meisai").prop("selectedIndex") + 1;
                    $("#selKigyo_meisai").prop("selectedIndex", xIdx);
                    $("#selKigyo_meisai").trigger("change");
                }
            }
        }else if(xKigyoListFlg){
            <%'--第一キーリストなし And 企業リスト存在時' %>
            if ($("#selKigyo_meisai").prop("selectedIndex") < xKigyoListLastIdx){
                xIdx = $("#selKigyo_meisai").prop("selectedIndex") + 1;
                $("#selKigyo_meisai").prop("selectedIndex", xIdx);
                $("#selKigyo_meisai").trigger("change");
            }
        }
        break;
    }
}


<%
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細部の再表示 or 帳票出力処理を行う
'*  引数        : vObj_Id : イベント発生元オブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj_Id) {
    
    
    $("#strSourceId").val(vObj_Id);
    
    <%'せレクトボックスの選択値をセット(全データ出力の場合は絞り込みなし)' %>
    $("#hidMeisaiSelKigyo").val(<%=P_CON_MEISAI_NO_SELECT %>);
    $("#hidMeisaiSelHeaderKey").val(<%=P_CON_MEISAI_NO_SELECT %>);
    if (vObj_Id != "btnOutPDFAll"){
        if($("#selKigyo_meisai").length==1){
            $("#hidMeisaiSelKigyo").val($("#selKigyo_meisai").val());
        }
        if($("#selHeaderKey").length==1){
            $("#hidMeisaiSelHeaderKey").val($("#selHeaderKey").val());
        }
    }
    
    switch(vObj_Id){
        case "selKigyo_meisai":
        case "selHeaderKey":
        <%' 明細Divを非表示 '%>
        $("#divMeisai").hide();
        break;
    }
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intHeaderKey1"] = xDataMap["hidMeisaiHeaderKey1"];
    xDataMap["intHeaderKey2"] = xDataMap["hidMeisaiHeaderKey2"];
    xDataMap["intHeaderKey3"] = xDataMap["hidMeisaiHeaderKey3"];
    xDataMap["intOutputFormat"] = xDataMap["hidMeisaiOutputFormat"];
    xDataMap["blnIsKaiPage"] = xDataMap["hidMeisaiIsKaiPage"];
    xDataMap["intKikanShiteiKubun"] = xDataMap["hidKikanShiteiKubun"];
    xDataMap["idTenpoSelector"] = xDataMap["hidselTenpoIndex"];
    xDataMap["hidPage"] = csLoadCookie('hidPage');
    xDataMap["hidDate"] = csLoadCookie('hidDate');
    xDataMap["hidTime"] = csLoadCookie('hidTime');
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    <%' 起動元による分岐 '%>
    switch(vObj_Id){
    case "selKigyo_meisai":
        <%'企業セレクト変更時' %>
        $("#divJoken_MeisaiSearch").load
        (  "../tgr240/meisai_ajax_search.asp"
          , xDataMap
          , function(text, status) {asReDisplay_MeisaiSearch_CallBack(text, status);}
        );
        break;
    case "selHeaderKey":
         <%'第一キーセレクト変更時' %>
        $("#divResult_MeisaiSearch").load
        (  "../tgr240/meisai_ajax_search.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
        break;
    case "btnOutPDFAll":
    case "btnOutPDFSelect":
        <%'帳票出力ボタン押下時' %>
        $("#divReport").load
        (  "../tgr240/preview_ajax.asp"
          , xDataMap
          , function(text, status) {asPreview_CallBack(text, status);}
        );
        break;
    }
}

//明細部の企業セレクト変更時のCallBack処理
function asReDisplay_MeisaiSearch_CallBack(text, status) {
     <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'第一キー変更時の処理を実行' %>
            asReDisplay_MeisaiSearch("selHeaderKey")
            break;
        
        default :
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001%>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asPreview() {
    <%'明細Divをクリア・非表示' %>
    $("#divMeisai").html("");
    $("#divMeisai").hide();
    <%' 帳票Divをクリア・非表示 '%>
    $("#divReport").html("");
    $("#divReport").hide();
    <%'帳票設定 '%>
    $("#hidPage").val(csLoadCookie('hidPage'));
    $("#hidDate").val(csLoadCookie('hidDate'));
    $("#hidTime").val(csLoadCookie('hidTime'));

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に帳票を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asPreview")
        <%' Ajax実行 '%>
        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
        $("#divReport").load
            (  "../tgr240/preview_ajax.asp"
              , xDataMap
              , function(text, status) {asPreview_CallBack(text, status);}
            );
    };
    
    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch(null, xCallback);
}


<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
%>
function asPreview_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        try {
            var xResult = $.parseJSON(text);
            if (xResult.strMessage === "") {
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tgr240/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
            } else {
                <%' エラーメッセージ表示 '%>
                afShowMessage(xResult.strMessage);
                asToggleDivKensaku(false);
            }
        } catch (e) {
            afShowMessage("<%= MSG_ERR001%>");
            asToggleDivKensaku(false);
            if (window.console) {
                window.console.log(e);
            }
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        asToggleDivKensaku(false);
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容をメッセージ部に表示 '%>
        $("#divReport").html(text);
        $("#divReport").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
    }
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asKickZaikoTankaBatch
'*  機能概要    : 在庫単価計算共通バッチ実行(ajax)
'*  引数        : vExeKickDateTime : バッチ実行日時（null指定時、バッチを実行する）
'*              : vCallBack        : コールバック関数
'*  備考        : 無し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asKickZaikoTankaBatch(vExeKickDateTime, vCallBack) {
    var xRecursiveCallMilliSeconds = 3000;

    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["blnIsKick"] = vExeKickDateTime ? 0 : 1;
    xDataMap["strExeKickDateTime"] = vExeKickDateTime;
    asDebugShowMap(xDataMap, "asKickZaikoTankaBatch");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asKickZaikoTankaBatch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgr240/ajax_kick_zaikoTankaBatch.asp"
        ,data       : xDataMap
        ,success    : function(xResult, textStatus, xhr) { // 正常系処理
            switch (xResult.intResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' コールバック処理 '%>
                    vCallBack(xResult.strExeKickDateTime);
                    break;
                case <% cwStr(P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT) %>:
                    <%' 処理中の場合は再帰呼び出し '%>
                    setTimeout(function(){
                        asKickZaikoTankaBatch(xResult.strExeKickDateTime, vCallBack);
                    }, xRecursiveCallMilliSeconds);
                    break;
                default:
                    <%'エラーメッセージ表示'%>
                    afShowMessage(xResult.strResultMessage);
                    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
                    asToggleDivKensaku(false);
                    afAjaxWaitHide();
                    break;
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR001%>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をメッセージ部に表示 '%>
            $("#divReport").html(text);
            $("#divReport").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            if (window.console) {
                window.console.log(text);
            }
        }
    });
}

// -->
</script>
<%
End Sub
%>
