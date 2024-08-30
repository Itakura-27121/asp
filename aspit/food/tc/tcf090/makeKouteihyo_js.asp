<!-- makeKouteihyo_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : makeKouteihyo_js.asp
'*  機能概要    : 調理工程表作成画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 調理工程表作成画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) バグ修正 by 酒匂
'************************************************************************

'画像ポップアップ用の共通処理
Call csCreateJavascriptHtml_FunctionShowImage()

'TMF310（レシピマスタ）用のjavascript処理
Call asTMF310LayerCreateJavascriptHtml_AjaxRecipeCommon()

Call csSetCookie()
Call csGetCookie()
%>
<!--#INCLUDE FILE="../../tc/tcr120/pdf_js.asp"-->
<script type="text/javascript">
<!--

var apCreateParameterMain;
var apCreateParameterMenu;
var apCreateParameterShokuzai;
var apCreateParameterKoutei;
var apCreateParameterAllergen;
var apUploaderObj;
var apUploaderObjArray = [];
var apstrCommandButtonName = "";
var apstrGyotaiKouteihyoId;     <% '店舗の工程表削除時に、公開対象とする業態の工程表のID' %>

<%'編集フラグ'%>
var apblnModified = false;
var apblnNotKoukaiYet = false;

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
    apCreateParameterMain     = cfCreateParameterObj("frmMain");
    apCreateParameterMenu     = cfCreateParameterObj("frmMenu");
    apCreateParameterShokuzai = cfCreateParameterObj("frmShokuzai");
    apCreateParameterKoutei   = cfCreateParameterObj("frmKoutei");
    apCreateParameterAllergen = cfCreateParameterObj("frmAllergen");

    apUploaderObj = cfCreateUploaderObj({
        idPrefix       : "id_R02_010_0"
        ,procid         : PROCID
        ,workCreateDate : "<% cwStr(apstrWorkCreateDate) %>"
        ,limitSize      : <% cwStr(P_CON_IMAGE_MAXSIZE_MENU) %>
        ,mimeType       : "image/gif,image/jpeg,image/png"
        ,success        : asUploadMenu_success
    });
    apUploaderObj.loadFile($("#id_R02_010_0_FileId").val());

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
        case "imgCmdCreate":    <%'『作成完了』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'作成実行'%>
            asRunCommand(xName);
            break;
        case "imgCmdPreview":    <%'『プレビュー』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'プレビュー実行'%>
            asRunCommand(xName);
            break;
        case "imgCmdTemporary":    <%'『一時保存』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'一時保存実行'%>
            asRunCommand(xName);
            break;
        case "imgCmdDelete":    <%'『削除』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'削除実行'%>
            asDelete_Kouteihyo();
            break;
        case "imgRestart":    <%'『作成作業再開』（一時保存終了時） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'作成実行'%>
            asRestartCreate();
            break;
        case "imgSelectHikoukai":       <%'『非公開店舗を選択』（作成完了時） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'作成実行'%>
            asGotoKoukaiSettei();
            break;

        case "imgRecipeMaster":         <%' 『レシピマスタ』レイヤの表示 '%>
            <%'作成実行'%>
            asDisplayRecipeMasterLayer();
            break;

        case "imgKoukaiAll":            <%'『調理工程表の公開』（業態メニュー、半製品時） '%>
        case "imgKoukaiTenpo":          <%'『調理工程表の公開』（店舗ﾒﾆｭｰ時） '%>
        case "imgKoukaiGyotai":         <%'『店舗削除後の業態調理工程表の公開』 '%>
        <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'作成実行'%>
            asUpdateToKoukai(xName);
            break;

        case "imgAddKoutei":            <% '工程１行追加' %>
            asAddKouteiOneStep();
            break;
        case "imgDelKoutei":            <% '工程１行削除' %>
            asDelKouteiOneStep();
            break;

        case "imgShowUploadImage":      <% 'アップロード画像の表示' %>
            asShowUploadImage();
            break;
        case "imgDeleteUploadImage":    <% 'アップロード画像の削除' %>
            asDeleteUploadImage();
            break;

        case "imgFeedbackSafety":       <% '食の安心情報一括反映ボタン' %>
            asFeedbackSafetyFoodsInformation();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm("入力内容を初期表示時の内容に戻してよろしいですか？")) {
                asInitialize(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'タブ切り替えイベントのバインド'%>
    $(document).on("click", "td.cell_tabTitle", function() {
        var xstrId = $(this).attr("id");
        asChangeTab(xstrId);
    });
        
    <%
    '---------------------------------------------------'
    ' 編集フラグ設定                                    '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#frmMenu input, #frmMenu textarea, #frmKoutei input, #frmKoutei textarea, #frmAllergen input", function(){
        apblnModified = true;
    });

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
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        asResetTab();
    }else{
        <% '画像アップロードオブジェクト（工程タブ）の定義' %>
        if ($("#hidKouteiCount")[0]){
            var xlngKouteiCount = $("#hidKouteiCount").val() - 0;
            for (var xIdx = 0; xIdx < xlngKouteiCount; xIdx++){
                asDefineUploaderKoutei(xIdx);
                apUploaderObjArray[xIdx].loadFile($("#id_R09_010_" + xIdx + "_FileId").val());
            }    
        }

        <% 'レイヤ終了処理の置き換え' %>
        var xFuncOriginal = cfPreClosePopup;
        cfPreClosePopup = function(){
            xFuncOriginal();
            if ($("#divPreviewImageLayer").is(":hidden")){
                asRefreshShokuzaiTab();
            }
        }

        <% ' ページ終了時処理の置き換え ' %>
        cfConfirmForPageClosing = function() {
            if (apblnModified) {
                if (!confirm("作成途中のデータが存在します。\n調理工程表作成を終了してよろしいですか？")) {
                    return false;
                }
            }
            if (apblnNotKoukaiYet) {
                if (!confirm("公開設定が行われていません。\n調理工程表作成を終了してよろしいですか？")) {
                    return false;
                }
            }
            return true;
        };
    }
    <%'表示制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdTemporary]").show();
        $("img[name=imgCmdCreate]").show();
        if (<% cwStr(aplngCreateStatus) %> == <% cwStr(P_CON_CREATESTATUS_NON) %>){
            $("img[name=imgCmdDelete]").hide();
        }else{
            $("img[name=imgCmdDelete]").show();
        }
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

    }
}

<%'
'************************************************************************
'*  JS関数名    : asResetTab
'*  機能概要    : タブ単位のリセット処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asResetTab(){
    asHideMessage();
    switch (event.target.id){
        case "imgReset_<% cwStr(P_CON_TAB_NUMBER_MENU) %>":
            $("#id_R02_010_0_WorkFolderName").val("");
            $("#id_R02_010_0_WorkFileName").val("");
            $("#id_R02_010_0_FileId").val($("#id_R02_010_0_FileIdInit").val());
            var xstrImageFileId = $("#id_R02_010_0_FileIdInit").val();
            if (xstrImageFileId == ""){
                apUploaderObj.clearFile();
                $("#id_R02_010_0_divButtons").hide();
            }else{
                apUploaderObj.loadFile(xstrImageFileId);
                $("#id_R02_010_0_divButtons").show();
            }
            $("#frmMenu .validateMessage").text("");
            frmMenu.reset();
            break;
        case "imgReset_<% cwStr(P_CON_TAB_NUMBER_SHOKUZAI) %>":
            frmShokuzai.reset();
            break;
        case "imgReset_<% cwStr(P_CON_TAB_NUMBER_KOUTEI) %>":
            <%'工程の追加分の削除'%>
            var xlngInitial = $("#hidKouteiCountInitial").val() - 0;
            var xlngKouteiIndex = $("#hidKouteiIndex").val() - 0;
            for (var xIdx = xlngInitial; xIdx < xlngKouteiIndex; xIdx++){
                var xtrSelf      = $("#id_R09_TXT_" + xIdx).closest("tr");
                var xtrNext      = xtrSelf.next("tr");
                var xtrAfterNext = xtrNext.next("tr");
                xtrSelf.remove();
                xtrNext.remove();
                xtrAfterNext.remove();
                <% 'パラメタ紐付も消す' %>
                asDelParameterKouteiOneStep(xIdx);
            }
            <%'初期表示からあった工程の画像初期化'%>
            for(var xIdx = 0; xIdx < xlngInitial; xIdx++){
                <% '工程自体を復帰' %>
                var xtrSelf      = $("#id_R09_TXT_" + xIdx).closest("tr");
                var xtrNext      = xtrSelf.next("tr");
                var xtrAfterNext = xtrNext.next("tr");
                xtrSelf.show();
                xtrNext.show();
                xtrAfterNext.show();
                <% '削除（非表示）設定の解除' %>
                $("#id_R09_HID_" + xIdx).val("false");

                var xstrImageFileId = $("#id_R09_010_" + xIdx + "_FileIdInit").val();
                $("#id_R09_010_" + xIdx + "_FileId").val(xstrImageFileId);
                $("#id_R09_010_" + xIdx + "_WorkFolderName").val("");
                $("#id_R09_010_" + xIdx + "_WorkFileName").val("");
                if (xstrImageFileId == "") {
                    apUploaderObjArray[xIdx].clearFile();
                    $("#id_R09_010_" + xIdx + "_divButtons").hide();
                }else{
                    apUploaderObjArray[xIdx].loadFile(xstrImageFileId);
                    $("#id_R09_010_" + xIdx + "_divButtons").show();
                }
            }
            <%'描画工程数のリセット'%>
            $("#hidKouteiCount").val(xlngInitial);
            $("#hidKouteiIndex").val(xlngInitial);
            <%'メッセージとフォームのリセット'%>
            $("#frmKoutei .validateMessage").text("");
            frmKoutei.reset();
            break;
        case "imgReset_<% cwStr(P_CON_TAB_NUMBER_ALLERGEN) %>":
            $("#frmAllergen .validateMessage").text("");
            frmAllergen.reset();
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeTab
'*  機能概要    : タブ切り替え処理
'*  引数        : vstrId : 選択したタブ見出しのID
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asChangeTab(vstrId){
    <% '自タブ選択中はなにもしない' %>
    if ($("#" + vstrId).hasClass("cell_header")) {
        return true;
    }

    var xarrTabId = ["tab_Menu", "tab_Shokuzai", "tab_Koutei", "tab_Allergen"];
    var xarrDivId = ["div_Menu", "div_Shokuzai", "div_Koutei", "div_Allergen"];
    
    for (var xIdx = 0; xIdx < xarrTabId.length; xIdx++){

        <% '名前が無いタブは処理対象としない（食材、工程、アレルゲンは描画されていない場合あり）' %>
        if ($("#" + xarrTabId[xIdx])[0]){
            if (xarrTabId[xIdx] == vstrId){
                <% '選択したタブのハイライト、タブ表示' %>
                $("#" + xarrTabId[xIdx]).addClass("cell_header")
                                        .removeClass("cell_field")
                                        .addClass("cell_tabTitleSelected")
                                        .removeClass("cell_tabTitleUnSelected");
                $("#" + xarrDivId[xIdx]).show();
                <% '食材タブ選択時は、出来上がり数量を元にした使用数量・価格の計算を行う' %>
                if (vstrId == "tab_Shokuzai"){
                    asCaluclateShokuzaiSuryoKakaku();
                    afRePaintR06_ForDifference();
                }
                <% 'アレルゲンタブ選択時は、出来上がり数量を元にしたFDBカロリーの再計算を行う' %>
                if (vstrId == "tab_Allergen"){
                    asCaluclateAllergenCalory();
                }

            }else{
                <% '選択したタブ以外のハイライト除去、タブ非表示' %>
                $("#" + xarrTabId[xIdx]).addClass("cell_field")
                                        .removeClass("cell_header")
                                        .addClass("cell_tabTitleUnSelected")
                                        .removeClass("cell_tabTitleSelected");
                $("#" + xarrDivId[xIdx]).hide();
            }
        }
    }

}

<%
'************************************************************************
'*  JS関数名    : asRefreshShokuzaiTab
'*  機能概要    : 食材タブ内の表示更新（レイヤを閉じた際の処理）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asRefreshShokuzaiTab(){

    afAjaxWaitShow();
    $("#divMeisai").hide();
    var xDataMap = apCreateParameterMain.getDataMap();

    <%' Ajax実行（食材タブ内の再表示） '%>
    csAspitLoad({
        selector   : "#div_TabUniqueShokuzai"
        ,name       : "asRefreshShokuzaiTab"
        ,url        : "../tcf090/makeKouteihyoAjax_refreshShokuzaiTab.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            if (responseText != ""){ 
                <% 'メニュー情報の更新' %>
                asRefreshMenuInformation();
                <% '食材タブ内再表示、計算処理実施' %>
                asCaluclateShokuzaiSuryoKakaku();
                afRePaintR06_ForDifference();
                asRefreshAllergenTab_FDBInformation();
                $("#divMeisai").show();
            }else{
                asShowMessage("<% Response.Write MSG_ERR057 %>");

            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asRefreshMenuInformation
'*  機能概要    : 食材タブ再表示時の、メニュー情報の更新処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asRefreshMenuInformation(){

    <% 'レシピ区分の置き換え' %>
    $("#recipekubun").val($("#recipekubun_shokuzaitab").val());
    <% 'レシピ登録量の置き換え' %>
    $("#masteramount").val($("#masteramount_shokuzaitab").val());
    <% '原価値の置き換え' %>
    $("#id_header_genka").text($("#genka_shokuzaitab").val());
    if ($("#id_R03_018_0")[0]){
        $("#id_R03_018_0").val($("#R03_018_0_shokuzaitab").val());
        $("#id_R03_018_0_SPAN").text($("#id_R03_018_0").val());
        <% '彩色' %>
        if ($("#id_R03_018_0_SPAN_KOUKAI")[0]){
            if ($("#id_R03_018_0_SPAN").text() == $("#id_R03_018_0_SPAN_KOUKAI").text()){
                $("#id_R03_018_0_SPAN").parent("td").removeClass("cell_isDifferent");
            }else{
                $("#id_R03_018_0_SPAN").parent("td").addClass("cell_isDifferent");
            }
        }
    }
    if ($("#id_R03_019_0")[0]){
        $("#id_R03_019_0").val($("#R03_019_0_shokuzaitab").val());
        $("#id_R03_019_0_SPAN").text($("#id_R03_019_0").val());
        <% '彩色' %>
        if ($("#id_R03_019_0_SPAN_KOUKAI")[0]){
            if ($("#id_R03_019_0_SPAN").text() == $("#id_R03_019_0_SPAN_KOUKAI").text()){
                $("#id_R03_019_0_SPAN").parent("td").removeClass("cell_isDifferent");
            }else{
                $("#id_R03_019_0_SPAN").parent("td").addClass("cell_isDifferent");
            }
        }
    }
}

<%
'************************************************************************
    '*  JS関数名    : asRefreshAllergenTab_FDBInformation
'*  機能概要    : アレルゲンタブのFDB情報再表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asRefreshAllergenTab_FDBInformation(){
    if (!($("#id_AllergenType")[0]) && !($("#id_CalloryType")[0])){
        <% 'アレルゲン、カロリーともに描画なしの場合は処理終了' %>
        return true;
    }

    <%' パラメータ取得 '%>
    var xDataMap = apCreateParameterMain.getDataMap();

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asRefreshAllergenTab_FDBInformation"
        ,url        : "../tcf090/makeKouteihyoAjax_refreshAllergenTab.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode){
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    afReSetAllergenTabFDBValues(json);
                    break;
                default:
                    <% 'その他ステータスの場合、エラー扱いで終了' %>
                    asShowMessage(json.strResultMessage);
                    return false;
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
            return false;
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : afReSetAllergenTabFDBValues
'*  機能概要    : アレルゲンタブのFDB情報再表示
'*  引数        : vJson：アレルゲンタブのリフレッシュajax結果のjson
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
%>
function afReSetAllergenTabFDBValues(vJson){

    if ($("#id_AllergenType")[0]){
        <% 'アレルゲン表示有りの場合' %>
        var xlngLoopMax = $("#id_AllergenCount").val() - 0;
        <% 'ループは1から（アレルゲンの品目数は1から始まってる）' %>
        for (var xIdx = 1; xIdx <= xlngLoopMax; xIdx++){
            var xstrLabelName = $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_SPAN").text();
            var xAllergenValue = vJson[xstrLabelName];
            $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_FDB").val(xAllergenValue);
            switch (xAllergenValue){
                case "0":
                    $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_FDB_SPAN").text("未入力");
                    break;
                case "1":
                    $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_FDB_SPAN").text("含む");
                    break;
                case "2":
                    $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_FDB_SPAN").text("含まない");
                    break;
                case "*":
                    $("#id_" + $("#id_AllergenType").val() + "_" + xIdx + "_FDB_SPAN").text("後日登録");
                    break;
            }
        }
    }

    if ($("#id_CalloryType")[0]){
        <% 'ループする回数を取得' %>
        var xlngCalloryLoopMax = $("#id_CalloryCount").val() - 0;
        <% 'カロリー表示有りの場合' %>
        <% '栄養成分の数だけループする' %>
        for (var xIdx = 1; xIdx <= xlngCalloryLoopMax; xIdx++){
            var xstrLabelName = $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_HIDDEN").val();
            var xCalloryValue = cfCalculateHasuByDigit(vJson[xstrLabelName], 2, G_CON_HASU_SHORI_METHOD_ROUND);

            if (xCalloryValue < 0){
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_FDB").val("-1");
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_MASTER").val("-1");
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_FDB_SPAN").text("未入力あり");
            }else{
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_FDB").val(xCalloryValue);
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_MASTER").val(xCalloryValue);
                $("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_FDB_SPAN").text($("#id_" + $("#id_CalloryType").val() + "_" + xIdx + "_FDB").val() + "kcal");
            }
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asCaluclateShokuzaiSuryoKakaku
'*  機能概要    : 使用食材タブ内の数値（使用数量、金額）項目計算
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 半製品自体の「出来上がり数量」を乗数として考慮した計算
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asCaluclateShokuzaiSuryoKakaku(){
    var xMasterAmount = $("#masteramount").val() - 0;
    var xCreateAmount = $("#createamount").val() - 0;

    <% '半製品かどうか（計算の要否）をチェック' %>
    if ($("#menukubun").val() != <% cwStr(P_CON_MENU_KUBUN_HANSEIHIN) %>){
        <% '半製品でないなら、処理なしで終了' %>
        return true;
    }

    <% '半製品の場合、入力のR02_02cの値を取得する' %>
    if ($("#id_R02_02c_0")[0]) {
        var $xObj = $("#id_R02_02c_0");
        if ($xObj.val().trim() == ""){
            xCreateAmount = 1;
        }else{
            <% '数値の場合のみ、処理実施' %>
            if (afValidateIsNumeric2_jQueryObj($xObj)) {
                xCreateAmount = $xObj.val();
            }else{
                return true;
            }
        }
        var xlngLatestRowMax = $("#hid_R06_EdabanMax").val() - 0;
        for (var xIdx = 1; xIdx <= xlngLatestRowMax; xIdx++){
            if ($("#id_R06_040_" + xIdx)[0]){
                var xlngHasuKubun = $("#id_R06_040_" + xIdx + "_HASUKUBUN").val() - 0;
                var xlngHasuKeta  = $("#id_R06_040_" + xIdx + "_HASUKETA").val() - 0;
                var xValue = $("#id_R06_040_" + xIdx + "_MASTER").val() * xCreateAmount / xMasterAmount;
                $("#id_R06_040_" + xIdx).val(cfCalculateHasuByDigit(xValue, xlngHasuKeta, xlngHasuKubun));
                $("#id_R06_040_" + xIdx + "_DISPLAY").text(afFormatNumberComma($("#id_R06_040_" + xIdx).val(), $("#id_R06_040_" + xIdx + "_KUBUN").val(), $("#id_R06_040_" + xIdx + "_FORMATTYPE").val()));
            }
            if ($("#id_R06_062_" + xIdx)[0]){
                var xlngHasuKubun = $("#id_R06_062_" + xIdx + "_HASUKUBUN").val() - 0;
                var xlngHasuKeta  = $("#id_R06_062_" + xIdx + "_HASUKETA").val() - 0;
                var xValue = $("#id_R06_062_" + xIdx + "_MASTER").val() * xCreateAmount / xMasterAmount;
                $("#id_R06_062_" + xIdx).val(cfCalculateHasuByDigit(xValue, xlngHasuKeta, xlngHasuKubun));
                $("#id_R06_062_" + xIdx + "_DISPLAY").text(afFormatNumberComma($("#id_R06_062_" + xIdx).val(), $("#id_R06_062_" + xIdx + "_KUBUN").val(), $("#id_R06_062_" + xIdx + "_FORMATTYPE").val()));
            }
        }
    }
}


<%
'************************************************************************
'*  JS関数名    : afRePaintR06_ForDifference
'*  機能概要    : 最新情報と公開情報の差分を比較して彩色する（R06のみ）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 画面入力にて変更対象となる「数量（R06_040）、金額（R06_062）」のみ対象
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afRePaintR06_ForDifference(){
    var xlngLoppMaxLatest = $("#hid_R06_EdabanMax").val() - 0;
    var xlngLoppMaxKoukai = $("#hid_koukai_R06_EdabanMax").val() - 0;

    var xstrBaseId;
    var xblnTarget;

    <% '最新情報ベースで、同一データを探す' %>
    for (var xIdxLatest = 1; xIdxLatest <= xlngLoppMaxLatest; xIdxLatest++){
        xblnTarget = false;
        for (var xIdxKoukai = 1; xIdxKoukai <= xlngLoppMaxKoukai; xIdxKoukai++){
            if ($("#id_R06_010_" + xIdxLatest).val() == $("#koukai_id_R06_010_" + xIdxKoukai).val() && $("#id_R06_010_" + xIdxLatest).val() != ""){
                <% '食材IDの一致により比較対象ON' %>
                xblnTarget = true;
            }else{
                if ($("#id_R06_020_" + xIdxLatest).val() == $("#koukai_id_R06_020_" + xIdxKoukai).val() && $("#id_R06_020_" + xIdxLatest).val() != ""){
                    <% '食材名称の一致により比較対象ON' %>
                    xblnTarget = true;
                }
            }
            if (xblnTarget){
                <% '数量（R06_040）の比較' %>
                if ($("#id_R06_040_" + xIdxLatest)[0]){
                    if ($("#id_R06_040_" + xIdxLatest).val() == $("#koukai_id_R06_040_" + xIdxKoukai).val()){
                        $("#td_id_R06_040_" + xIdxLatest).removeClass("cell_isDifferent");
                    }else{
                        $("#td_id_R06_040_" + xIdxLatest).addClass("cell_isDifferent");
                    }
                }
                <% '価格（R06_062）の比較' %>
                if ($("#id_R06_062_" + xIdxLatest)[0]){
                    if ($("#id_R06_062_" + xIdxLatest).val() == $("#koukai_id_R06_062_" + xIdxKoukai).val()){
                        $("#td_id_R06_062_" + xIdxLatest).removeClass("cell_isDifferent");
                    }else{
                        $("#td_id_R06_062_" + xIdxLatest).addClass("cell_isDifferent");
                    }
                }
                <% '比較後は次の最新情報側データへ' %>
                break;
            }
        }
        <% '公開側に対象行があり、かつ比較対象レコードが公開側にない場合、差異有り設定' %>
        if (!xblnTarget){
            if ($("#koukai_id_R06_040_1")[0]){
                $("#td_id_R06_040_" + xIdxLatest).addClass("cell_isDifferent");
            }
            if ($("#koukai_id_R06_062_1")[0]){
                $("#td_id_R06_062_" + xIdxLatest).addClass("cell_isDifferent");
            }
        }
    }

    <% '公開情報はリペイント不要（レコードが増減するわけではないので、削除か否かの判定はjs側では行う必要がない）' %>
}


<%
'************************************************************************
'*  JS関数名    : asCaluclateAllergenCalory
'*  機能概要    : アレルゲンタブ内のFDBカロリー項目計算
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 半製品自体の「出来上がり数量」を乗数として考慮した計算
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asCaluclateAllergenCalory(){
    var xMasterAmount = $("#masteramount").val() - 0;
    var xCreateAmount = $("#createamount").val() - 0;

    <% '半製品かどうか（計算の要否）をチェック' %>
    if ($("#menukubun").val() != <% cwStr(P_CON_MENU_KUBUN_HANSEIHIN) %>){
        <% '半製品でないなら、処理なしで終了' %>
        return true;
    }
    if ($("#id_R11_N001_1_FDB")[0]) {
        <% '出来上がり数量（係数）を取得' %>
        if ($("#id_R02_02c_0")[0]) {
            var $xObj = $("#id_R02_02c_0");
            if ($xObj.val().trim() == ""){
                xCreateAmount = 1;
            }else{
                <% '数値の場合のみ、処理実施' %>
                if (afValidateIsNumeric2_jQueryObj($xObj)) {
                    xCreateAmount = $xObj.val();
                }else{
                    return true;
                }
            }
        }else{
            <% '項目が無い場合は、マスタ値をそのまま使用' %>
            xCreateAmount = xMasterAmount;
        }
        
        <% 'カロリー基本値を取得（DB取得値をそのまま使用）' %>
        var xCalloryValue = $("#id_R11_N001_1_FDB_MASTER").val() - 0;
        if (xCalloryValue < 0){
            <% 'カロリー未入力ありの設定' %>
            $("#id_R11_N001_1_FDB").val(-1);
            $("#id_R11_N001_1_FDB_SPAN").text("未入力あり");
            return true;
        }
        <% '計算（端数処理は、切捨て・小数点以下2桁まで保証とする）' %>
        var xlngHasuKubun = <% cwStr(G_CON_HASU_SHORI_METHOD_FLOOR) %>;
        var xlngHasuKeta  = 2;
        xCalloryValue = xCalloryValue * xCreateAmount / xMasterAmount;
        $("#id_R11_N001_1_FDB").val(cfCalculateHasuByDigit(xCalloryValue, xlngHasuKeta, xlngHasuKubun));
        $("#id_R11_N001_1_FDB_SPAN").text(afFormatNumberComma($("#id_R11_N001_1_FDB").val(), 0, 3) + "kcal");
    }

}


<%
'************************************************************************
'*  JS関数名    : afFormatNumberComma
'*  機能概要    : 数値のコンマ編集処理
'*  引数        : vSourceValue：変換対象数（文字列で受け取る）
'*              : vKubun      ：表示内容の区分
'*              : vFormatType ：表示内容の書式種別
'*  戻り値      : 変換した数値
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afFormatNumberComma(vSourceValue, vKubun, vFormatType){

    var xReturnValue = vSourceValue;
    switch (vKubun - 0){
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_LABEL) %>:
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_DB_MENU) %>:
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_DB_RECIPE) %>:
            break;
        default:
            return xReturnValue;
    }
    if (vFormatType - 0 != 3){
        return xReturnValue;
    }

    return cfChgNumToStr(xReturnValue);
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput_All
'*  機能概要    : 入力検索条件を検証する（コマンド実行時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_All(vSuccessful){
    
    <% 'テキストボックスの再チェック' %>
    if (!afValidateInput_Textbox_Command()){
        return false;
    }

    <% 'テキストエリアの再チェック' %>
    if (!afValidateInput_Textarea_Command()){
        return false;
    }

    if (apstrCommandButtonName == "imgCmdPreview"){
        if (vSuccessful) {
            vSuccessful();
        }
    }else{
        <% '他ユーザー更新チェック（※Ajax処理あり）' %>
        <%' 明細Div・コマンドボタンを非表示 '%>

        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
        <%' パラメータ取得 '%>
        var xDataMap = apCreateParameterMain.getDataMap();
        xDataMap.commandname = apstrCommandButtonName;

        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "afValidateInput_All"
            ,url        : "../tcf090/makeKouteihyoAjax_validate.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                $("#kouteihyoid").val(json.strKouteihyoId);
                switch (json.lngResultCode){
                    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                        <% '正常の場合、そのまま続行' %>
                        var xstrMessage;
                        switch (apstrCommandButtonName) {
                            case "imgCmdCreate" :
                                xstrMessage = "作成完了データとして更新してよろしいですか？";
                                break;
                            case "imgCmdTemporary" :
                                xstrMessage = "作成中データを一時保存してよろしいですか？";
                                break;
                        }
                        if (!confirm(xstrMessage)) {
                            afAjaxWaitHide();
                            return false;
                        }
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>:
                        <% '他ユーザー更新ありの場合、confirm' %>
                        if (!confirm("他のユーザーによる保存データが存在します。\n上書きしますか？")) {
                            <%' ajaxWait画面非表示化 '%>
                            afAjaxWaitHide();
                            return false;
                        }
                        break;
                    default:
                        <% 'その他ステータスの場合、エラー扱いで終了' %>
                        asShowMessage(json.strResultMessage);
                        <%' ajaxWait画面非表示化 '%>
                        afAjaxWaitHide();
                        return false;
                        break;
                }
                <%'検証ＯＫ'%>
                if (vSuccessful) {
                    <% '一旦Waitは解除（Save実行時また別Wait）' %>
                    afAjaxWaitHide();
                    vSuccessful();
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                <%' ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
                <%End If%>
                return false;
            }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                <% 'Wait画面の非表示化はココでは行わず個別のreturnと同時に行うこと（検証OKの場合の後続の保存処理中にWaitが解除される）' %>
            }
        });

    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_OnBlurTextbox
'*  機能概要    : テキストボックスのフォーカスロスト時呼び出し関数
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_OnBlurTextbox(){

    var $xObj = $("#" + event.target.id);
    if (!afValidateInput_Textbox($xObj)){
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Textbox_Command
'*  機能概要    : テキストボックスの入力値チェック入口（コマンド実行時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_Textbox_Command(){

    var xarrObj;
    xarrObj = $("input[name='name_inputitem_textbox']");
    for (var xIdx = 0; xIdx < xarrObj.length; xIdx++){
        var $xObj = $("#" + xarrObj[xIdx].id);
        if (!afValidateInput_Textbox($xObj)){
            afErrorFocus($xObj);
            alert("入力エラーがあります。確認してください。");
            return false;
        }
    }
    <% '調理工程の枝番入力・重複チェック' %>
    xarrObj = $("input[name='R09_TXT']");
    for (var xIdx = 0; xIdx < xarrObj.length; xIdx++){
        var $xObj = $("#" + xarrObj[xIdx].id);
        if ($xObj[0].id == "id_textbox_base"){
            <% 'idがclone前のものはチェック対象外' %>
            continue;
        }
        if (!cfValidateIsNumeric_jQueryObj($xObj)){
            afErrorFocus($xObj);
            return false;
        }
        if (!cfValidateIsHankaku_jQueryObj($xObj)){
            afErrorFocus($xObj);
            return false;
        }
        if (!cfValidateIsBlank_jQueryObj($xObj, "調理工程順")){
            afErrorFocus($xObj);
            return false;
        }
        for (var xIdxSub = xIdx + 1; xIdxSub < xarrObj.length; xIdxSub++){
            var $xObjSub = $("#" + xarrObj[xIdxSub].id);
            var xHiddenMain = $("#id_R09_HID_" + xIdx).val();
            var xHiddenSub  = $("#id_R09_HID_" + xIdxSub).val();
            if($xObj.val() == $xObjSub.val() && xHiddenMain == "false" && xHiddenSub == "false"){
                afErrorFocus($xObjSub);
                alert("調理工程順が重複しています。");
                return false;
            }
        }
    }

    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Textbox
'*  機能概要    : テキストボックスの入力値を検証する
'*  引数        : $rObj：チェック対象のjQueryオブジェクト
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_Textbox($rObj){

    var xlngCols  = $("#" + $rObj.attr("id") + "_Cols").val() - 0;
    var xlngRows  = $("#" + $rObj.attr("id") + "_Rows").val() - 0;
    var xlngKubun = $("#" + $rObj.attr("id") + "_Kubun").val() - 0;
    var $xobjErrMsg = $("#" + $rObj.attr("id") + "_ErrMsg");
    cfValidateSQL_jQueryObj($rObj);

    <% '入力チェック関数は共通を使用しない（alertを出さないため）' %>
    switch (xlngKubun){
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_FULL_PITCH) %>:
            <% '全角文字’%>
            if (!afValidateZenkakuLength_jQueryObj($rObj, xlngCols)) {
                $xobjErrMsg.text("全角" + (xlngCols / 2) + "文字以内で入力してください");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            break;
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_HALF_PITCH) %>:
            <% '半角文字’%>
            if (!afValidateIsHankaku_jQueryObj($rObj)) {
                $xobjErrMsg.text("半角" + xlngCols + "文字以内で入力してください");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            if (!afValidateHankakuLength_jQueryObj($rObj, xlngCols)) {
                $xobjErrMsg.text("半角" + xlngCols + "文字以内で入力してください");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            break;
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_NUMBER) %>:
            <% '数値（半角、小数点あり）’%>

            <% 'カンマは抜く' %>
            cfValidateComma_jQueryObj($rObj);

            if ($rObj.attr("id").substr(0, 8) == "id_R11_N"){
                if (!afValidateIsNumeric2_jQueryObj($rObj, 4, 2)) {
                    $xobjErrMsg.text("数値" + xlngCols + "桁以内で入力してください（整数4桁、小数2桁以内）");
                    return false;
                }else{
                    $xobjErrMsg.text("");
                }
            }else{
                if (!afValidateIsNumeric2_jQueryObj($rObj)) {
                    $xobjErrMsg.text("数値" + xlngCols + "桁以内で入力してください（小数点も入力可）");
                    return false;
                }else{
                    $xobjErrMsg.text("");
                }

            }
            if (!afValidateHankakuLength_jQueryObj($rObj, xlngCols)) {
                $xobjErrMsg.text("数値" + xlngCols + "桁以内で入力してください");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            break;
        case <% cwStr(P_CON_HYOJINAIYO_KUBUN_SPECIAL) %>:
            <% '数値（半角、小数点あり）’%>

            <% 'カンマは抜く' %>
            cfValidateComma_jQueryObj($rObj);

            var xlngMaxLength = $rObj.attr("maxlength");
            if (!afValidateIsNumeric2_jQueryObj($rObj)) {
                $xobjErrMsg.text("数値" + xlngMaxLength +"桁以内で入力してください（小数点も入力可）");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            if (!afValidateHankakuLength_jQueryObj($rObj, xlngMaxLength)) {
                $xobjErrMsg.text("数値" + xlngMaxLength + "桁以内で入力してください");
                return false;
            }else{
                $xobjErrMsg.text("");
            }
            break;
    }
    return true;

}

<%
'************************************************************************
'*  JS関数名    : afValidateZenkakuLength_jQueryObj
'*  機能概要    : cfValidateZenkakuLength_jQueryObjのalert無し版
'*  引数        : cfValidateZenkakuLength_jQueryObjと同様
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateZenkakuLength_jQueryObj($Obj,maxLength) {
    var xValue=$Obj.val();
    var cnt = 0;
    for(var i=0; i<xValue.length; i++){
        cnt += cfGetCharactorLength(xValue.charAt(i));
    }
    if (cnt > maxLength){
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateIsHankaku_jQueryObj
'*  機能概要    : cfValidateIsHankaku_jQueryObjのalert無し版
'*  引数        : cfValidateIsHankaku_jQueryObjと同様
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateIsHankaku_jQueryObj($Obj) {
    var xValue = $Obj.val();
    var i;
    for(i=0; i<xValue.length; i++) {
        if (cfGetCharactorLength(xValue.charAt(i)) > 1) {
            return false;
        }
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateHankakuLength_jQueryObj
'*  機能概要    : cfValidateHankakuLength_jQueryObjのalert無し版
'*  引数        : cfValidateHankakuLength_jQueryObjと同様
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateHankakuLength_jQueryObj($Obj,maxLength) {
    if (!afValidateIsHankaku_jQueryObj($Obj)) {
        return false;
    }
    if ($Obj.val().length > maxLength) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateIsNumeric2_jQueryObj
'*  機能概要    : cfValidateIsNumeric2_jQueryObjのalert無し版
'*  引数        : cfValidateIsNumeric2_jQueryObjと同様
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateIsNumeric2_jQueryObj($Obj,xNumSeisu,xNumShosu) {
    var xValue=$Obj.val();
    var xFugou="";
    var xDotChk=0;
    var xSeisu=0;
    var xSyosu=0;
    while(xValue.search("[ 　]")!=-1){
        xValue=xValue.replace(" ", "").replace("　", "");
    }
    if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
        xFugou = xValue.charAt(0);
        xValue = xValue.slice(1,99);
    }
    i=0;
    while (xValue.charAt(i)=="0"){
        xValue = xValue.slice(1,99)
    }
    if (xValue=="" && $Obj.val()!=""){
        xValue = "0";
    }
    if (xValue == ".") {
        return false;
    }
    if (xValue.charAt(0)=="."){
        xValue = "0" + xValue;
    }
    if (xValue.charAt(xValue.length)=="."){
        xValue = xValue.slice(1,eval(xValue.length) - 1);
    }
	
    for (i=0; i<xValue.length; i++){
        if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
            return false;
        }
        if (xValue.charAt(i)=="."){
            xDotChk = xDotChk + 1;
        }
        if (xDotChk==2){
            return false;
        }
    }
    if (xFugou=="-"){
        $Obj.val(xFugou + xValue);
    }else{
        $Obj.val(xValue);
    }
	
    xSeisu = Math.floor(xValue)
    if (("" + xSeisu).length>xNumSeisu){
        return false;
    }
    xSyosu = eval(xValue.length) - eval(("" + xSeisu).length) - 1
    if (xSyosu>xNumShosu){
        if (xNumShosu==0){
        }else{
        }
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_OnBlurTextarea
'*  機能概要    : テキストエリアのフォーカスロスト時呼び出し関数
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_OnBlurTextarea(){
    var $xObj = $("#" + event.target.id);
    if (!afValidateInput_Textarea($xObj)){
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Textarea_Command
'*  機能概要    : テキストエリアの入力値チェック入口（コマンド実行時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_Textarea_Command(){
    var xarrObj = $("textarea[name='name_inputitem_textarea']");
    for (var xIdx = 0; xIdx < xarrObj.length; xIdx++){
        <% 'jQueryオブジェクトに入れ替え' %>
        var $xObj = $("#" + xarrObj[xIdx].id);
        if (!afValidateInput_Textarea($xObj)){
            afErrorFocus($xObj);
            alert("入力エラーがあります。確認してください。");
            return false;
        }
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Textarea
'*  機能概要    : テキストエリアの入力値を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : テキストエリアは「範囲内に収まる文字か」のチェックとなる
'*              : 入力の文字数を列バイト数（Cols）のサイズおよび「改行コード」で切って、
'*              : 最終的な行数が「許容行数（Rows）」内に収まるかを確認する
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_Textarea($xObj){
    var xlngCols  = $("#" + $xObj.attr("id") + "_Cols").val() - 0;
    var xlngRows  = $("#" + $xObj.attr("id") + "_Rows").val() - 0;
    var xlngKubun = $("#" + $xObj.attr("id") + "_Kubun").val() - 0;
    var $xobjErrMsg = $("#" + $xObj.attr("id") + "_ErrMsg");
    
    cfValidateSQL_jQueryObj($xObj);
    
    <% 'テキストの行数を取得' %>
    var xTotalRowCount = afGetRowCountOfText($xObj.val(), xlngCols);
    <% '最終的な行数と入力可能行数を比較' %>
    if (xTotalRowCount > xlngRows){
        $xobjErrMsg.text("入力した内容が、レイアウトに表示可能なサイズを超えています。入力時注意事項を確認の上で入力してください。");
        return false;
    } else {
        $xobjErrMsg.text("");
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afGetRowCountOfText
'*  機能概要    : テキストの行数を取得する
'*  引数        : vstrContents   : テキストエリアの内容
'*              : vLineMaxLength : 1行の最大Byte数
'*  戻り値      : テキストの行数
'*  備考        : テキスト末尾に改行だけの行がある場合カウントに含めない
'*  更新履歴    : Rev 16.12.16 新規作成 by 吉村
'************************************************************************
%>
function afGetRowCountOfText(vstrContents, vLineMaxLength) {
    <% '改行コードを\nに統一＆テキスト末尾の改行を除去' %>
    var xstrText = vstrContents.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n+$/g, "");
    <% '行毎に分割' %>
    var xarrLines = xstrText.split("\n");
    
    var xTotalRowCount = 0;
    for (var xIdx = 0; xIdx < xarrLines.length; xIdx++) {
        <% '行毎の文字列長をカウント' %>
        var xLineString = xarrLines[xIdx];
        var xLineCharLength = 0;
        for (var xIdxChar = 0; xIdxChar < xLineString.length; xIdxChar++) {
            xLineCharLength += cfGetCharactorLength(xLineString.charAt(xIdxChar));
        }
        <% '実行数を算出（最低１）' %>
        var xLineRowCount = Math.ceil(xLineCharLength / vLineMaxLength);
        xLineRowCount = (xLineRowCount > 0) ? xLineRowCount : 1;
        <% '総行数をカウント' %>
        xTotalRowCount += xLineRowCount;
    }
    return xTotalRowCount;
}


<%'
'************************************************************************
'*  JS関数名    : afErrorFocus
'*  機能概要    : コマンドボタン押下でのエラー発生時、Focus処理
'*  引数        : $vObj（エラーチェックにかかったオブジェクト）
'*  備考        : タブの切替→スクロール→フォーカス　の順に行う
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function afErrorFocus($vObj){

    <% 'タブ移動' %>
    var xstrIdType = $vObj.attr("id").substr(0, 6);
    switch (xstrIdType){
        case "id_R01":
        case "id_R02":
        case "id_R03":
        case "id_R04":
            $("#tab_Menu").click();
            break;
        case "id_R08":
        case "id_R09":
        case "id_R10":
            $("#tab_Koutei").click();
            break;
        case "id_R11":
            $("#tab_Allergen").click();
            break;
        default:
            $("#tab_Menu").click();
            break;
    }

    <% 'スクロール、フォーカス' %>
    $vObj.scrollTop();
    $vObj.focus();
}

<%'
'************************************************************************
'*  JS関数名    : asRestartCreate
'*  機能概要    : 作成作業再開(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asRestartCreate(){

    frmRestartTCF090.kouteihyoid.value = $("#kouteihyoid").val() ;
    frmRestartTCF090.layoutcode.value = $("#layoutcode").val() ;
    frmRestartTCF090.kigyocode.value = $("#kigyocode").val() ;
    frmRestartTCF090.gyotaicode.value = $("#gyotaicode").val() ;
    frmRestartTCF090.tenpocode.value = $("#tenpocode").val() ;
    frmRestartTCF090.menukubun.value = $("#menukubun").val() ;
    frmRestartTCF090.menucode.value = $("#menucode").val() ;
    frmRestartTCF090.newoldkubun.value = $("#newoldkubun").val() ;
    frmRestartTCF090.recipekubun.value = $("#recipekubun").val() ;
    frmRestartTCF090.submenukubun.value = $("#submenukubun").val() ;
    frmRestartTCF090.zeihyojiKubun.value = $("#zeihyojiKubun").val() ;
    frmRestartTCF090.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asGotoKoukaiSettei
'*  機能概要    : 公開設定画面遷移
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asGotoKoukaiSettei(){
    frmGotoTCF110.kouteihyoid.value = $("#kouteihyoid").val() ;
    frmGotoTCF110.lngChouriKouteiKubun.value = $("#basekouteikubun").val() ;
    frmGotoTCF110.gyotaicode.value = $("#gyotaicode").val() ;
    frmGotoTCF110.gyotainame.value = $("#gyotainame").val() ;
    frmGotoTCF110.newoldkubun.value = $("#newoldkubun").val() ;
    frmGotoTCF110.menucode.value = $("#menucode").val() ;
    frmGotoTCF110.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asRunCommand
'*  機能概要    : コマンド部実処理
'*  引数        : vstrSourceButtonName：実行コマンドボタン名
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asRunCommand(vstrSourceButtonName) {
    <% 'Validate側でも名前が使えるよう、退避' %>
    apstrCommandButtonName = vstrSourceButtonName;
    afValidateInput_All(function(){
        <%' MEMO：実行可否のconfirmはafValidateInput_All側で実施 '%>

        <%' 明細Div・コマンドボタンを非表示 '%>
        if (vstrSourceButtonName != "imgCmdPreview"){
            $("img[name=imgCmdCreate]").hide();
            $("img[name=imgCmdTemporary]").hide();
            $("img[name=imgCmdPreview]").hide();
            $("img[name=imgCmdDelete]").hide();
        }

        $("#divMeisai").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
        <% '使用食材タブはレシピマスタレイヤでの変更により数が変わってる可能性があるので、パラメタ再定義' %>
        apCreateParameterShokuzai = cfCreateParameterObj("frmShokuzai");
        <%' パラメータ取得 '%>
        var xDataMap = $.extend(apCreateParameterMain.getDataMap()
                              , apCreateParameterMenu.getDataMap()
                              , apCreateParameterShokuzai.getDataMap()
                              , apCreateParameterKoutei.getDataMap()
                              , apCreateParameterAllergen.getDataMap()
                       );
        xDataMap.commandname = vstrSourceButtonName;

        asDebugShowMap(xDataMap, "asRunCommand");

        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asRunCommand"
            ,url        : "../tcf090/makeKouteihyoAjax_save.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                $("#kouteihyoid").val(json.strKouteihyoId);
                switch (json.lngResultCode){
                    case <% cwStr(P_CON_RESULT_CODE_SAVE_STANDARD_OK) %>:
                        apblnModified = false;
                        apblnNotKoukaiYet = true;
                        asShowMessage(json.strResultMessage);
                        if ($("#tenpocode").val() - 0 == 0){
                            $("#divFinishGyotaiHanseihin").show();
                        }else{
                            $("#divFinishTenpo").show();
                        }
                        break;
                    case <% cwStr(P_CON_RESULT_CODE_SAVE_TEMPORARY_OK) %>:
                        apblnModified = false;
                        asShowMessage(json.strResultMessage);
                        $("#divFinishTemporary").show();
                        break;
                    case <% cwStr(P_CON_RESULT_CODE_SAVE_PREVIEW_OK) %>:
                        $("#divMeisai").show();
                        asSetFileIds(json);
                        asTCR120_Preview({procid : PROCID, strWorkCreateDate : json.strWorkCreateDate, lngZeiHyojiKbn : $("#zeihyojiKubun").val()});
                        break;
                    default:
                        asShowMessage(json.strResultMessage);
                        switch (vstrSourceButtonName) {
                            case "imgCmdPreview" :
                                $("#divMeisai").show();
                                break;
                        }
                        break;
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                apblnModified = false;
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                <%End If%>
                $("#divFinishGyotaiHanseihin").hide();
                $("#divFinishTenpo").hide();
                $("#divFinishTemporary").hide();
            }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
            }
        });
    });
}


<%'
'************************************************************************
'*  JS関数名    : asSetFileIds
'*  機能概要    : ajax処理で取得したファイルID（jsonで戻り）をセットする
'*  引数        : vJson：json戻り値
'*  備考        : プレビュー実施でファイル登録済み（同時にWORKのファイルも移動済み）なので、
'*                以後はファイルIDを使用するために、ファイルIDを設定する処理
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asSetFileIds(vJson){
    if ($("#id_R02_010_0_FileId")[0]) {
        $("#id_R02_010_0_FileId").val(vJson.R02_010);
    }
    var vObj = vJson.R09_010 ;
    var xlngKouteiCount = $("#hidKouteiCount").val() - 0;
    for (var xIdx = 0; xIdx < xlngKouteiCount; xIdx++){
        if ($("#id_R09_010_" + xIdx + "_FileId")[0] && $("#id_R09_HID_" + xIdx).val() == "false"){
            $("#id_R09_010_" + xIdx + "_FileId").val(vJson["R09_010_" + xIdx]);
            <% 'WORKのフォルダ、WORKファイルは使わなくなるので削除' %>
            $("#id_R09_010_" + xIdx + "_WorkFolderName").val("");
            $("#id_R09_010_" + xIdx + "_WorkFileName").val("");
        }
    }    
}


<%'
'************************************************************************
'*  JS関数名    : asUpdateToKoukai
'*  機能概要    : 対象の公開（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asUpdateToKoukai(vstrCommandName){

    if (!confirm("作成した調理工程表を公開してよろしいですか？")){
        return false;
    }

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#divFinishGyotaiHanseihin").hide();
    $("#divFinishTenpo").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    var xDataMap = apCreateParameterMain.getDataMap();

    <% '店舗削除後の業態公開の場合は、対象調理工程表IDを修正、店舗名セット' %>
    if (vstrCommandName == "imgKoukaiGyotai"){
        xDataMap.kouteihyoid = apstrGyotaiKouteihyoId;
        xDataMap.tenponame   = afAjaxSearch_EscapeSJIS($("#tenponame").val());
    }
    <% 'コマンドボタン名を取得' %>
    xDataMap.commandname = vstrCommandName;

    asDebugShowMap(xDataMap, "asUpdateToKoukai");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asUpdateToKoukai"
        ,url        : "../tcf090/makeKouteihyoAjax_koukai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(P_CON_RESULT_CODE_KOUKAI_OK) %>){
                asShowMessage("");
                $("#divFinishKoukai").show();
                apstrKoukaiLogShoriId = json.strShoriId;
                asWatchingExe(json.strShoriId);
            }else{
                asShowMessage(json.strResultMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            $("#divFinishGyotaiHanseihin").hide();
            $("#divFinishTenpo").hide();
            $("#divFinishTemporary").hide();
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            apblnNotKoukaiYet = false;
            <%' 削除終了時メッセージdiv非表示 '%>
            $("#divFinishDelete").hide();
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asWatchingExe
'*  機能概要    : 公開ログDB更新監視
'*  引数        : vstrShoriId : L_調理工程表公開処理ログの処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asWatchingExe(vstrShoriId){

    <%' DataMap設定 '%>
    var xDataMap = {
        strLogName  : $("#strLogName").val() 
        ,strShoriId : vstrShoriId
    }

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asUpdateToKoukai"
        ,url        : "../tcf090/makeKouteihyoAjax_watching.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode < <% cwStr(P_CON_SHORISTATUS_OK) %>){
                <%'ステータスが「正常（100）」を超えない場合は処理無しで継続'%>
                window.setTimeout(function(){asWatchingExe(vstrShoriId)}, 5000);
            }else{
                <% 'WAITメッセージ非表示' %>
                $("#divFinishKoukai").hide();

                <%'ステータスが「正常（100）」を超える場合、タイマーをとめてメッセージ表示'%>
                switch(json.lngResultCode - 0) {
                    case <% cwStr(P_CON_SHORISTATUS_OK) %>:
                        <% '正常終了' %>
                        asShowMessage(json.strResultMessage);
                        break;
                    case <% cwStr(P_CON_SHORISTATUS_KOBETSU_TENPO_NG) %>:
                        <% '一部店舗エラー' %>
                        asShowMessage(json.strResultMessage + "<br />" + json.strErrorTenpoInfo);
                        break;
                    case <% cwStr(SQL_NG_TIMEOUT) %>:
                    case <% cwStr(SQL_NG_DEADLOCK) %>:
                        <%'デッドロック、タイムアウトはリトライ'%>
                        csConsoleLog(json.lngResultCode +"：" + json.strErrorTenpoInfo);
                        window.setTimeout(function(){asWatchingExe(vstrShoriId)}, 5000);
                        break;
                    default:
                        <% 'その他エラー' %>
                        asShowMessage(json.strResultMessage);
                        break;
                }
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divFinishKoukai").hide();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asDisplayRecipeMasterLayer
'*  機能概要    : レシピマスタレイヤ呼び出しの共通処理Call
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asDisplayRecipeMasterLayer(){
    var xRecipeSetteiTani;
    var xMenuSiyoFlg;
    if ($("#menukubun").val() - 0 == <% cwStr(P_CON_MENU_KUBUN_MENU) %>) {
        if ($("#tenpocode").val() - 0 == 0) {
            xMenuSiyoFlg = "0";
        }else{
            xMenuSiyoFlg = "1";
        }
    }else{
        xMenuSiyoFlg = "";
    }

    var xParameter = {
         MenuCd                   : "<% cwStr(apstrBaseMenuCode) %>"
        ,RecipeSetteiTani         : $("#recipekubun").val()
        ,MenuSiyoFlg              : xMenuSiyoFlg
        ,Phase                    : 4           <% 'メニュー明細画面（単一）' %>
        ,LogName                  : $("#strLogName").val()
        ,SyoriTime                : "<% cwStr(cfSetDatetime()) %>"
        ,SelKigyoCd               : "<% cwStr(aplngBaseKigyoCode) %>"
        ,SelGyotaiCd              : "<% cwStr(aplngBaseGyotaiCode) %>"
        ,SelTenpo                 : "<% cwStr(aplngTenpoIdx) %>"         <% '店舗表示順を渡す' %>
        ,MenuPhase                : <% cwStr(aplngBaseMenuKubun) %>
        ,HanseihinRecipeTani      : 0
        ,Kitenbi                  : "<% cwStr(apstrRecipeBaseDate) %>"
        ,GetsudoTo                : "<% cwStr(apstrGatsudo) %>"
        ,Taisyobi                 : "<% cwStr(apstrRecipeBaseDate) %>"
        ,GyotaiTenpoTransitionFlg : 0
        ,MenuMeisai_DisplayCount  : 10
        ,DebugMode                : "<% cwStr(agblnDebugMode) %>"
        ,ZeiHyojiKbn              : $("#zeihyojiKubun").val()
    }
    asTMF310LayerMeisaiRecipeSearch_PreProcess(xParameter);

}


<%'
'************************************************************************
'*  JS関数名    : asAddKouteiOneStep
'*  機能概要    : 調理工程の１ステップ追加
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asAddKouteiOneStep(){

    <% '画像、工程テキストの使用有無設定' %>
    var xblnUseKoumokuR0901 = ($("#hid_id_R09_01_USE").val() == "True");
    var xblnUseKoumokuR0902 = ($("#hid_id_R09_02_USE").val() == "True");

    <% '次のIDX値取得' %>
    var xlngNextIdx = $("#hidKouteiIndex").val() ;
    <% '次の総数取得' %>
    var xlngNextCnt = $("#hidKouteiCount").val() ;

    <% '追加要否確認' %>
    if (xlngNextCnt - 0 >= <% cwStr(P_CON_KOUTEI_COUNT_MAX) %> - 0) {
        alert("これ以上追加できません。\n設定可能な工程数は<% cwStr(P_CON_KOUTEI_COUNT_MAX) %>工程までです。");
        return true;
    }

    var xstrTextIdBase   = "<% cwStr(afNamingByNaiyoId("R09_TXT", 99999)) %>";
    var xstrImageIdBase  = "<% cwStr(afNamingByNaiyoId("R09_010", 99999)) %>";
    var xstrKouteiIdBase = "<% cwStr(afNamingByNaiyoId("R09_020", 99999)) %>";
    var xstrHiddenIdBase = "<% cwStr(afNamingByNaiyoId("R09_HID", 99999)) %>";

    var xstrTextIdNew   = xstrTextIdBase.replace(/99999/g, xlngNextIdx);
    var xstrImageIdNew  = xstrImageIdBase.replace(/99999/g, xlngNextIdx);
    var xstrKouteiIdNew = xstrKouteiIdBase.replace(/99999/g, xlngNextIdx);
    var xstrHiddenIdNew = xstrHiddenIdBase.replace(/99999/g, xlngNextIdx);

    <% 'コピー元からクローンオブジェクト作成' %>
    var $xClone = $("#tbody_KouteiOneStepBase tr").clone();

    <% '画像に準拠した項目' %>
    if (xblnUseKoumokuR0901) {
        $xClone.find("span.span_TitleImage").attr("id","span_TitleImage_" + xlngNextIdx);
        <% '画像取込オブジェクト用（このdivにUploaderを再定義）' %>
        $xClone.find("div.imgUploaderArea").attr("id","imgUploaderArea_" + xlngNextIdx);
        <% 'クローンオブジェクトのIDを変える（ID名からの変換分）画像取込オブジェクト付随の項目' %>
        $xClone.find("#" + xstrImageIdBase + "_WorkFolderName").attr("id", xstrImageIdNew + "_WorkFolderName");
        $xClone.find("#" + xstrImageIdBase + "_WorkFileName"  ).attr("id", xstrImageIdNew + "_WorkFileName");
        $xClone.find("#" + xstrImageIdBase + "_FileId"        ).attr("id", xstrImageIdNew + "_FileId");
        $xClone.find("#" + xstrImageIdBase + "_FileIdInit"    ).attr("id", xstrImageIdNew + "_FileIdInit");
        $xClone.find("#" + xstrImageIdBase + "_divButtons"       ).attr("id", xstrImageIdNew + "_divButtons");
        $xClone.find("#" + xstrImageIdBase + "_ShowUploadImage"  ).attr("id", xstrImageIdNew + "_ShowUploadImage");
        $xClone.find("#" + xstrImageIdBase + "_DeleteUploadImage").attr("id", xstrImageIdNew + "_DeleteUploadImage");
    }

    <% 'テキストに準拠した項目' %>
    if (xblnUseKoumokuR0902) {
        <% 'クローンオブジェクトのIDを変える（ID名からの変換分）テキストエリアのhidden用' %>
        $xClone.find("#" + xstrKouteiIdBase + "_Cols" ).attr("id", xstrKouteiIdNew + "_Cols");
        $xClone.find("#" + xstrKouteiIdBase + "_Rows" ).attr("id", xstrKouteiIdNew + "_Rows");
        $xClone.find("#" + xstrKouteiIdBase + "_Kubun").attr("id", xstrKouteiIdNew + "_Kubun");
    }
    
    <% '画像、テキストの使用有無に関係ない項目' %>
    $xClone.find("img.imgDelKoutei").attr("id","imgDelKoutei_" + xlngNextIdx);
    $xClone.find("input." + xstrTextIdBase).attr("id",xstrTextIdNew);
    $xClone.find("input." + xstrHiddenIdBase).attr("id",xstrHiddenIdNew);
    $xClone.find("textarea." + xstrKouteiIdBase).attr("id",xstrKouteiIdNew);
    $xClone.find("span.span_TitleKoutei").attr("id","span_TitleKoutei_" + xlngNextIdx);
    $xClone.find("span." + xstrKouteiIdBase + "_ErrMsg").attr("id", xstrKouteiIdNew + "_ErrMsg");
    
    <% '表示テーブルへクローン情報を差し込み' %>
    $xClone.appendTo("#tbody_KouteiOneStepEntity");
    var xstrTextIdPre = xstrTextIdBase.replace(/99999/g, xlngNextIdx - 1);
    <% 'textbox（初期値は最大の枝番＋１）' %>

    $("#" + xstrTextIdNew).val($("#" + xstrTextIdPre).val() - 0 + 1);

    <% 'パラメタ追加' %>
    asAddParameterKouteiOneStep(xlngNextIdx);

    <% '総数書き換え' %>
    $("#hidKouteiCount").val(xlngNextCnt - 0 + 1);
    $("#hidKouteiIndex").val(xlngNextIdx - 0 + 1);

    <% '画像アップローダーの呼び出し' %>
    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idindex               : xlngNextIdx
    }
    if (xblnUseKoumokuR0901) {
        $("#imgUploaderArea_" + xlngNextIdx).html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#imgUploaderArea_" + xlngNextIdx
            ,name       : "asAddKouteiOneStep"
            ,url        : "../tcf090/makeKouteihyoAjax_loadImageUploader.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                $("#imgUploaderArea_" + xlngNextIdx).html(responseText);

                <% '画像アップロードオブジェクトの定義' %>
                <% 'MEMO:アップロードオブジェクトは、画像表示エリア作成後に定義する' %>
                asDefineUploaderKoutei(xlngNextIdx - 0);

            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write MSG_ERR057 %>");
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#imgUploaderArea_" + xlngNextIdx).html(jqXHR.responseText);
                <%End If%>
                }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
            }
        });
    }
}


<%'
'************************************************************************
'*  JS関数名    : asAddParameterKouteiOneStep
'*  機能概要    : パラメタ追加
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asAddParameterKouteiOneStep(vlngNextIdx){

    <% '画像、工程テキストの使用有無設定' %>
    var xblnUseKoumokuR0901 = ($("#hid_id_R09_01_USE").val() == "True");
    var xblnUseKoumokuR0902 = ($("#hid_id_R09_02_USE").val() == "True");

    apCreateParameterKoutei.addFormDefById("id_R09_TXT_" + vlngNextIdx);
    apCreateParameterKoutei.addFormDefById("id_R09_HID_" + vlngNextIdx);

    if (xblnUseKoumokuR0901) {
        apCreateParameterKoutei.addFormDefById("id_R09_010_" + vlngNextIdx + "_WorkFolderName");
        apCreateParameterKoutei.addFormDefById("id_R09_010_" + vlngNextIdx + "_WorkFileName");
        apCreateParameterKoutei.addFormDefById("id_R09_010_" + vlngNextIdx + "_FileId");
        apCreateParameterKoutei.addFormDefById("id_R09_010_" + vlngNextIdx + "_FileIdInit");
    } 

    if (xblnUseKoumokuR0902) {
        apCreateParameterKoutei.addFormDefById("id_R09_020_" + vlngNextIdx);
        apCreateParameterKoutei.addFormDefById("id_R09_020_" + vlngNextIdx + "_Cols");
        apCreateParameterKoutei.addFormDefById("id_R09_020_" + vlngNextIdx + "_Rows");
        apCreateParameterKoutei.addFormDefById("id_R09_020_" + vlngNextIdx + "_Kubun");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDelKouteiOneStep
'*  機能概要    : 調理工程の１ステップ削除
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asDelKouteiOneStep(){

    <% '画像、工程テキストの使用有無設定' %>
    var xblnUseKoumokuR0901 = ($("#hid_id_R09_01_USE").val() == "True");
    var xblnUseKoumokuR0902 = ($("#hid_id_R09_02_USE").val() == "True");

    <% '総数取得（hidKouteiIndexは触らない）' %>
    var xlngNowCount = $("#hidKouteiCount").val() - 0;
    if (xlngNowCount <= 1){
        alert("これ以上削除できません。");
        return true;
    }

    if (!confirm("工程を削除してよろしいですか？")){
        return false;
    }

    var xstrSourceButtonId = event.target.id;
    var xlngLastPosition   = xstrSourceButtonId.lastIndexOf("_");
    var xlngTargetId       = xstrSourceButtonId.slice(xlngLastPosition - 0 + 1);

    <% '行を消す（非表示、２～３行セット）' %>
    var xtrSelf      = $("#" + xstrSourceButtonId).closest("tr");
    var xtrNext      = xtrSelf.next("tr");
    xtrSelf.hide();
    xtrNext.hide();
    <% '3行は、帳票項目とも使用するときのみ' %>
    if (xblnUseKoumokuR0901 && xblnUseKoumokuR0902) {
        var xtrAfterNext = xtrNext.next("tr");
        xtrAfterNext.hide();
    }


    <% '削除（非表示）設定' %>
    $("#id_R09_HID_" + xlngTargetId).val("true");

    <% '総数を１減らす(hidKouteiIndexは減らさない）' %>
    $("#hidKouteiCount").val(xlngNowCount - 1);

}

<%'
'************************************************************************
'*  JS関数名    : asDelParameterKouteiOneStep
'*  機能概要    : パラメタ削除
'*  引数        : vlngTargetIdx：削除対象のIdx値
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asDelParameterKouteiOneStep(vlngTargetIdx){
    apCreateParameterKoutei.removeFormDef("id_R09_TXT_" + vlngTargetIdx);
    apCreateParameterKoutei.removeFormDef("id_R09_HID_" + vlngTargetIdx);

    apCreateParameterKoutei.removeFormDef("id_R09_010_" + vlngTargetIdx + "_WorkFolderName");
    apCreateParameterKoutei.removeFormDef("id_R09_010_" + vlngTargetIdx + "_WorkFileName");
    apCreateParameterKoutei.removeFormDef("id_R09_010_" + vlngTargetIdx + "_FileId");
    apCreateParameterKoutei.removeFormDef("id_R09_010_" + vlngTargetIdx + "_FileIdInit");

    apCreateParameterKoutei.removeFormDef("id_R09_020_" + vlngTargetIdx);
    apCreateParameterKoutei.removeFormDef("id_R09_020_" + vlngTargetIdx + "_Cols");
    apCreateParameterKoutei.removeFormDef("id_R09_020_" + vlngTargetIdx + "_Rows");
    apCreateParameterKoutei.removeFormDef("id_R09_020_" + vlngTargetIdx + "_Kubun");
}


<%'
'************************************************************************
'*  JS関数名    : asDelete_Kouteihyo
'*  機能概要    : 調理工程表の削除
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asDelete_Kouteihyo() {

    <% '作成ステータスによるメッセージ判定' %>
    var xstrMessage = "";
    switch ($("#createstatus").val() - 0){
        case <% cwStr(P_CON_CREATESTATUS_NON) %>:
        case <% cwStr(P_CON_CREATESTATUS_CREATED) %>:
            xstrMessage = "調理工程表を削除してよろしいですか？\n※一時保存データ、公開履歴データ含め全て削除されます。\n　データの復元は行えません。";
            break;
        case <% cwStr(P_CON_CREATESTATUS_TEMPORARY) %>:
        case <% cwStr(P_CON_CREATESTATUS_CREATEDANDTMP) %>:
            xstrMessage = "一時保存データを削除してよろしいですか？";
            break;
    }
    if (!confirm(xstrMessage)) {
        return false;
    }

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdCreate]").hide();
    $("img[name=imgCmdTemporary]").hide();
    $("img[name=imgCmdPreview]").hide();
    $("img[name=imgCmdDelete]").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apCreateParameterMain.getDataMap();
    asDebugShowMap(xDataMap, "asDelete_Kouteihyo");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asDelete_Kouteihyo"
        ,url        : "../tcf090/makeKouteihyoAjax_delete.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apblnModified = false;
            asShowMessage(json.strResultMessage);
            if (json.blnExistsGyotaiKoutei){
                apblnNotKoukaiYet = true;
                $("#divFinishDelete").show();
                apstrGyotaiKouteihyoId = json.strGyotaiKouteihyoId;
            }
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
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asShowUploadImage
'*  機能概要    : アップロード画像の表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asShowUploadImage(){
    var xstrSourceButtonId = event.target.id;
    var xstrFileName;
    var xstrReferUrl;
    if (xstrSourceButtonId.substr(0, 6) == "id_R02"){
        if ($("#id_R02_010_0_FileId").val() == ""){
            <% 'ファイルIDが無い場合' %>
            xstrFileName = $("#id_R02_010_0_WorkFileName").val();
            xstrReferUrl = "<% cwStr(LOAD_MAPPATH & "/tmpfile/") %>" + $("#id_R02_010_0_WorkFolderName").val() + "/" + $("#id_R02_010_0_WorkFileName").val() ;
            cfShowUploadedImageByReferUrl("frmShowImage", xstrFileName, xstrReferUrl);
        }else{
            <% 'ファイルIDがある場合' %>
            cfShowUploadedImageById("frmShowImage", "<% cwStr(apstrWorkCreateDate) %>", $("#id_R02_010_0_FileId").val());
        }
    }else{
        <% 'R09（調理工程の画像）' %>
        <% 'ボタンのIDから「_ShowUploadImage」を取り除き、prefixを取得' %>
        var xlngPositionSufix  = xstrSourceButtonId.indexOf("_ShowUploadImage");
        var xstrTargetPrefix   = xstrSourceButtonId.slice(0, xlngPositionSufix);

        <% 'prefixの末尾から「連番（枝番ではない）」を取得' %>
        var xlngPositionUnderscore = xstrTargetPrefix.lastIndexOf("_");
        var xstrRenban             = xstrTargetPrefix.slice(xlngPositionUnderscore - 0 + 1);
        
        if ($("#id_R09_010_" + xstrRenban + "_FileId").val() == ""){
            <% 'ファイルIDが無い場合' %>
            xstrFileName = $("#id_R09_010_" + xstrRenban + "_WorkFileName").val();
            xstrReferUrl = "<% cwStr(LOAD_MAPPATH & "/tmpfile/") %>" + $("#id_R09_010_" + xstrRenban + "_WorkFolderName").val() + "/" + $("#id_R09_010_" + xstrRenban + "_WorkFileName").val() ;
            cfShowUploadedImageByReferUrl("frmShowImage", xstrFileName, xstrReferUrl);
        }else{
            <% 'ファイルIDがある場合' %>
            cfShowUploadedImageById("frmShowImage", "<% cwStr(apstrWorkCreateDate) %>", $("#id_R09_010_" + xstrRenban + "_FileId").val());
        }

    }
}
<%'
'************************************************************************
'*  JS関数名    : asDeleteUploadImage
'*  機能概要    : アップロード画像の削除
'*  引数        : json : 結果JSON
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asDeleteUploadImage(){
    if (!confirm("画像を削除してよろしいですか？")){
        return false;
    }

    apblnModified = true;

    var xstrSourceButtonId = event.target.id;

    if (xstrSourceButtonId.substr(0, 6) == "id_R02"){
        <% 'R02（メニューの画像）' %>
        <% 'クリア共通関数' %>
        apUploaderObj.clearFile();

        <% 'ボタンdiv非表示' %>
        $("#id_R02_010_0_divButtons").hide();

        $("#id_R02_010_0" + "_WorkFolderName").val("");
        $("#id_R02_010_0" + "_WorkFileName").val("");
        $("#id_R02_010_0" + "_FileId").val("");
    }else{
        <% 'R09（調理工程の画像）' %>

        <% 'ボタンのIDから「_DeleteUploadImage」を取り除き、prefixを取得' %>
        var xlngPositionSufix  = xstrSourceButtonId.indexOf("_DeleteUploadImage");
        var xstrTargetPrefix   = xstrSourceButtonId.slice(0, xlngPositionSufix);

        <% 'prefixの末尾から「連番（枝番ではない）」を取得' %>
        var xlngPositionUnderscore = xstrTargetPrefix.lastIndexOf("_");
        var xstrRenban             = xstrTargetPrefix.slice(xlngPositionUnderscore - 0 + 1);

        <% 'クリア共通関数' %>
        apUploaderObjArray[xstrRenban].clearFile();

        <% 'ボタンdiv非表示' %>
        $("#id_R09_010_" + xstrRenban + "_divButtons").hide();

        $("#id_R09_010_" + xstrRenban + "_WorkFolderName").val("");
        $("#id_R09_010_" + xstrRenban + "_WorkFileName").val("");
        $("#id_R09_010_" + xstrRenban + "_FileId").val("");
    }

}


<%'
'************************************************************************
'*  JS関数名    : asUpload_success
'*  機能概要    : アップロード成功時（メニュータブ内）の処理
'*  引数        : json : 結果JSON
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asUploadMenu_success(json, textStatus, jqXHR) {
    var apstrWorkFolder = json.strWorkFolder ;
    var apstrWorkFileName = json.strFileName;
    if (json.lngResultCode == 0) {
        $("#id_R02_010_0" + "_WorkFolderName").val(json.strWorkFolder);
        $("#id_R02_010_0" + "_WorkFileName").val(json.strFileName);
        $("#id_R02_010_0" + "_FileId").val("");             <% 'ファイルIDは消す' %>
        $("#id_R02_010_0" + "_divButtons").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDefineUploaderKoutei
'*  機能概要    : アップローダーの定義（調理工程用）
'*  引数        : vIdx：調理工程の表示順
'*  備考        : 引数のvIdxは「テキストボックス内の値ではなく」、「表示した工程数」である点に注意
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
function asDefineUploaderKoutei(vIdx){

    var xFuncSuccess = (function(vIdx){
        return function(json, textStatus, jqXHR){
            var apstrWorkFolder = json.strWorkFolder ;
            var apstrWorkFileName = json.strFileName;
            if (json.lngResultCode == 0) {
                $("#id_R09_010_" + vIdx + "_WorkFolderName").val(json.strWorkFolder);
                $("#id_R09_010_" + vIdx + "_WorkFileName").val(json.strFileName);
                $("#id_R09_010_" + vIdx + "_FileId").val("");             <% 'ファイルIDは消す' %>
                $("#id_R09_010_" + vIdx + "_divButtons").show();
            }
        }
    })(vIdx);

    <% '画像取込オブジェクト定義' %>
    apUploaderObjArray[vIdx] = cfCreateUploaderObj({
        idPrefix       : "id_R09_010_" + vIdx
        ,procid         : PROCID
        ,workCreateDate : "<% cwStr(apstrWorkCreateDate) %>"
        ,limitSize      : <% cwStr(P_CON_IMAGE_MAXSIZE_KOUTEI) %>
        ,mimeType       : "image/gif,image/jpeg,image/png"
        ,success        : xFuncSuccess
    });
}


<%'
'************************************************************************
'*  JS関数名    : asFeedbackSafetyFoodsInformation
'*  機能概要    : 食の安心情報の内容反映ボタンのクリック時処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
%>
function asFeedbackSafetyFoodsInformation(){

    if (!confirm("食の安心情報の一括反映を行います。\nよろしいですか？")) {
        return false;
    }

    apblnModified = true;
    
    <% 'アレルゲン情報の反映' %>
    if ($("#id_AllergenType")[0]) {
        var xstrAllergenType  = $("#id_AllergenType").val() + "" ;
        var xlngAllergenCount = $("#id_AllergenCount").val() - 0 ;
        for (var xIdx = 1; xIdx <= xlngAllergenCount; xIdx++){
            if ($("#id_" + xstrAllergenType + "_" + xIdx + "_FDB")[0]) {
                $("input[name='id_" + xstrAllergenType + "_" + xIdx + "']").val([$("#id_" + xstrAllergenType + "_" + xIdx + "_FDB").val()]);
            }
        }
    }

    <% '栄養成分表示の反映' %>
    if ($("#id_CalloryType")[0]) {
        var xstrCalloryType = $("#id_CalloryType").val() + "" ;
        var xlngCalloryCount = $("#id_CalloryCount").val() - 0 ;
        for (var xIdx = 1; xIdx <= xlngCalloryCount; xIdx++){
            if ($("#id_" + xstrCalloryType + "_" + xIdx + "_FDB")[0]) {
                if ($("#id_" + xstrCalloryType + "_" + xIdx + "_FDB").val() - 0 >= 0){
                    $("#id_" + xstrCalloryType + "_" + xIdx).val($("#id_" + xstrCalloryType + "_" + xIdx + "_FDB").val());
                }
            }
        }
    }

}


// -->
</script>
<%
End Sub
%>
