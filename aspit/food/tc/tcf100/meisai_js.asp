<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 変更履歴明細画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 変更履歴明細画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 変更履歴明細画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    'アップロードされた画像の表示機能用
    Call csCreateJavascriptHtml_FunctionShowImage()
    
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apKensakuParameter;
<%'PopupWindow'%>
var apWindowTCF100_UploadImage;
<%'タイマー'%>
var apResizeTimer;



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
    
    <%
    '---------------------------------------------------'
    ' ウィンドウリサイズイベントに処理をバインド        '
    '---------------------------------------------------'
    %>
    $(window).resize(function() {
        if (apResizeTimer !== false) {
            clearTimeout(apResizeTimer);
        }
        apResizeTimer = setTimeout(function() {
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }, 200);
    });

    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'アンロード時の処理 %>
    $(window).unload(asOnUnload);
    
    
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
'*  引数        : vRedisplayFlg：再表示フラグ(世代切替時:true 初期表示時:false)
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function asInitialize(vRedisplayFlg) {
    if (!vRedisplayFlg)  {     
        <%'コマンド部の横幅調整(初期表示時のみ) '%>
        csSetCommandWidth();
    }
    <%'カテゴリヘッダの"差異有"表示制御 '%>
    asSetCategoryHeader_DifferenceLabel();
    <%'世代切替ボタンの活性制御 '%>
    asControl_ChangeGenerationButton();
    
}
<%'
'************************************************************************
'*  JS関数名    : asSetCategoryHeader_DifferenceLabel
'*  機能概要    : 各カテゴリヘッダの"(差異有)"ラベルの表示制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function asSetCategoryHeader_DifferenceLabel() {
    <%'基本情報カテゴリ%>
    if($("#hidKihonCategoryDifference").val()-0 == 1){
        $("#category_" + <%cwStr(P_CON_CATEGORY_NUMBER_KIHON)%> + "_ExistDifferenceLabel").show();
    }
    <%'使用食材情報カテゴリ%>
    if($("#hidShokuzaiCategoryDifference").val()-0 == 1){
        $("#category_" + <%cwStr(P_CON_CATEGORY_NUMBER_USE_SHOKUZAI)%> + "_ExistDifferenceLabel").show();
    }
    <%'調理工程カテゴリ%>
    if($("#hidKouteiCategoryDifference").val()-0 == 1){
        $("#category_" + <%cwStr(P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI)%> + "_ExistDifferenceLabel").show();
    }
    <%'アレルゲン情報カテゴリ%>
    if($("#hidAllergenCategoryDifference").val()-0 == 1){
        $("#category_" + <%cwStr(P_CON_CATEGORY_NUMBER_ALLERGEN)%> + "_ExistDifferenceLabel").show();
    }
}
<%'
'************************************************************************
'*  JS関数名    : asControl_ChangeGenerationButton
'*  機能概要    : 世代切替ボタンの活性制御
'*  引数        : 
'*  備考        : 履歴データが3世代分存在する時のみ処理を行う
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function asControl_ChangeGenerationButton() {
    
    if($("#lngRirekiGenerationCnt").val()-0 == 3){
        
        if($("#hidCompareGeneration").val()-0 == 1){
            <%'1世代前データと比較時%>
            $(".BtnGeneration_1").prop("disabled", true).removeClass("BtnActive").addClass("BtnInactive");
            $(".BtnGeneration_2").prop("disabled", false).removeClass("BtnInactive").addClass("BtnActive");
        }else{
            <%'2世代前データと比較時%>
            $(".BtnGeneration_1").prop("disabled", false).removeClass("BtnInactive").addClass("BtnActive");
            $(".BtnGeneration_2").prop("disabled", true).removeClass("BtnActive").addClass("BtnInactive");
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_RirekiMeisai
'*  機能概要    : 明細再表示処理（比較データの世代を切替）
'*  引数        : vGeneration : 表示対象の世代（1:1世代前 2:2世代前）
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vGeneration) {
    
    <%' 明細Div・切替ボタンDivを非表示 '%>
    $("#divMeisai").hide();
    $(".divMeisaiChangeButton").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngGeneration"] = vGeneration;
    
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の切替ボタン部以外をクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tcf100/meisaiAjax_Reload.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiRedisplay_success
        ,error      : asMeisaiRedisplay_error
        ,complete   : asMeisaiRedisplay_complete
    });
}
function asMeisaiRedisplay_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・切替ボタンDivを表示 '%>
            $("#divMeisai").show();
            $(".divMeisaiChangeButton").show();

            <%'初期表示制御(再表示時用) '%>
            asInitialize(true);
            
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
function asMeisaiRedisplay_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asMeisaiRedisplay_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asOnUnload
'*  機能概要    : アンロード時処理
'*  引数        : 
'*  備考        : 開いているポップアップがあれば閉じる
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function asOnUnload() {
    if (apWindowTCF100_UploadImage != null && !apWindowTCF100_UploadImage.closed) {
        apWindowTCF100_UploadImage.close();
    }
}

// -->
</script>
<%
End Sub
%>
