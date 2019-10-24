<!-- category_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : category_js.asp
'*  機能概要    : 見出し設定画面（旧名：カテゴリ設定画面）のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateJavascriptHtml_Category()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Category() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
    End If
%>

<script type="text/javascript">

<%
'******
'*----- モジュールグローバル変数の宣言
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    'コードチェック(数字のみ許可)
    Call csFuncIsCode()
'******
%>
var apCategoryParameter;
var apCategoryMeisaiParameter;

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
    
    apCategoryParameter = cfCreateParameterObj("frmCategory");
    apCategoryParameter.addCookieDef("intDisplayCount");
    apCategoryMeisaiParameter = cfCreateParameterObj();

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
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateCategory()) {
                break;
            }

            if (!confirm(MSG_COMF003)) {
                break;
            }
        
            <%'明細更新実行 '%>
            asUpdate_Category();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });


    asCategoryMeisaiSearch();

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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmCategory.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdCategory]").show();
        $("img[name=imgCmdComment]").show();
        $("img[name=imgCmdDescription]").show();
        $("img[name=imgCmdAchievements]").show();
        $("img[name=imgCmdUpdate]").show();
        
        $("img[name=imgBtnSearchLayer]").hide();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateCategory
'*  機能概要    : 見出し設定画面の入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateCategory(){

    for (xIdx = 0; xIdx <= <% = P_CON_CATEGORY_MEISAI_LINECOUNT %> - 1; xIdx++) {
        <%'見出し名称：桁数チェック（50Byte以内）%>
        if (!csFuncChkLength($("#strCategoryName_" + xIdx).get()[0], 50)) {
            return false;
        }

        <%'表示順：数値チェック%>
        if (!csFuncIsCode($("#strDisplayOrder_" + xIdx).get()[0], 1)) {
            return false;
        }
        
        <%'表示順：妥当性チェック（空白か1～9）%>
        var $xIntInputOrder;
        $xIntInputOrder = $("#strDisplayOrder_" + xIdx).val();
        if (($xIntInputOrder >= 1 && $xIntInputOrder <= 9 ) || ($xIntInputOrder == "")) {
        }else{
            alert(MSG_ERR004)
            return false;
        }
        
    }

    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asCategoryMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asCategoryMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divCategoryMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ設定（ログ名のみ） '%>
    var xDataMap = 
    {
        strLogName        : "<% = apstrLogName %>"
    };
    asDebugShowMap(xDataMap, "asCategoryMeisaiSearch");
    <%' 明細Divをクリア '%>
    $("#divCategoryMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divCategoryMeisai").load
        (  "../tmfj90/categoryLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asCategoryMeisaiSearch_CallBack(text, status);}
        );
}
function asCategoryMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divCategoryMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apCategoryMeisaiParameter.initialize();
            apCategoryMeisaiParameter.addFormDefById("strWorkCreateDate");
            apCategoryMeisaiParameter.addFormDefById("strSourceId");
            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apCategoryMeisaiParameter.addFormDefById("blnDisplayFlg_" + xIdx);
                apCategoryMeisaiParameter.addFormDefById("strCategoryName_" + xIdx);
                apCategoryMeisaiParameter.addFormDefById("strDisplayOrder_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divCategoryMeisai").html(text);
        $("#divCategoryMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asCategoryMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asCategoryMeisaiSearch");
        }
    }
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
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
    $("#divCategoryMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apCategoryMeisaiParameterの初期化(パラメータ項目探索)は、asCategoryMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apCategoryMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_CategoryMeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divResult_CategoryMeisaiSearch").load
        (  "../tmfj90/categoryLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asCategoryMeisaiSearch_CallBack(text, status);}
        );
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Category
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asUpdate_Category() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divCategoryMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apCategoryMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Category");
    <%' 明細Divをクリア '%>
    $("#divCategoryMeisai").html("");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj90/categoryAjax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Category");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divCategoryMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Category");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divCategoryMeisai").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

</script>
<%
End Sub
%>
