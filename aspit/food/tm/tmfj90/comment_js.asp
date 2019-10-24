<!-- comment_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : comment_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateJavascriptHtml_Comment()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Comment() 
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
var apCommentParameter;
var apCommentMeisaiParameter;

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
    
    apCommentParameter = cfCreateParameterObj("frmComment");
    apCommentParameter.addCookieDef("intDisplayCount");
    apCommentMeisaiParameter = cfCreateParameterObj();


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
            if (!afValidateComment()) {
                break;
            }


            if (!confirm(MSG_COMF003)) {
                break;
            }
        
            <%'明細更新実行 '%>
            asUpdate_Comment();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });



    asCommentMeisaiSearch();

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
        frmComment.reset();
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
'*  JS関数名    : afValidateComment
'*  機能概要    : 見出し設定画面の入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateComment(){

    <%'列設定テーブルのチェック%>
    if (!afValidateComment_Sub(<% = P_CON_COMMENT_COL_MEISAI_LINECOUNT %>, "<% = P_CON_COMMENT_COL_PREFIX %>")) {
        return false;
    }
    <%'行設定テーブルのチェック%>
    if (!afValidateComment_Sub(<% = P_CON_COMMENT_ROW_MEISAI_LINECOUNT %>, "<% = P_CON_COMMENT_ROW_PREFIX %>")) {
        return false;
    }
    
    <%'列設定、行設定それぞれの相関チェック%>
    var vCheckCountCol = 0
    var vCheckCountRow = 0
    var vTmp
    for (xIdx = 0; xIdx <= <% = P_CON_COMMENT_COL_MEISAI_LINECOUNT %> - 1; xIdx++) {
        vTmp = $("#blnDisplayFlgCol_" + xIdx)[0].checked;
        if ($("#blnDisplayFlgCol_" + xIdx)[0].checked) {
            vCheckCountCol++ ;
        }
    }
    for (xIdx = 0; xIdx <= <% = P_CON_COMMENT_ROW_MEISAI_LINECOUNT %> - 1; xIdx++) {
        if ($("#blnDisplayFlgRow_" + xIdx)[0].checked) {
            vCheckCountRow++ ;
        }
    }
    if (vCheckCountCol > 0 && vCheckCountRow == 0) {
        alert("<% = P_CON_COMMENT_MSG_ROWCHECK_MISSING %>");
        return false ;
    }
    if (vCheckCountCol == 0 && vCheckCountRow > 0) {
        alert("<% = P_CON_COMMENT_MSG_COLCHECK_MISSING %>");
        return false ;
    }
    
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateComment_Sub
'*  機能概要    : 見出し設定画面の入力検索条件を検証する（名称、表示順の実チェック）
'*  引数        : vLineCount:表示しているテーブルの行数
'*              : vPrefix   :列設定、行設定それぞれ各表のidのPrefix
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateComment_Sub(vLineCount, vPrefix){

    <%'列設定%>
    for (xIdx = 0; xIdx <= vLineCount - 1; xIdx++) {
        <%'表示名称：桁数チェック（30Byte以内）%>
        if (!csFuncChkLength($("#strCommentName" + vPrefix + "_" + xIdx).get()[0], 30)) {
            return false;
        }

        <%'表示順：数値チェック%>
        if (!csFuncIsCode($("#strDisplayOrder" + vPrefix + "_" + xIdx).get()[0], 1)) {
            return false;
        }
        
        <%'表示順：妥当性チェック（空白か1～9）%>
        var $xIntInputOrder;
        $xIntInputOrder = $("#strDisplayOrder" + vPrefix + "_" + xIdx).val();
        if (($xIntInputOrder >= 1 && $xIntInputOrder <= 9 ) || ($xIntInputOrder == "")) {
        }else{
            alert(MSG_ERR004)
            return false;
        }
        
    }
    
    <%'行設定%>
    

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asCommentMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asCommentMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divCommentMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ設定（ログ名のみ） '%>
    var xDataMap = 
    {
        strLogName      : "<% = apstrLogName %>"
    };
    asDebugShowMap(xDataMap, "asCommentMeisaiSearch");
    <%' 明細Divをクリア '%>
    $("#divCommentMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divCommentMeisai").load
        (  "../tmfj90/commentLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asCommentMeisaiSearch_CallBack(text, status);}
        );
}
function asCommentMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divCommentMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apCommentMeisaiParameter.initialize();
            apCommentMeisaiParameter.addFormDefById("strWorkCreateDate");
            apCommentMeisaiParameter.addFormDefById("strSourceId");
            <%'列設定テーブルの受け取り%>
            var xlngRecordCnt = <% =P_CON_COMMENT_COL_MEISAI_LINECOUNT  %>;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apCommentMeisaiParameter.addFormDefById("blnDisplayFlgCol_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strCommentNameCol_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strDisplayOrderCol_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strColKubun_atCol_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strRowKubun_atCol_" + xIdx);
            }
            <%'行設定テーブルの受け取り%>
            xlngRecordCnt = <% =P_CON_COMMENT_ROW_MEISAI_LINECOUNT%>;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apCommentMeisaiParameter.addFormDefById("blnDisplayFlgRow_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strCommentNameRow_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strDisplayOrderRow_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strColKubun_atRow_" + xIdx);
                apCommentMeisaiParameter.addFormDefById("strRowKubun_atRow_" + xIdx);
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
        $("#divCommentMeisai").html(text);
        $("#divCommentMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asCommentMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asCommentMeisaiSearch");
        }
    }
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Comment
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asUpdate_Comment() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divCommentMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apCommentMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Comment");
    <%' 明細Divをクリア '%>
    $("#divCommentMeisai").html("");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj90/commentAjax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Comment");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divCommentMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Comment");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divCommentMeisai").html(xhr);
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
