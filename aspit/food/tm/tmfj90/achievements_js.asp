<!-- achievements_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : achievements_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************


Sub asCreateJavascriptHtml_Achievements()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Achievements() 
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

<script type="text/javascript" encoding="Shift_JIS" >

<%
'******
'*----- モジュールグローバル変数の宣言
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    'コードチェック(数字のみ許可)
    Call csFuncIsCode()
    'コードチェック(空白チェック)
    Call csFuncIsBlank()
'******
%>
var apAchievementsParameter;
var apAchievementsMeisaiParameter;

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
    
    apAchievementsParameter = cfCreateParameterObj("frmAchievements");
    apAchievementsParameter.addCookieDef("intDisplayCount");
    apAchievementsMeisaiParameter = cfCreateParameterObj("frmAchievements");

    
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
            if (!afValidateAchievements()) {
                break;
            }

            <%'確認メッセージconfirmはValidate内で実施'%>

            <%'明細更新実行 '%>
            asUpdate_Achievements();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    <%'モード指定：初期%>
    asAchievementsMeisaiSearch(<% = P_CON_SEARCHMODE_DEFAULT%>);

    <%'表示初期化処理 '%>
    asInitialize(false);

})

/**
*機能概要：端数処理説明文をレイヤ表示
*/
function asjDisplayOutline(vTitle, vOutline) {
    // 端数処理説明文を擬似ポップアップ表示
    $("#lblTitle").text(vTitle);
    $("#lblOutlineTitle").text(vTitle);
    //【＊＊＊＊＊注意＊＊＊＊＊】
    //htmlメソッドは管理者メンテナンスの項目にのみ使用可。
    //（通常ユーザーが更新する項目はhtmlメソッドでの表示は使用不可。HTMLインジェクション問題あり。）
    $("#divOutlineContents").html(vOutline);
    cfOpenPopup("divConfigDisplayOutlineArea");
    //	$("#frmOutline").show;

}

/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjOnclick_CallBack(text, status) {
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {
        return;
    }
	if (status == "success") {
		// 通信成功
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmAchievements.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdCategory]").show();
        $("img[name=imgCmdComment]").show();
        $("img[name=imgCmdRecord]").show();
        $("img[name=imgCmdDescription]").show();
        $("img[name=imgCmdAchievements]").show();
        
        $("img[name=imgBtnSearchLayer]").hide();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateAchievements
'*  機能概要    : 実績グループ表示設定画面の入力検索条件を検証する（親処理）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateAchievements(){

    <%'テーブル内入力のチェック%>
    if (!afValidateAchievements_Sub()) {
        return false;
    }
    
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateAchievements_Sub
'*  機能概要    : 実績グループ表示設定画面の入力検索条件を検証する（実処理）
'*  引数        : なし
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateAchievements_Sub(){

    var xstrConfirmMessage;
    var xintPositionKakunin;  <%'0：未確認、1：確認済み（もうやらない）'%>
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    var $xfocusObj;
    
    xstrConfirmMessage = MSG_COMF003;
    xintPositionKakunin = 0;
    
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'表示名称：桁数チェック（30Byte以内）%>
        if (!csFuncChkLength($("#strAchievementsName_" + xIdx).get()[0], 30)) {
            return false;
        }

        <%'表示位置ONのものに対する表示名称空白入力チェック%>
        if ($("#intAchievementsPosition_" + xIdx).get()[0].value != 0) {
            $xObj = $("#strAchievementsName_"  + xIdx).get()[0];
            if (!csFuncIsBlank($xObj, "<% = P_CON_ACHIEVEMENTS_TITLE_DISPLAY_NAME %>")) {
                return false ;
            }
        }

        <%'リンク先設定ONのものに対する表示位置選択チェック%>
        if ($("#intAchievementsLink_" + xIdx).get()[0].value != 0 && xintPositionKakunin == 0) {
            $xObj = $("#intAchievementsPosition_" + xIdx).get()[0];
            if ($xObj.value == 0) {
                <%'ここでは「エラーがあった」ことだけ検知する。確認はあと。'%>
                xstrConfirmMessage = "<% = P_CON_CONFIRM_MESSAGE%>";
                $xfocusObj = $xObj;
                xintPositionKakunin = 1;
            }
        }
        
        <%'表示位置の重複チェック%>
        var xHyojiIchi = $("#intAchievementsPosition_" + xIdx).val();
        for(var xIdxSub = xIdx + 1; xIdxSub < xlngRecordCnt ; xIdxSub++) {
            var xHyojiIchiSub = $("#intAchievementsPosition_" + xIdxSub).val();
            if (xHyojiIchi == xHyojiIchiSub && xHyojiIchi != "" ){
                alert(cfReplaceMessage(MSG_ERR016, "表示位置"));
                $("#intAchievementsPosition_" + xIdxSub).focus();
                return false ;
            }
        }
    }
    
    
    <%'登録確認メッセージ'%>
    if (!confirm(xstrConfirmMessage)) {
        if (xintPositionKakunin == 1) {
            $xfocusObj.focus();
        }
        return false;
    }
    
    return true;
}


<%
'************************************************************************
'*  JS関数名    : asAchievementSearch_Category
'*  機能概要    : カテゴリの選択変更での検索
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asAchievementSearch_Category(){

    <%'変更有無を検証する '%>
    if ($("*[name=rdoSelectCategory]:checked").val() != $("#hidSelectCategory").val()) {
        if (!asCheckChangedYet()) {
            $("input[name='rdoSelectCategory']").val([$("#hidSelectCategory").val()]);
            return false;
        }
    }

    <%'モード指定：カテゴリ選択%>
    var xTargetValue = $("*[name=rdoSelectCategory]:checked").val(); 
    var xBeforeValue = $("#hidSelectCategory").val();
    
    $("#hidPortalYesNo").val(0);
    if (xTargetValue != xBeforeValue) {
        asAchievementsMeisaiSearch(<% = P_CON_SEARCHMODE_CATEGORYCHANGE%>);
    
    }
    
    
}

<%
'************************************************************************
'*  JS関数名    : asAchievementSearch_Portal
'*  機能概要    : ポータル反映ボタンでの検索
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asAchievementSearch_Portal(){

    if (!asCheckChangedYet()) {
        return false;
    }
    <%'モード指定：ポータル%>
    $("#hidPortalYesNo").val(1);
    asAchievementsMeisaiSearch(<% = P_CON_SEARCHMODE_PORTALBUTTON%>);
}

<%'
'************************************************************************
'*  JS関数名    : asAchievementsMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asAchievementsMeisaiSearch(vSearchMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divAchievementsMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'カテゴリ選択ラジオボタンのチェック項目を取得%>
    $("#hidSelectCategory").val($("*[name=rdoSelectCategory]:checked").val());
    <%'パラメータ設定（ログ名のみ） '%>
    var xDataMap
    xDataMap = 
    {
        strLogName        : "<% = apstrLogName %>"
      , intSearchMode     : vSearchMode
      , intSelectCategory : $("#hidSelectCategory").val()
    };
    asDebugShowMap(xDataMap, "asAchievementsMeisaiSearch");
    <%' 明細Divをクリア '%>
    $("#divAchievementsMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divAchievementsMeisai").load
        (  "../tmfj90/achievementsLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asAchievementsMeisaiSearch_CallBack(text, status);}
        );
}
function asAchievementsMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divAchievementsMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apAchievementsMeisaiParameter.initialize();
            apAchievementsMeisaiParameter.addFormDefById("strWorkCreateDate");
            apAchievementsMeisaiParameter.addFormDefById("strSourceId");
            apAchievementsMeisaiParameter.addFormDefById("lngRecordCnt");
            apAchievementsMeisaiParameter.addFormDefById("rdoSelectCategory_0");
            <%'明細の受け取り%>
            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apAchievementsMeisaiParameter.addFormDefById("strAchievementsName_" + xIdx);
                apAchievementsMeisaiParameter.addFormDefById("intAchievementsPosition_" + xIdx);
                apAchievementsMeisaiParameter.addFormDefById("intAchievementsLink_" + xIdx);
                apAchievementsMeisaiParameter.addFormDefById("strCategoryKubun_" + xIdx);
                apAchievementsMeisaiParameter.addFormDefById("strKoumokuID_" + xIdx);
                apAchievementsMeisaiParameter.addFormDefById("strOutline_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_CATEGORY_NONE) %>:
            <% 'カテゴリマスタ設定なし時 %>
            asShowMessage("<% cwStr(P_CON_MESSAGE_HEADWORD_NONE) %>");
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
        $("#divAchievementsMeisai").html(text);
        $("#divAchievementsMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asAchievementsMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asAchievementsMeisaiSearch");
        }
    }
    <%'画面更新フラグを初期化（ポータルの場合は初期化しない）'%>
    if ($("#hidPortalYesNo").val() == 0) {
        $("#hidChangedYet").val(0);
    }
    else{
       $("#hidChangedYet").val(1);
    }
    <%'WAIT解除'%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Achievements
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asUpdate_Achievements() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divAchievementsMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    apAchievementsMeisaiParameter = cfCreateParameterObj("frmAchievements");
    var xDataMap = apAchievementsMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Achievements");
    <%' 明細Divをクリア '%>
    $("#divAchievementsMeisai").html("");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj90/achievementsAjax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Achievements");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divAchievementsMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Achievements");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divAchievementsMeisai").html(xhr);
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

<%'
'************************************************************************
'*  JS関数名    : asChangedYet
'*  機能概要    : 変更有無チェック
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asChangedYet(){
    $("#hidChangedYet").val(1);
}

<%'
'************************************************************************
'*  JS関数名    : asCheckChangedYet
'*  機能概要    : 業態変更時画面再表示有無処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asCheckChangedYet(){
    if ($("#hidChangedYet").val() == 0) {
        return true;
    }
    if (!confirm("<% = P_CON_CONFIRM_MESSAGE_CANCEL_ACHIEVE %>")) {
        return false;
    }
    return true ;

}

</script>
<%
End Sub
%>
