history.forward();
_.mixin(_.str.exports());

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});
// moment.jsに日本語の曜日を設定
moment.lang("ja", {
    weekdays: ["日曜日","月曜日","火曜日","水曜日","木曜日","金曜日","土曜日"],
    weekdaysShort: ["日","月","火","水","木","金","土"]
});

/*
'************************************************************************
'*  JS関数名    : asShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asShowLayer(vLayerId) {
    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
/*
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : ----------
'************************************************************************
*/
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}
/*
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asHideMessage() {
    $("#spanJyokenMessage").html("");
    $("#idCommonMessageBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : ----------
'************************************************************************
*/
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").width($(document).width())
                         .height($(document).height())
                         .show();
    $("#idCommonMessageBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : asDebugShowMap
'*  機能概要    : 連想配列の中身をalert表示する(agblnDebugMode=True時のみ)
'*  引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asDebugShowMap(vMap, vTitle) {
    if (agblnDebugMode) {
        var xKey;
        var xMsg = cfNullToDefault(vTitle, "") +  "\n{\n  ";
        var xFlg = true;
        for (xKey in vMap) {
            if (xFlg) {
                xMsg += xKey + " : " + vMap[xKey]
                xFlg = false;
            } else {
                xMsg += "\n, " + xKey + " : " + vMap[xKey]
            }
        }
        xMsg += "\n}"
        if (xMsg) {
            alert(xMsg);
        }
    }
    asConsoleLog(vMap, vTitle)
}
/*
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asConsoleLog(vObj, vTitle) {
    if (window.console) {
        if (window.console.log) {
            var xTime = "[" + (+new Date()) + "]";
            if (vTitle) {
                window.console.log(xTime, vTitle, vObj);
            } else {
                window.console.log(xTime, vObj);
            }
        }
    }
}


/*
'******
'*----- POS端末登録レイヤのJavascript関数
'******
*/
/*
'************************************************************************
'*  JS関数名    : afValidateRegistrationPosLayer
'*  機能概要    : 入力チェック（POS端末登録）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
*/
function afValidateRegistrationPosLayer(){
    var xIdxRow;
    var xstrDeletePos = "";
    var xlngDeleteTargetFirst = 0;

    var xstrModifyPos = "";
    var xlngModifyTargetFirst = 0;

    var xarrConfirmPos = new Array();
    var xIdx;

    /* '削除、変更確認' */
    for (xIdxRow = 0; xIdxRow < $("#idRowCountPosList").val() - 0; xIdxRow++) {
        if ($("#idPosUsedCount_" + xIdxRow).val() - 0 > 0) {
            /* '使用有りの場合に処理実施' */
            if ($("#idPosDelete_" + xIdxRow).prop("checked") || $("#idPosNameOriginal_" + xIdxRow).val() != $("#idPosName_" + xIdxRow).val()) {
                /* '削除、変更対象' */
                if (xarrConfirmPos.length == 0) {
                    $("#idPosName_" + xIdxRow).focus();
                }
                xarrConfirmPos.push($("#idPosNameOriginal_" + xIdxRow).val());
            }
        }
    }
    if (xarrConfirmPos.length != 0) {
        xstrConfirmMessage = "[" + xarrConfirmPos.join(", ") + "]を使用している売上設定があります。\n登録を続けてよろしいですか？"
        if (!confirm(xstrConfirmMessage)) {
            return false ;
        }
    }

    /* '名称' */
    /* '行数のループ' */
    for (xIdxRow = 0; xIdxRow < $("#idRowCountPosList").val() - 0; xIdxRow++) {

        var $xObj = $("#idPosName_" + xIdxRow);
        if ($xObj.val().length == 0) {
            /* '取得行の名称が空なら、なにもチェックしない' */
        }
        else {
            /* '禁則文字チェック' */
            cfValidateSQL_jQueryObj($xObj);
            /* '全角文字数チェック' */
            if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
                return false;
            }
        }

        /* '重複チェック' */
        /* '重複チェックは（小文字化、半角化、TRIM）を行った値で行う' */
        var xComparePosName = $xObj.val();
        /* '小文字化、半角化、TRIM' */
        xComparePosName = xComparePosName.toLowerCase();
        xComparePosName = afConvertToHankaku_Value(xComparePosName);
        xComparePosName = xComparePosName.trim();

        var xIdxRowSub;
        for (xIdxRowSub = xIdxRow + 1; xIdxRowSub < $("#idRowCountPosList").val() - 0; xIdxRowSub++) {
            var xComparePosNameSub = $("#idPosName_" + xIdxRowSub).val();
            /* '小文字化、半角化、TRIM、禁則文字除外' */
            xComparePosNameSub = xComparePosNameSub.toLowerCase();
            xComparePosNameSub = afConvertToHankaku_Value(xComparePosNameSub);
            xComparePosNameSub = xComparePosNameSub.trim();
            xComparePosNameSub = xComparePosNameSub.split('"').join("");
            xComparePosNameSub = xComparePosNameSub.split("'").join("");
            if (xComparePosName == xComparePosNameSub && $xObj.val().trim() != "") {
                alert("名称が重複しています");
                $xObj.focus();
                return false;
            }
        }
    }

    /* '表示順' */
    for (xIdxRow = 0; xIdxRow < $("#idRowCountPosList").val() - 0; xIdxRow++) {
        if ($("#idPosOrder_" + xIdxRow).val() - 0 < 0) {
            alert("表示順は0～99の範囲で指定してください。");
            $("#idPosOrder_" + xIdxRow).focus();
            return false;
        }
        if ($("#idPosOrder_" + xIdxRow).val().trim() != "") {
            if (!cfValidateIsNumeric2_ById("idPosOrder_" + xIdxRow, 2, 0)) {
                return false;
            }
        }
    }


    return true;
}

/*
'************************************************************************
'*  JS関数名    : afConvertToHankaku_Value
'*  機能概要    :  全角文字（の一部）を半角文字に変換する。
'*  引数        : 変換前の文字列
'*  戻り値      : 変換後の文字列
'*  備考        : 変換対象は英数字と一部の記号（U+FF01～U+FF5E）。
'*              : カタカナは対象外。
'*  更新履歴    : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
*/
function afConvertToHankaku_Value(rValue) {

    //文字コードシフトで変換

    var xValue = rValue.replace(/[！-～]/g, function (vStr) {
        return String.fromCharCode(vStr.charCodeAt(0) - 0xFEE0);
    });

    //個別対応記号を変換
    var patternMapList = [
        { "pattern": /”/g, "replacement": "\"" },
        { "pattern": /’/g, "replacement": "'" },
        { "pattern": /‘/g, "replacement": "`" },
        { "pattern": /￥/g, "replacement": "\\" },
        { "pattern": /　/g, "replacement": " " },
        { "pattern": /〜/g, "replacement": "~" }
    ];
    for (var xIdx = 0; xIdx < patternMapList.length; xIdx++) {
        xValue = xValue.replace(patternMapList[xIdx].pattern, patternMapList[xIdx].replacement);
    }
    return xValue;
}

/*'
'************************************************************************
'*  JS関数名    : asOpenPopupRegistrationPosLayer_Redo
'*  機能概要    : POS端末登録レイヤ表示_再表示処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
*/
function asOpenPopupRegistrationPosLayer_Redo(){
    asOpenPopupRegistrationPosLayer($("#idUsableMakerPos").val())
}

/*'
'************************************************************************
'*  JS関数名    : asOpenPopupRegistrationPosLayer_Commit
'*  機能概要    : POS端末登録レイヤ表示_更新して再表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
*/
function asOpenPopupRegistrationPosLayer_Commit(){
    if (!afValidateRegistrationPosLayer()) {
        return false;
    }
    /* '更新モードを設定して起動（ﾒｰｶｰCDはhiddenから取得。selectからとるとずれる）' */
    $("#idUpdateMode").val(1);
    asOpenPopupRegistrationPosLayer($("#idDisplayMakerCd").val())
}

/*'
'************************************************************************
'*  JS関数名    : asOpenPopupRegistrationPosLayer
'*  機能概要    : POS端末登録レイヤ表示(ajax)
'*  引数        : vMakerCd：指定ﾒｰｶｰｺｰﾄﾞ（初期時は「0」）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
*/
function asOpenPopupRegistrationPosLayer(vMakerCd) {

    $(window).scrollTop(0);
    $(window).scrollLeft(0);

    cfOpenPopup("divRegistrationPosLayer", 0 , 0);
    /* 'レイヤの中身、メッセージを非表示' */
    $("#divMain_RegistrationPos").hide();
    $("#idMessageBlock_RegistrationPos").hide();
    /*' ajaxWait画像を表示 '*/
    afAjaxWaitShow();

    apPosLayerParameter = cfCreateParameterObj("divMain_RegistrationPos");
    var xDataMap = apPosLayerParameter.getDataMap();
    xDataMap["strLogName"]       = $("#strLogName").val();
    xDataMap["idMakerCd"]        = vMakerCd;
    xDataMap["idUpdateMode"]     = $("#idUpdateMode").val();
    xDataMap["idRowCount"]       = $("#idRowCountPosList").val();

    asDebugShowMap(xDataMap, "asOpenPopupRegistrationPosLayer");
    /*' Ajax実行 '*/
    csAspitLoad( {
        selector   : "#divVariableFieldPos"
        ,name       : "asOpenPopupRegistrationPosLayer"
        ,url        : "../tmfk10/openPopupRegistrationPosLayer.asp"
        ,data       : xDataMap
        ,procid     : $("#idhidProcID").val()
        ,success    : asOpenPopupRegistrationPosLayer_success
        ,error      : asOpenPopupRegistrationPosLayer_error
        ,complete   : asOpenPopupRegistrationPosLayer_complete
});
}

function asOpenPopupRegistrationPosLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResultPos").val() - 0) {
        case 0:
            /*'明細Div・コマンドボタンを表示 '*/
            $("#divMain_RegistrationPos").show();

            $("#imgBtnPosSearch_Redo").click(asOpenPopupRegistrationPosLayer_Redo);
            $("#imgBtnCommitPos").click(asOpenPopupRegistrationPosLayer_Commit);
            
            $("#imgBtnAddLinePos").click(afAddRowPos);
            
            if ($("#idUpdateResult").val() - 0 ==  1) {
                asShowMessage_Pos("登録が終了しました。");
            }
            else if ($("#idRowCountPosList").val() - 0 == 0 && $("#idDisplayMakerCd").val() - 0 != 0) {
                asShowMessage_Pos("検索データはありませんでした。");
            }
            break;
        case 1:
            /*' データ無し '*/
            asShowMessage_Pos("検索データはありませんでした。");
            break;
        case 8888:
            /*' エラー（リトライ可能） '*/
            asShowMessage_Pos("現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。/");
            break;
        default:
            /*' エラー '*/
            asShowMessage_Pos("内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。");
            break;
    }
}

function asOpenPopupRegistrationPosLayer_error(responseText, textStatus, jqXHR) {
    /*' ajaxエラー '*/
    asShowMessage("内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。");
    /* If agblnDebugMode Then */
    /*'エラー内容を明細部に表示 '*/
    $("#divMain_RegistrationPos").html(responseText);
    $("#divMain_RegistrationPos").show();
    /* End If */
    }
function asOpenPopupRegistrationPosLayer_complete(responseText, textStatus, jqXHR) {
    /*' ajaxWait画面非表示化 '*/
    if ($("#idDisplayMakerCd").val() - 0 == 0) {
        $("#divRegistPosFooter").hide();
    }
    else {
        $("#divRegistPosFooter").show();
    }
    afAjaxWaitHide();
}

/*'
'************************************************************************
'*  JS関数名    : afAddRowPos
'*  機能概要    : POS端末の行追加
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
*/
function afAddRowPos(){

    //現在の表示件数取得
    var xCount = $("#idRowCountPosList").val() - 0;
    
    //コピー元からクローンオブジェクト作成
    var $xClone = $("#tbodyBase_PosList tr").clone();
    
    //クローンオブジェクトのID、for、nameを変える
    $xClone.find("input.idPosName").attr("id", "idPosName_" + xCount);
    $xClone.find("input.idPosOrder").attr("id", "idPosOrder_" + xCount);
    
    //表示テーブルへクローン情報を差し込み
    $xClone.appendTo("#tbodyMeisai_PosList");

    //パラメタ追加
    apPosLayerParameter.addFormDefById("idPosName_" + xCount);
    apPosLayerParameter.addFormDefById("idPosOrder_" + xCount);

    //表示件数補正
    $("#idRowCountPosList").val(xCount + 1);
}

/*'
'************************************************************************
'*  JS関数名    : asShowMessage_Pos
'*  機能概要    : 指定メッセージを表示する（POS端末登録レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
*/
function asShowMessage_Pos(vMessage) {
    $("#spanMessage_RegistrationPos").html(vMessage);
    $("#idMessageBlock_RegistrationPos").show();
    afAjaxWaitHide();
}



