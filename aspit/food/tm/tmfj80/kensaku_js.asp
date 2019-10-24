<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.1.28  新規作成 by 田中
'*              : Rev 16.9.12  仕入実績DLの定期出力にてエラーとなるバグ対応 by 高木
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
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
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        <%'メッセージDivを非表示'%>
        $("div.messageBlock").hide();
        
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

        case "imgCmdInsert":    <%'『登録』（コマンド） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(MSG_COMF002)) {
                break;
            }
            <%'登録実行 '%>
            asInsert_MeisaiFtp();
            break;

        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            <%'更新実行 '%>
            asInsert_MeisaiFtp();
            break;

        case "imgCmdDelete":    <%'『削除』(コマンド) '%>
            if (!confirm(MSG_COMF004)) {
                break;
            }
            <%'削除実行 '%>
            asDelete_MeisaiFtp();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $("#idKigyoCodeShiteiMethod input[name=intKigyoCodeShiteiMethod]").click(asChangeKigyoCodeShiteiMethod);
    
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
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
    asChangeKigyoCodeShiteiMethod();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function afValidateInput(){

    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idKigyoCodeShiteiMethod input[name=intKigyoCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strKigyoCodeFrom");
        $xObj2 = $("#strKigyoCodeTo");
        if (!cfValidateSQL_jQueryObj($xObj)) {
            return false;
        }
        cfConvertToHankaku_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            cfConvertToHankaku_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if (parseInt($xObj.val()) > parseInt($xObj2.val())) {
                    alert("企業コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strKigyoCode");
        $xObj2 = $("#strKigyoCodeTemp");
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
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strKigyoName");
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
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
'*  JS関数名    : asChangeKigyoCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asChangeKigyoCodeShiteiMethod() {
    var xKigyoCodeShiteiMethod = $("#idKigyoCodeShiteiMethod input[name=intKigyoCodeShiteiMethod]:checked").val();
    switch (xKigyoCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strKigyoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoCode").prop("disabled", true).addClass("txtDisabled");
        $("#idKigyoCodeTextArea").hide();
        $("#idKigyoCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strKigyoCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idKigyoCodeText").hide();
        $("#idKigyoCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strKigyoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCode").prop("disabled", true).addClass("txtDisabled");
        $("#idKigyoCodeTextArea").hide();
        $("#idKigyoCodeText").show();
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMeisai").load
        (  "../tmfj80/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_CallBack
'*  機能概要    : 検索実行値設定(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdUpdate]").show();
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
            apMeisaiParameter.addFormDefById("hidKigyoName");
            apMeisaiParameter.addFormDefById("hidKigyoCodeFrom");
            apMeisaiParameter.addFormDefById("hidKigyoCodeTo");
            apMeisaiParameter.addFormDefById("hidKigyoCode");
            var xlngRecordCnt = $("#lngRecordCnt").val();
            var xlngStartCnt = $("#lngStartCnt").val();
            for (var xIdx = xlngStartCnt; xIdx < xlngRecordCnt ; xIdx++) {
                apMeisaiParameter.addFormDefById("lngKigyoCode_" + xIdx);
                apMeisaiParameter.addFormDefById("strKigyoName_" + xIdx);
                apMeisaiParameter.addFormDefById("strConnectCode_" + xIdx);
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
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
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
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["strKigyoName"] = xDataMap["hidKigyoName"];
    xDataMap["strKigyoCodeFrom"] = xDataMap["hidKigyoCodeFrom"];
    xDataMap["strKigyoCodeTo"] = xDataMap["hidKigyoCodeTo"];
    xDataMap["strKigyoCode"] = xDataMap["hidKigyoCode"];
    xDataMap["intKigyoCodeShiteiMethod"] = $("#idKigyoCodeShiteiMethod input[name=intKigyoCodeShiteiMethod]:checked").val();
    xDataMap["intFtpCodeShiteiMethod"] = $("#idFtpCodeShiteiMethod input[name=intFtpCodeShiteiMethod]:checked").val();
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divResult_MeisaiSearch").load
        (  "../tmfj80/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj80/kensakuAjax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}


<%
'******
'*----- 新規登録レイヤのJavascript関数
'******
%>


<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function afValidateInput_Insert() {

    <%'外部連携先：選択チェック'%>
   	var frm=document.forms["frmInsert"];
    var idx=frm.elements["selectGaibu_Layer"].selectedIndex;
    if(idx != ""){
       return true;
    }else{
       alert(cfReplaceMessage(MSG_ERR001, '外部連携先'));
       return false;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayerFtp
'*  機能概要    : 外部FTPサーバー送受信設定登録レイヤ表示(ajax)
'*  引数        : 企業CD
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asOpenPopupInsertLayerFtp(xLinkCode, xIdx) {

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
	   , lngLinkCode    	: xLinkCode
	   , intModeFlug		: 1
	   , intMeisaiIdx		: xIdx
	}
	
	// 画面popup
	asDebugShowMap(xDataMap)
	$("#divMain_Insert").load
		(  "../tmfj80/kensakuLoad_meisai.asp"
		  , xDataMap
		  , function(text, status) {
		        asOpenPopupInsertLayerFtp_CallBack(text, status);
                <%'表示初期化処理 '%>
                $("#idMessageBlock_Insert").hide();
		    }
		);
	$("#divMain_Insert").show();
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayerFtp_CallBack
'*  機能概要    : 外部FTPサーバー送受信設定登録レイヤイベント処理(ajax)
'*  引数        : セッション情報、処理結果
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asOpenPopupInsertLayerFtp_CallBack(text, status) {

    asConsoleLog("asOpenPopupMeisaiTestLayer_CallBack");
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		asShowLayer("divInsertLayer");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asInsert_MeisaiFtp
'*  機能概要    : 外部FTPサーバ連携先登録(更新)処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.28  新規作成 by 田中
'*              : Rev 16.9.12  仕入実績DLの定期出力にてエラーとなるバグ対応 by 高木
'************************************************************************
%>
function asInsert_MeisaiFtp() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apInsertParameter = cfCreateParameterObj("frmInsert");
    var xDataMap = apInsertParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_MeisaiFtp");
    $("#hidGaibuNm").val($("#selectGaibu_Layer option:selected").text());
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj80/kensakuAjax_insert.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asInsert_MeisaiFtp");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>){
                    $("#lblGaibuFtp_" + $("#hidMeisaiIdx").val()).text($("#hidGaibuNm").val());
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {return true};
                }
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>){
                    $("#lblGaibuFtp_" + $("#hidMeisaiIdx").val()).text($("#hidGaibuNm").val());
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {return true};
                }
                if (xResult.intResultCode == <% cwStr(P_CON_SETTING_NG) %>){
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {return true};
                }
                asShowMessage_Insert(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                <%End If%>
                asConsoleLog(e, "asInsert_MeisaiFtp");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asDelete_MeisaiFtp
'*  機能概要    : 外部FTPサーバ連携先削除処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asDelete_MeisaiFtp() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apInsertParameter = cfCreateParameterObj("frmInsert");
    var xDataMap = apInsertParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asDelete_MeisaiFtp");
    $("#hidGaibuNm").val($("#selectGaibu_Layer option:selected").text());
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj80/kensakuAjax_delete.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asDelete_MeisaiFtp");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    $("#lblGaibuFtp_" + $("#hidMeisaiIdx").val()).text("");
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {return true};
                }
                asShowMessage_Insert(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                <%End If%>
                asConsoleLog(e, "asDelete_MeisaiFtp");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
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
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
