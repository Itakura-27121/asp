<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpoSelectHeader_Param("intTenpo2", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
%>

<script type="text/javascript">
<!--

<%     'ﾊﾟｽﾜｰﾄﾞチェック用
    Call csFuncChkSyokuzaiCd()
%>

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
    <%'ParameterObj取得 '%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addFormDefById("txtPassword");
    apKensakuParameter.addFormDefById("hidUpdateAndReSearchFlg");
    apKensakuParameter.addFormDefById("hidUpdateAndReSearchMsg");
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
        case "imgAreaSelect":  <%' 『地域選択へ』ボタン '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgPageBack":    <%'『戻る』'%>
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' ﾊﾟｽﾜｰﾄﾞをクリア '%>
        	$("#txtPassword").val("");
            <%' 検索画面を表示 '%>
        	asToggleDivKensaku(true);
        	$("#imgPageBack").hide();
        	break;
        case "imgSubUpdate":    <%'『更新』'%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(P_CON_MSG_UPDATE_CONFIRM)) {
                break;
            }
            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
	// ==========================================
	// 機能概要: Enterキー押下時処理(PCのみ)
	// ==========================================
	$("#txtPassword").on("keydown", function(e) {
		if (cfIsKeyPressEnter(e)) {
			// Enterキー押下時関数へ
			$("img[name=imgAreaSelect]").click();
			return false;
		}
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
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    
    $("#imgPageBack").hide();
    
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        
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
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput(){
    //同一店舗移行禁止
    if( $("#intTenpo").val() == $("#intTenpo2").val() ){
        alert(P_CON_ERR_ONAJITENPO);
        return false;
    }
    //ﾊﾟｽﾜｰﾄﾞ不正文字チェック
    if( !csFuncChkSyokuzaiCd(document.getElementById("txtPassword"),"パスワード",false) ){
        return false;
    }
    //ﾊﾟｽﾜｰﾄﾞ桁数チェック
    if (!cfValidateHankakuLength_jQueryObj($("#txtPassword"), 16)) {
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
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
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
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    $("#divKensaku_Password").toggle(vFlg);
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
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
        (  "../tif300/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");

            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("txtPassword");
            apMeisaiParameter.addFormDefById("intTenpo");
            apMeisaiParameter.addFormDefById("intTenpo2");
            apMeisaiParameter.addFormDefById("intCurrentPage_Bfr");
            apMeisaiParameter.addFormDefById("intCurrentPage_Aft");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage_Bfr");
            apMeisaiParameter.addFormDefById("hidCurrentPage_Aft");
            apMeisaiParameter.addFormDefById("hidMaxPage_Bfr");
            apMeisaiParameter.addFormDefById("hidMaxPage_Aft");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("intReDisplayKbn");
            apMeisaiParameter.addFormDefById($("#hidFirstRdoId_Bfr").val()); <%'移行前ラジオボタン名'%>
            apMeisaiParameter.addFormDefById($("#hidFirstRdoId_Aft").val()); <%'ラジオボタンは同じnameのどれか１つのid'%>
            apMeisaiParameter.addFormDefById("hidAreaSelect_Bfr");
            apMeisaiParameter.addFormDefById("hidAreaSelect_Aft");
            apMeisaiParameter.addFormDefById("chkKounyuFlg");
            apMeisaiParameter.addFormDefById("chkClaimFlg");
            apMeisaiParameter.addFormDefById("chkBikouFlg");
            apMeisaiParameter.addFormDefById("chkBikou2Flg");
            //更新時使用変数
            apMeisaiParameter.addFormDefById("hidUpdateTenpoMeiBfr");
            apMeisaiParameter.addFormDefById("hidUpdateTenpoMeiAft");
            apMeisaiParameter.addFormDefById("hidUpdateAreaMeiBfr");
            apMeisaiParameter.addFormDefById("hidUpdateAreaMeiAft");
            apMeisaiParameter.addFormDefById("hidUpdateKokyakuKensuBfr");
            apMeisaiParameter.addFormDefById("hidUpdateCurrentPage_Bfr");
            apMeisaiParameter.addFormDefById("hidUpdateCurrentPage_Aft");
            
            asConsoleLog("明細ParameterObjの初期化完了");
			if( $("#hidUpdateAndReSearchFlg").val() == "1" ){
				//CurrentPageをセットし、移行元部分を再表示
				$("#intCurrentPage_Bfr").val($("#hidUpdateCurrentPage_Bfr").val())
				asReDisplay_MeisaiSearch(document.getElementById("intCurrentPage_Bfr"));
				//CurrentPageをセットし、移行先部分を再表示
				$("#intCurrentPage_Aft").val($("#hidUpdateCurrentPage_Aft").val())
				asReDisplay_MeisaiSearch(document.getElementById("intCurrentPage_Aft"));
				//ﾌﾗｸﾞｵﾌ
				$("#hidUpdateAndReSearchFlg").val("0");
				//各移行項目選択のチェックを初期化
				if( $("#hidUpdateAndReSearch_intKounyuFlg").val() == "0"){
					$("#chkKounyuFlg").removeAttr("checked");
				}
				if( $("#hidUpdateAndReSearch_intClaimFlg").val() == "0" ){
					$("#chkClaimFlg").removeAttr("checked");
				}
				if( $("#hidUpdateAndReSearch_intBikouFlg").val() == "0"){
					$("#chkBikouFlg").removeAttr("checked");
				}
				if( $("#hidUpdateAndReSearch_intBikou2Flg").val() == "0"){
					$("#chkBikou2Flg").removeAttr("checked");
				}
				//移行完了メッセージ
				afShowMessage($("#hidUpdateAndReSearchMsg").val());
			}
            break;
        case <% = P_CON_UNMATCHED_PASSWORD %>:
        	<%' ﾊﾟｽﾜｰﾄﾞ不一致Msg '%>
        	afAjaxWaitHide();
        	alert(P_CON_ERR_UNMATCH_PASSWORD);
        	$("#txtPassword").val("");
        	$("#txtPassword").focus();
        	return false;
        case <% = P_CON_YUKOKIGENGIRE_PASSWORD %>:
        	<%' ﾊﾟｽﾜｰﾄﾞ有効期限切れMsg '%>
        	afAjaxWaitHide();
        	alert(P_CON_ERR_YUKOKIGENGIRE_PASSWORD);
        	$("#txtPassword").val("");
        	$("#txtPassword").focus();
        	return false;
        case <% = P_CON_RESULT_CODE_NO_DATA_IKOUMOTO %>:
            <%' 移行元地域データ無し '%>
            afShowMessage("<%= P_CON_ERR_NO_DATA_IKOUMOTO %>");
            break;
        case <% = P_CON_RESULT_CODE_NO_DATA_IKOUSAKI %>:
            <%' 移行先地域データ無し '%>
            afShowMessage("<%= P_CON_ERR_NO_DATA_IKOUSAKI %>");
            break;
        default:
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001 %>");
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
        if (text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 戻るボタン表示 '%>
    $("#imgPageBack").show();
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : afClick_rdoAreaSelect(vIntSenniFlg,vIntAreaCode,vStrTenpoMei,vStrAreaMei)
'*  機能概要    : 地域選択ラジオボタン押下時の処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function afClick_rdoAreaSelect(vIntSenniFlg,vIntAreaCode,vStrTenpoMei,vStrAreaMei,vintKokyakuKensu){
	if( vIntSenniFlg == <% = P_CON_IKOUSAKI_DIV_SENNI %> ){
	    $('#hidAreaSelect_Aft').val(vIntAreaCode);
	    $('#hidUpdateTenpoMeiAft').val(vStrTenpoMei);
	    $('#hidUpdateAreaMeiAft').val(vStrAreaMei);
	}else{
		$('#hidAreaSelect_Bfr').val(vIntAreaCode);
	    $('#hidUpdateTenpoMeiBfr').val(vStrTenpoMei);
	    $('#hidUpdateAreaMeiBfr').val(vStrAreaMei);
	    $('#hidUpdateKokyakuKensuBfr').val(vintKokyakuKensu);
	}
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        //移行元明細部
        case "imgPagePrev2_MeisaiSearch_Bfr":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage_Bfr").val(1);
            break;
        case "imgPagePrev_MeisaiSearch_Bfr":    <%'前ページに戻る'%>
            $("#hidCurrentPage_Bfr").val($("#intCurrentPage_Bfr").val() - 1);
            break;
        case "intCurrentPage_Bfr":              <%'指定ページへ移動'%>
            $("#hidCurrentPage_Bfr").val($("#intCurrentPage_Bfr").val());
            break;
        case "imgPageNext_MeisaiSearch_Bfr":    <%'次ページに進む'%>
            $("#hidCurrentPage_Bfr").val($("#intCurrentPage_Bfr").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch_Bfr":   <%'最終ページに進む'%>
            $("#hidCurrentPage_Bfr").val($("#hidMaxPage_Bfr").val());
            break;
        case "imgPagePrev2_MeisaiSearch_Bfr":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage_Bfr").val(1);
            break;
        //移行先明細部
        case "imgPagePrev2_MeisaiSearch_Aft":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage_Aft").val(1);
            break;
        case "imgPagePrev_MeisaiSearch_Aft":    <%'前ページに戻る'%>
            $("#hidCurrentPage_Aft").val($("#intCurrentPage_Aft").val() - 1);
            break;
        case "intCurrentPage_Aft":              <%'指定ページへ移動'%>
            $("#hidCurrentPage_Aft").val($("#intCurrentPage_Aft").val());
            break;
        case "imgPageNext_MeisaiSearch_Aft":    <%'次ページに進む'%>
            $("#hidCurrentPage_Aft").val($("#intCurrentPage_Aft").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch_Aft":   <%'最終ページに進む'%>
            $("#hidCurrentPage_Aft").val($("#hidMaxPage_Aft").val());
            break;
        case "imgPagePrev2_MeisaiSearch_Aft":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage_Aft").val(1);
            break;
        }
        
        if( $("#strSourceId").val().slice(-3) == "Aft" ){
            $("#intReDisplayKbn").val("<% = P_CON_IKOUSAKI_DIV_SENNI %>");
        }else{
            $("#intReDisplayKbn").val("<% = P_CON_IKOUMOTO_DIV_SENNI %>");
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
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage_" + $("#strSourceId").val().slice(-3)];
    xDataMap["intRdoAreaSelect"] = $("#hidAreaSelect_" + $("#strSourceId").val().slice(-3)).val()
    
	xDataMap["hidUpdateTenpoMeiBfr"] = afAjaxSearch_EscapeSJIS($('#hidUpdateTenpoMeiBfr').val());
	xDataMap["hidUpdateTenpoMeiAft"] = afAjaxSearch_EscapeSJIS($('#hidUpdateTenpoMeiAft').val());
	xDataMap["hidUpdateAreaMeiBfr"] = afAjaxSearch_EscapeSJIS($('#hidUpdateAreaMeiBfr').val());
	xDataMap["hidUpdateAreaMeiAft"] = afAjaxSearch_EscapeSJIS($('#hidUpdateAreaMeiAft').val());
    
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    
    if( $("#strSourceId").val().slice(-3) == "Aft" ){
	    <%' 明細の検索条件部以外をクリア '%>
	    if( $("#hidUpdateAndReSearchFlg").val() == "0" ){
		    $("#divResult_MeisaiSearch_Aft").html("");
		}
	    <%' Ajax実行 '%>
	    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
	    $("#divResult_MeisaiSearch_Aft").load
	        (  "../tif300/kensakuLoad_meisai.asp"
	          , xDataMap
	          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	        );
    }else{
	    <%' 明細の検索条件部以外をクリア '%>
	    if( $("#hidUpdateAndReSearchFlg").val() == "0" ){
		    $("#divResult_MeisaiSearch_Bfr").html("");
	    }
	    <%' Ajax実行 '%>
	    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
	    $("#divResult_MeisaiSearch_Bfr").load
	        (  "../tif300/kensakuLoad_meisai.asp"
	          , xDataMap
	          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	        );
    }
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(明細更新部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput_Insert(){
    //移行元のラジオボタンが選択されているか
    if( $("#hidAreaSelect_Bfr").val() == "" ){
    	alert(P_CON_ERR_NOTSELECT_IKOUMOTO);
    	return false;
    }
    //移行先のラジオボタンが選択されているか
    if( $("#hidAreaSelect_Aft").val() == "" ){
        alert(P_CON_ERR_NOTSELECT_IKOUSAKI);
    	return false;
    }
    //移行元データ件数が1件以上あるか
    if( $("#hidUpdateKokyakuKensuBfr").val() - 0 <= 0 ){
    	alert(P_CON_ERR_NON_DATA_KOKYAKU);
    	return false;
    }
    
    return true;
}
	

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Divを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    
	$("#hidUpdateCurrentPage_Bfr").val($("#hidCurrentPage_Bfr").val());
	$("#hidUpdateCurrentPage_Aft").val($("#hidCurrentPage_Aft").val());
	
	xDataMap["hidUpdateTenpoMeiBfr"] = afAjaxSearch_EscapeSJIS($('#hidUpdateTenpoMeiBfr').val());
	xDataMap["hidUpdateTenpoMeiAft"] = afAjaxSearch_EscapeSJIS($('#hidUpdateTenpoMeiAft').val());
	xDataMap["hidUpdateAreaMeiBfr"] = afAjaxSearch_EscapeSJIS($('#hidUpdateAreaMeiBfr').val());
	xDataMap["hidUpdateAreaMeiAft"] = afAjaxSearch_EscapeSJIS($('#hidUpdateAreaMeiAft').val());
    
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tif300/kensakuAjax_insert.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text).strResultMessage;
                var xintKounyuFlg = $.parseJSON(text).intKounyuFlg;
                var xintClaimFlg  = $.parseJSON(text).intClaimFlg;
                var xintBikouFlg  = $.parseJSON(text).intBikouFlg;
                var xintBikou2Flg = $.parseJSON(text).intBikou2Flg;
                //明細再表示
                $("#hidUpdateAndReSearchFlg").val("1");
                $("#hidUpdateAndReSearchMsg").val(xResult);
                $("#hidUpdateAndReSearch_intKounyuFlg").val(xintKounyuFlg);
                $("#hidUpdateAndReSearch_intClaimFlg").val(xintClaimFlg);
                $("#hidUpdateAndReSearch_intBikouFlg").val(xintBikouFlg);
                $("#hidUpdateAndReSearch_intBikou2Flg").val(xintBikou2Flg);
				asMeisaiSearch();
            } catch (e) {
                asShowMessage("<%= MSG_ERR001%>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<%= MSG_ERR001%>");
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


<%'
'************************************************************************
'*  JS関数名    : afShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************
%>
function afShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
