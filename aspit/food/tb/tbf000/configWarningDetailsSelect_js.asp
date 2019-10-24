<!-- configWarningDetailsSelect_js.asp -->
<%
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetailsSelect_js.asp
'*  機能概要	: 勤怠ポータル（警告詳細選択）
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>

<%
Sub asConfigWarningDetailsSelectJavascript()
'************************************************************************
'*  関数名		: Sub asConfigWarningDetailsSelectJavascript() 
'*  機能概要	: 警告詳細選択画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 新規作成 by 藤本
'************************************************************************
	
	'部署セレクトJavascript読み込み
	Call csIncludeGyotaiSelectHeader()
	'企業セレクトJavascript読み込み
	Call csIncludeKigyoSelectHeader()
%>
<script src="../../../food/common_t/js_ajax_escape.js"></script>

<script type="text/javascript">
<!--

<%
Call csFuncToHankaku()
Call csFuncChkSQL()
Call csFuncChkLength()
Call csFuncIsNumeric2()
%>

var apMeisaiParameter;

$(function(){

	//-- ParameterObj取得
	apMeisaiParameter = cfCreateParameterObj();
	
    //-- 初期表示処理実行
    afInitialDisplay();
    
	// 出力条件指定ボタン押下時処理
	$("#idSearchLayer").click(function(){
		asjToggleSearchLayer($("#idConfigWaningDetailsSelectMain").css("display") !== "block");
	});
	
	// 検索ボタン押下時処理
	$("#imgSubSearch").click(function(){
		asMeisaiSearch();
	});
	
	//-- 警告ボタン表示制御
	<% if Trim(CStr(request("hidConfig_WarningFlg"))) = "1" then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>);
	<% end if %>

	//もし戻るボタン後の遷移であれば、検索処理を行った後の状態にする
	if( $("#hidReturnWarningDetailSelectToConfigSenniFlag").val() == "1" ){
		$("#intCurrentPage").val($("#hidReturnIntCurrentPage").val())
		asMeisaiSearch_CallBack("","success");
		asReDisplay_MeisaiSearch(document.getElementById("intCurrentPage"));
		$("#hidReturnWarningDetailSelectToConfigSenniFlag").val("0")
	}
})

/*
	画面の初期表示処理
*/	
function afInitialDisplay() {
	$("img[name=imgCmdUpdate]").hide();
	asChangeTenpoCodeShiteiMethod();
}



<%'
'************************************************************************
'*  JS関数名    : asjToggleSearchLayer
'*  機能概要    : 出力条件指定ボタン押下時処理
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function asjToggleSearchLayer(vFlg) {
	$("#idConfigWaningDetailsSelectMain").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$(".divMessageHtmlBlock").html("");
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
	} else {
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}
}



/*
	入力リセットボタン押下時処理
*/
function afClickResetButton() {
	// フォーム値のリセット
	frmConfigWaningDetailsSelect.reset();
	asChangeTenpoCodeShiteiMethod();
}


/*
	検索ボタン押下時処理
*/
function asMeisaiSearch() {
	<%'一番上にスクロールさせる '%>
	$(window).scrollTop(0);
	
    <%'入力検索条件を検証する '%>
    if (!afValidateInput()) {
        return false;
    }
	
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("#idCommonMessageBlock").hide();
	$("img[name=imgCmdUpdate]").hide();

	// Wait画像表示
	$("#Ajax_divWait").show();

	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= 100000%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbf000/configWarningDetailsSelect_SearchAjax.asp"
		  , {   selSearch_DispMaxCnt		: $("#selSearch_DispMaxCnt").val() 
		      , idGyotaiSelector			: $("#idGyotaiSelector").val()
		      , idKigyoSelector				: $("#idKigyoSelector").val()
		      , idSelect_KigyoName			: afAjaxSearch_EscapeSJIS($("#idKigyoSelector :selected").text())
		      , txtSearch_TenpoCodeFrom		: $("#txtSearch_TenpoCodeFrom").val() 
		      , txtSearch_TenpoCodeTo		: $("#txtSearch_TenpoCodeTo").val() 
		      , rdoSearch_TenpoCodeType		: $("input[name=rdoSearch_TenpoCodeType]:checked").val() 
		      , txtSearch_TenpoName			: afAjaxSearch_EscapeSJIS($("#txtSearch_TenpoName").val())
		      , rdoSearch_TenpoNameType		: $("input[name=rdoSearch_TenpoNameType]:checked").val()
		      , hidKitenDay 				: $("#hidKitenDay").val()
		      , idSelect_Common_Mode 		: $("#idSelect_Common_Mode").val()
		      , idSelect_Common_LogonKigyoCd : $("#idSelect_Common_LogonKigyoCd").val()
		      , idSelect_Common_LogonUserId : $("#idSelect_Common_LogonUserId").val()
		      , idSelect_Common_TenpoKubun 	: $("#idSelect_Common_TenpoKubun").val()
		      , idSelect_Common_KitenDay 	: $("#idSelect_Common_KitenDay").val()
		      , idSelect_Common_LogonTenpoCd : $("#idSelect_Common_LogonTenpoCd").val() }
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	
	if( $("#DetailsDispLinKClickedFlg").val() == "1" ){
		//form値をsubmit用のformへ移す
		<% If( apstrLogName <> "TBF001" )Then %>
			frmSubmitWarningDetailsHidden.idGyotaiSelector.value			= frmConfigWaningDetailsSelect.idGyotaiSelector.value
		<% Else %>
			frmSubmitWarningDetailsHidden.hidKigyoCd.value					= frmConfigWaningDetailsSelect.idKigyoSelector.value
			frmSubmitWarningDetailsHidden.idGyotaiSelector.value			= 0
		<% End If %>
		frmSubmitWarningDetailsHidden.txtSearch_TenpoCodeFrom.value		= frmConfigWaningDetailsSelect.txtSearch_TenpoCodeFrom.value
		frmSubmitWarningDetailsHidden.txtSearch_TenpoCodeTo.value		= frmConfigWaningDetailsSelect.txtSearch_TenpoCodeTo.value
		frmSubmitWarningDetailsHidden.rdoSearch_TenpoCodeType.value		= $("#frmConfigWaningDetailsSelect input[name=rdoSearch_TenpoCodeType]:checked").val()
		frmSubmitWarningDetailsHidden.txtSearch_TenpoName.value			= frmConfigWaningDetailsSelect.txtSearch_TenpoName.value
		frmSubmitWarningDetailsHidden.rdoSearch_TenpoNameType.value		= $("#frmConfigWaningDetailsSelect input[name=rdoSearch_TenpoNameType]:checked").val()
		frmSubmitWarningDetailsHidden.strWorkCreateDate.value			= $("#strWorkCreateDate").val()
		frmSubmitWarningDetailsHidden.intCurrentPage.value				= frmConfigWaningDetailsSelect.intCurrentPage.value
		frmSubmitWarningDetailsHidden.hidKigyoCd.value					= $("#lngSetteiKigyoCd_" + $("#DetailsDispLinKClickedObjId").val().substring($("#DetailsDispLinKClickedObjId").val().indexOf("_")+1)).val()
		frmSubmitWarningDetailsHidden.hidPatternCD.value				= $("#lngPatternCd_" + $("#DetailsDispLinKClickedObjId").val().substring($("#DetailsDispLinKClickedObjId").val().indexOf("_")+1)).val()
		frmSubmitWarningDetailsHidden.selSearch_DispMaxCnt.value		= $("#intMeisaiDisplayCount").val()
		frmSubmitWarningDetailsHidden.hidWarningDetailSelectToConfigSenniFlag.value = "1"

		frmSubmitWarningDetailsHidden.submit();
	}
	
	if( $("#idSelect_KigyoName").text() == ""){
		$("#idSelect_KigyoName").text($("#idKigyoSelector :selected").text());
	}
	
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			if( $("#DetailsDispLinKClickedFlg").val() != "1" ){
				$("#divMeisai").show();
			}
			$("img[name=imgCmdUpdate]").show();
			<%'明細ParameterObjの初期化 '%>
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("hidSelect_KigyoName");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				if( $("#selRodoJikanKeikokuKubun_" + xIdx).val() != undefined ){
					apMeisaiParameter.addFormDefById("selRodoJikanKeikokuKubun_" + xIdx);
					apMeisaiParameter.addFormDefById("lngTenpoCd_" + xIdx);
					apMeisaiParameter.addFormDefById("lngGyotaiCd_" + xIdx);
					apMeisaiParameter.addFormDefById("intSelectChangeFlg_" + xIdx);
				}
			}
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		case <% = P_CON_RESULT_CODE_NO_PATTERN %>:
			<%' 企業変形詳細ﾊﾟﾀｰﾝなし'%>
			afShowMessage("<%= P_CON_MSG_NO_PATTERN %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asjToggleSearchLayer(false);
	$("#Ajax_divWait").hide();

}




<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	$("#Ajax_divWait").show();
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= 100000%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbf000/configWarningDetailsSelect_SearchAjax.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}



<%'
'************************************************************************
'*  JS関数名    : afClickUpdate
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function afClickUpdate() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	$("#Ajax_divWait").show()
	<%' パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$.ajaxSetup({timeout:<%= 100000%>, type:"POST"});
	$("#divMeisai").load
		(  "../tbf000/configWarningDetailsSelect_UpdateAjax.asp"
		  , xDataMap
		  , function(text, status) {afClickUpdate_CallBack(text, status);}
		);
}
function afClickUpdate_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			afShowMessage(xResult.strResultMessage);
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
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
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asjToggleSearchLayer(false);
	$("#divMeisai").hide();
	$("#Ajax_divWait").hide();
}



<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本 
'************************************************************************
%>
function afValidateInput(){
    
    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("input[name=rdoSearch_TenpoCodeType]:checked").val();

    $xObj = $("#txtSearch_TenpoCodeFrom");
    $xObj2 = $("#txtSearch_TenpoCodeTo");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsCode_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
        return false;
    }
    if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
        cfValidateSQL_jQueryObj($xObj2);
        if (!cfValidateIsCode_jQueryObj($xObj2)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
            return false;
        }
        if ($xObj.val() != "" && $xObj2.val() != "") {
            if ($xObj.val() > $xObj2.val()) {
                alert("コードの範囲指定が誤っています");
                $xObj.focus();
                return false;
            }
        }
    } else {
        $xObj2.val("");
    }
    
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
//	$xObj = $("#txtSearch_TenpoName");
//	cfValidateSQL_jQueryObj($xObj);
//	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
//	    return false;
//	}
	//チェックのアラート内容に「(全角文字の文字数は２で数える)」を入れるため、こちらの関数を使用
	if( !csFuncChkLength(document.getElementById("txtSearch_TenpoName"),50) ){
		return false;
	}
	csFuncChkSQL(document.getElementById("txtSearch_TenpoName"))

    return true;
}


/**
 *機能概要：設定パターン検索画面の選択処理
 *
 * @param xKigyoCd		企業CD
 * @param xPatternCD	ﾊﾟﾀｰﾝCD
 * @param xName			名称
 * @param xSearchMode	表示モード
 * @param xShoriMode	処理モード(0:新規作成、1:更新)
 */
function asjChoicePattern(xKigyoCd, xPatternCD, xName, xSearchMode, xShoriMode) {

	$("#hidDispMode").val(xSearchMode);
	$("#hidKigyoCd").val(xKigyoCd);
	$("#hidPatternCD").val(xPatternCD);
	$("#hidName").val(xName);
	$("#hidShoriMode").val(xShoriMode);

	frmReload.submit()
}

function afPopupSetWorkTime_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idSetWorkTimeLayer");
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
}


<%'
'************************************************************************
'*  JS関数名    : asChangeTenpoCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function asChangeTenpoCodeShiteiMethod() {
	var xSearch_CodeType = $("input[name=rdoSearch_TenpoCodeType]:checked").val();
	switch (xSearch_CodeType) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
		//値指定
		$("#txtSearch_TenpoCodeTo").prop("disabled", true).addClass("txtDisabled");
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#txtSearch_TenpoCodeTo").prop("disabled", false).removeClass("txtDisabled");
		break;
	}
}



<%'
'************************************************************************
'*  JS関数名    : asDetailsDispLinKClick
'*  機能概要    : 警告詳細ﾊﾟﾀｰﾝのジー準拠詳細リンク押下時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function asDetailsDispLinKClick(vObj) {
	$("#DetailsDispLinKClickedFlg").val("1")
	$("#DetailsDispLinKClickedObjId").val(vObj.id)
	asReDisplay_MeisaiSearch(document.getElementById("intCurrentPage"));
}



<%'
'************************************************************************
'*  JS関数名    : asPatternSelectTitleLblClick
'*  機能概要    : 「警告詳細ﾊﾟﾀｰﾝ選択」タイトル部分のリンク（ジーログインのみ）押下時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function asPatternSelectTitleLblClick() {
    // ポップアップ表示
    cfOpenPopup("divPatternSelectSetumeiPopUpArea");
    // ajax設定
    $.ajaxSetup({ timeout: 10000, type: "GET" });
    $("#divPatternSelectSetumeiPopUpArea").load
		("./configWarningDetailsSelect_PopUpMsgAjax.asp"
		 , function(text, status) { asjOnclick_CallBack(text, status); }
		);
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
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.10.27 新規作成 by 藤本
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").show();
	$("#Ajax_divWait").hide();
}

/*
	レイヤーを表示する
    引数: vLayerId : レイヤーのID
*/
function afShowLayer(vLayerId) {
	cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
// -->
</script>
<%
End Sub
%>
