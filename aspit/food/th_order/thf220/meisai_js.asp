<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 18.7.2  No.18_027 「使用日」項目の追加対応 by 松尾
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

var apKensakuParameter;
var apUpdateDateFrom;
var apUpdateDateTo;

$(function(){
	<%'ParameterObj取得 %>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apKensakuParameter.addCookieDef("nameSort");
	<%'DateObj取得 %>
	apUpdateDateFrom = cfCreateDateObj("dateTaishoKikanFrom", "対象期間(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>);
	apUpdateDateTo = cfCreateDateObj("dateTaishoKikanTo", "対象期間(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>);
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").attr("disabled", "true");
		
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdUpload":	            <%'『アップロード』（コマンド）%>
				asDisplayUploadLayer();
				break;
			case "imgCmdUploadHistory":	        <%'『検索実行』（コマンド）%>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 %>
				apKensakuParameter.saveCookie();
				
				<%'入力検索条件を検証する %>
				if (!afValidateInput()) {
					break;
				}
				
				<%'検索実行 %>
				asMeisaiSearch();
				break;
		    case "imgCmdFileLayoutDownload":	<%'ファイルレイアウトダウンロード%>
                <% If apintUseDateUseKubun = "0" Then %>
                    location.href="./disabledUseDateFileFormatCsv/発注ファイルアップロードフォーマット.csv";
		        <% Else %>
                    location.href="./enabledUseDateFileFormatCsv/発注ファイルアップロードフォーマット.csv";
                <% End If %>
				break;
			case "imgUpdateDateFrom_Calender":	<%'『更新日付(From)』（カレンダー） %>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%'『更新日付(To)』（カレンダー） %>
				apUpdateDateTo.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").removeAttr("disabled");
		
	})

	<%'カレンダーの設定 %>
	$("#dateTaishoKikanFrom_Y, #dateTaishoKikanFrom_M, #dateTaishoKikanFrom_D").change(apUpdateDateFrom.setWeekName);
	$("#dateTaishoKikanTo_Y, #dateTaishoKikanTo_M, #dateTaishoKikanTo_D").change(apUpdateDateTo.setWeekName);
	
	<%'表示初期化処理 %>
	asInitialize(false);

    //アップロードレイヤ表示
    asDisplayUploadLayer();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) %>
		frmKensaku.reset();
	}

	<%'クッキー値の適用 %>
    //表示件数
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));

    //表示順
    var jCookieValue_Sort;
    jCookieValue_Sort = csLoadCookie("nameSort", <%=P_CON_SORT_DESC%>);
    $("#idSort_"+jCookieValue_Sort).val([jCookieValue_Sort]);

	<%'表示制御 %>
	apUpdateDateFrom.setWeekName();
	apUpdateDateTo.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
		$("img[name=imgCmdUpload]").show();
		$("img[name=imgCmdUploadHistory]").show();
		$("img[name=imgCmdFileLayoutDownload]").show();
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();

	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function afValidateInput(){
	
	<%'対象期間：日付妥当性チェック・大小比較チェック %>
	var $xFromY = $("#dateTaishoKikanFrom_Y");
	var $xFromM = $("#dateTaishoKikanFrom_M");
	var $xFromD = $("#dateTaishoKikanFrom_D");
	var $xToY = $("#dateTaishoKikanTo_Y");
	var $xToM = $("#dateTaishoKikanTo_M");
	var $xToD = $("#dateTaishoKikanTo_D");
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}
		if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				return false;
			}
		}
	}
	afValidateInput.alertOnce = true;<%'← 後で消してください %>

	return true;
}


<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 %>
	if (vFlg) {
		$("#idSearchLayer").attr("alt","出力条件を非表示にします")
                           .attr("title","出力条件を非表示にします")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>");
						   
	} else {
		$("#idSearchLayer").attr("alt","出力条件を表示します")
                           .attr("title","出力条件を表示します")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>");
	}
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Divをクリア・非表示 %>
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()

	<%'パラメータ取得 %>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf220/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
	});

}
function asMeisaiSearch_success(text, status) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case 0:
            <%' 明細Divを表示 %>
            $("#divMeisai").show();
            //alert('js');
            break;
        case <%=P_CON_MEISAI_NONE%>:
            <%' データ無し %>
            afShowMessage("<%= MSG_INF007 %>");
            break;
        case <%=G_CON_RESULT_CODE_NG%>:
            <%'サーバーエラー%>
            afShowMessage("<%= MSG_ERR057 %>");
            break;
        default:
            <%' タイムアウトエラー %>
            afShowMessage("<%= MSG_ERR001 %>");
            break;
    }
}
function asMeisaiSearch_error(text, status) {
    <%' ajaxエラー %>
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 %>
    $("#divMeisai").html(text);
    $("#divMeisai").show();
    <%Else%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 %>
    if (window.console) {
        window.console.log(text);
    }
    <%End If%>
}
function asMeisaiSearch_complete(text, status) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	<%'入力値を検証する %>
//	if (!afValidateInput_MeisaiSearch()) {
//		return;
//	}
	var xId = "";
	if (vObj != undefined) {
		xId = vObj.id;
	}
	<%'パラメータ取得 %>
	var xMeisaiParameter = cfCreateParameterObj("divMeisai");
	var xDataMap = xMeisaiParameter.getDataMap();

    //パラメータに検索条件を追加
    xDataMap = apKensakuParameter.getDataMap();

	xDataMap["intDisplayCount"] = $("#hidMeisai_DisplayCount").val();

	switch (xId) {
	case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る%>
        xDataMap["intMeisai_PageHoukou"] = 0;
		xDataMap["intCurrentPage"] = 1;
        xDataMap["lngRecordNumber"] = 0;
		break;
	case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る%>
        xDataMap["intMeisai_PageHoukou"] = 2;
		xDataMap["intCurrentPage"] = Number($("#hidMeisai_CurrentPage").val())-1;
        xDataMap["lngRecordNumber"] = $("#hidMeisai_RecordNumber").val();
		break;
	case "intCurrentPage":	            <%'指定ページへ移動%>
        xDataMap["intMeisai_PageHoukou"] = 1;
		xDataMap["intCurrentPage"] = vObj.value;
        xDataMap["lngRecordNumber"] = (Number(xDataMap["intCurrentPage"])-2) * Number($("#hidMeisai_DisplayCount").val());
		break;
	case "imgPageNext_MeisaiSearch":	<%'次ページに進む%>
        xDataMap["intMeisai_PageHoukou"] = 1;
		xDataMap["intCurrentPage"] = Number($("#hidMeisai_CurrentPage").val())+1;
        xDataMap["lngRecordNumber"] = $("#hidMeisai_RecordNumber").val();
		break;
	case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む%>
        xDataMap["intMeisai_PageHoukou"] = 1;
		xDataMap["intCurrentPage"] = $("#hidMaxPage").val();
        xDataMap["lngRecordNumber"] = (Number(xDataMap["intCurrentPage"])-1) * Number($("#hidMeisai_DisplayCount").val());
		break;
	case "intMeisaiDisplayCount":	    <%'表示件数変更%>
        xDataMap["intMeisai_PageHoukou"] = 0;
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplayCount"] = vObj.value;
		break;
	}

	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア・非表示 %>
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf220/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
	});

}

<%
'************************************************************************
'*  JS関数名    : asDisplayUploadLayer
'*  機能概要    : レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asDisplayUploadLayer() {

	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()

	csAspitLoad({
	    selector   : "#idMeisaiTestLayerMeisai"
        ,name       : "asDisplayUploadLayer"
        ,url        : "../thf220/upload_layer_ajax.asp"
        ,data       : ""
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%' レイヤーを表示 %>
            afShowLayer("idMeisaiTestLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー %>
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 %>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%Else%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 %>
            if (window.console) {
                window.console.log(responseText);
            }
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化 %>
            afAjaxWaitHide();
        }
	});

}

var jReload;
function asReload() {

    if ($("#hidReloadFlag").val()=='True') {
        jReload=setTimeout(function(){
            $("#intCurrentPage").change();
        } , 5000);
        $("#divAttentionMessage").show();
    } else {
        clearTimeout(jReload);
    }
}

<%
'************************************************************************
'*	JS関数名    : asUploadHistoryLayer_DownloadFile
'*	機能概要    : バックアップファイル、更新結果ファイルをダウンロードする
'*	引数        : xShoriID   : 処理ID
'*	            : xFileKubun : ファイル区分(1:バックアップファイル、2:更新結果ファイル)
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asUploadHistoryLayer_DownloadFile(xShoriID, xFileKubun) {
	$("#idUploadHistoryLayer_FileDownload_ShoriID").val(xShoriID);
	$("#idUploadHistoryLayer_FileDownload_FileKubun").val(xFileKubun);
	document.frmUploadHistoryLayer_FileDownload.submit();
}


// -->
</script>
<%
End Sub
%>
