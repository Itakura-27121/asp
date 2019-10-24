<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--
var xDataMap;
var xData_SinseiId;         // 申請ID
var xData_HuyoCd;           // 更新Cd
var xData_Kyakka;           // 却下フラグ
var xData_OyaCd;            // 親コード

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				<%'入力チェック %>
				if (!afValidateInput_Kensaku()) {
					break;
				}
				
				<%'明細画面が既に表示されている場合、確認メッセージ %>
				if ($("#hidInputMeisaiModify").val() == 'true') {
				    if (!confirm(MSG_COMF010)) {
				        $("#hidCloseConfirmFlag").val(0);
				        return false;
				        $("#hidInputMeisaiModify").val('false');
				    }
				}
				
				<%'検索実行 %>
	            asOnClick_Kensaku();
				break;

			case "imgCmdKakunin":	// 『確認』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				<%'入力チェック %>
				if (!afValidateInput_Kakunin()) {
					break;
				}

				<%'確認 %>
	            asOnClick_Kakunin();
				break;

			case "imgCmdBack":	// 『戻る』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				<%'戻る %>
	            asOnClick_Back();
				break;

			case "imgCmdKakutei":	// 『確定』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				//確認メッセージ
    			if (!confirm("<%=P_CON_KAKUTEI_CONFIRM %>")){break;}

				<%'確定 %>
	            asOnClick_Kakutei();
				break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	});

	<%'表示初期化処理 %>
	asInitialize(false);

	<%'検索実行 %>
    asOnClick_Kensaku();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>



<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asInitialize(vResetFlg) {
	//現時点で検索機能は未実装
	//asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
	    //現時点で検索機能は未実装
		//$("img[name=imgCmdSearch]").show();
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();
	}
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 %>
	if (vFlg) {
		$("#idSearchLayer").attr("alt","出力条件を非表示にします")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("alt","出力条件を表示します")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Kensaku
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function afValidateInput_Kensaku(){
	
	<%'後から検索部が追加された際のチェック用 %>
	return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Kakunin
'*  機能概要    : 確認時の入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function afValidateInput_Kakunin(){

	for (var xIdx = 0 ;xIdx <= ($("#hidDataListCnt").val()); xIdx++){
	    var xCheckValue = (($('#chkKyakka_' + xIdx).prop('checked')) ? 1: 0);
        if (xCheckValue == '0') {
            if ($('#hidOyaCd_' + xIdx).val() == '<%=P_CON_OYA_OUTSIDE %>') {
                $('#hidOyaCd_' + xIdx).val('');
            }
        
	        <%'付与営業所CDチェック %>
	        if ($('#hidHuyoCd_' + xIdx).val() != "") {
                if (! cfValidateIsBlank_ById('hidOyaCd_' + xIdx, '<%=P_CON_OYA_CHK %>')) {
                    csFocus($('#selOyaCd_' + xIdx));
	                return false;
                }
    	
    	        if ($('#hidHuyoCd_' + xIdx).val() != "") {
	                <%'全角から半角へ変更 %>
	                cfConvertToHankaku_ById('txtHuyoCd_' + xIdx)
	                <%'テキスト入力・必須チェック %>
	                if (! cfValidateIsCode_ById('txtHuyoCd_' + xIdx, 1)) {
		                return false;
	                }
	            }
	        }

	    }

	}
	return true;
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asMeisaiSearch() {
	<%' メッセージDivをクリア・非表示 %>
	$("#spanJyokenMessage").html("");
	<%' 明細Divをクリア・非表示 %>
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()

	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmfh50/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
		switch (text) {
		case "err":
			afShowMessage("<%= MSG_ERR001%>");
			<%' 確認ボタンを非表示 %>
			$("img[name=imgCmdKakunin]").css("display", "none");
			<%' 確定ボタンを非表示 %>
			$("img[name=imgCmdKakutei]").css("display", "none");
			<%' 戻るボタンを非表示 %>
			$("img[name=imgCmdBack]").css("display", "none");
			break;
		case "data_none":
			afShowMessage("<%= MSG_INF007%>");
			<%' 確認ボタンを非表示 %>
			$("img[name=imgCmdKakunin]").css("display", "none");
			<%' 確定ボタンを非表示 %>
			$("img[name=imgCmdKakutei]").css("display", "none");
			<%' 戻るボタンを非表示 %>
			$("img[name=imgCmdBack]").css("display", "none");
			break;
		default:
			<%' 明細Divを表示 %>
			$("#divMeisai").show();
			<%' 確認ボタンを表示 %>
			$("img[name=imgCmdKakunin]").css("display", "block");
			<%' 確定ボタンを非表示 %>
			$("img[name=imgCmdKakutei]").css("display", "none");
			<%' 戻るボタンを非表示 %>
			$("img[name=imgCmdBack]").css("display", "none");
			<%' 明細画面表示フラグをオン %>
			$("#hidInputMeisaiModify").val("true");
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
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
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asKakuninSearch
'*  機能概要    : 確認画面検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asKakuninSearch() {

	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()

	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(xDataMap, "asKakuninSearch")
	$("#divMeisai").load
		(  "../tmfh50/meisai_ajax_kakunin.asp"
		  , xDataMap
		  , function(text, status) {asKakunin_CallBack(text, status);}
		);
}
function asKakunin_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
		switch (text) {
		case "err":
            $("#divMeisai").html("");
			afShowMessage("<%= MSG_ERR001%>");
			<%' 確認ボタンを非表示 %>
			$("img[name=imgCmdKakunin]").css("display", "none");
			break;
		case "data_none":
			<%' 確認ボタンを非表示 %>
			$("img[name=imgCmdKakunin]").css("display", "none");
			<%' 戻るボタンを表示 %>
			$("img[name=imgCmdBack]").css("display", "block");
			break;
		default:
			<%' 明細Divを表示 %>
			$("#divMeisai").show();
			<%' 確認ボタンを非表示 %>
			$("img[name=imgCmdKakunin]").css("display", "none");
			<%' 戻るボタンを表示 %>
			$("img[name=imgCmdBack]").css("display", "block");
			if ($("#hidTaisyoDataCnt").val() > 0){
			    <%' 確定ボタンを表示 %>
			    $("img[name=imgCmdKakutei]").css("display", "block");
			}
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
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
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asOnClick_Kensaku
'*  機能概要    : 検索部押下処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnClick_Kensaku() {
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	// divMeisaiへのAjax呼出(Wk作成を行う)
	xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intWkCreate         : 1
	}
	asMeisaiSearch(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asOnClick_Back
'*  機能概要    : 戻る押下処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnClick_Back() {
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	// divMeisaiへのAjax呼出(Wk作成を行わない)
	xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, strSessionId        : $("#hidSessionId").val()
		, strSakuseiDate      : $("#hidSakuseiDate").val()
		, intWkCreate         : 0
		, intMaxCount         : $("#selMaxCount").val()
	}
	asMeisaiSearch(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asOnClick_Kakunin
'*  機能概要    : 確認画面表示処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnClick_Kakunin() {

    // 画面の値をカンマ編集して変数に格納
    asMeisai_Preserve();

	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	// divMeisaiへのAjax呼出(Wk更新を行う)
	xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, strSessionId        : $("#hidSessionId").val()
		, strSakuseiDate      : $("#hidSakuseiDate").val()
		, strData_SinseiId    : xData_SinseiId
		, strData_HuyoCd      : xData_HuyoCd
		, strData_Kyakka      : xData_Kyakka
		, strData_OyaCd       : xData_OyaCd
		, intWkUpdate         : 1
		, intMaxCount         : $("#hidMaxCount").val()
	}
    asKakuninSearch(xDataMap);

}

<%
'************************************************************************
'*  JS関数名    : asOnClick_Kakutei
'*  機能概要    : 確定処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnClick_Kakutei() {

	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()

	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, strSessionId        : $("#hidSessionId").val()
		, strSakuseiDate      : $("#hidSakuseiDate").val()
	}

	asDebugShowMap(xDataMap, "asOnClick_Kakutei")
	$("#divMeisai").load
		(  "../tmfh50/meisai_ajax_kakutei.asp"
		  , xDataMap
		  , function(text, status) {asKakutei_CallBack(text, status);}
		);
}
function asKakutei_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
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

	<%' 確認ボタンを非表示 %>
	$("img[name=imgCmdKakunin]").css("display", "none");
	<%' 戻るボタンを非表示 %>
	$("img[name=imgCmdBack]").css("display", "none");
	<%' 確定ボタンを非表示 %>
	$("img[name=imgCmdKakutei]").css("display", "none");

	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();

}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj  : ページ遷移アクション起点オブジェクト
'*  　　        : vMode : 検索(0)/確認(1)
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asPageMove(vObj, vMode) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidRcdNumber").val();
	switch (vObj.id) {
	case "imgPagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (-1);
		break;
	case "imgPagePrev":
		xintPageHoukou = 2;
		break;
	case "selPage":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPageNext":
		xintPageHoukou = 1;
		break;
	case "imgPageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * ($("#hidPageMax").val() - 2);
		break;
	}
	
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	if (vMode == '<%=P_CON_SHORI_MODE_MEISAI %>') {
	    // 明細画面表示

		<%'入力チェック %>
		if (!afValidateInput_Kakunin()) {
			return false;
		}

        // 画面の値をカンマ編集して変数に格納
	    asMeisai_Preserve();

	    xDataMap = {
		      strLogName          : "<% = apstrLogName %>"
		    , intPageHoukou       : xintPageHoukou
		    , intMaxCount         : $("#hidMaxCount").val()
		    , lngRcdNumber        : xlngRcdNumber
		    , strSessionId        : $("#hidSessionId").val()
		    , strSakuseiDate      : $("#hidSakuseiDate").val()
		    , strData_SinseiId    : xData_SinseiId
		    , strData_HuyoCd      : xData_HuyoCd
		    , strData_Kyakka      : xData_Kyakka
		    , strData_OyaCd       : xData_OyaCd
		    , intWkCreate         : 0
	    }
	    // divMeisaiへのAjax呼出(Wk作成を行わない)
	    asMeisaiSearch(xDataMap);
	} else {
	    // 更新画面表示
	    xDataMap = {
		      strLogName          : "<% = apstrLogName %>"
		    , intPageHoukou       : xintPageHoukou
		    , intMaxCount         : $("#hidMaxCount").val()
		    , lngRcdNumber        : xlngRcdNumber
		    , strSessionId        : $("#hidSessionId").val()
		    , strSakuseiDate      : $("#hidSakuseiDate").val()
		    , intWkUpdate         : 0
	    }
	    // divMeisaiへのAjax呼出(Wk更新を行わない)
        asKakuninSearch(xDataMap);
	}
}

<%
'************************************************************************
'*  JS関数名    : asOnChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  　　        : vMode : 検索(0)/確認(1)
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnChange_MaxCount(vintMaxCount, vMode) {
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	if (vMode == '<%=P_CON_SHORI_MODE_MEISAI %>') {
	    // 明細画面表示
				
		<%'入力チェック %>
		if (!afValidateInput_Kakunin()) {
			return false;
		}
	    
        // 画面の値をカンマ編集して変数に格納
	    asMeisai_Preserve();
	    
	    // divMeisaiへのAjax呼出(Wk作成を行わない)
	    xDataMap = {
		      strLogName          : "<% = apstrLogName %>"
		    , intPageHoukou       : 0
		    , intMaxCount         : vintMaxCount
		    , lngRcdNumber        : 0
		    , strSessionId        : $("#hidSessionId").val()
		    , strSakuseiDate      : $("#hidSakuseiDate").val()
		    , strData_SinseiId    : xData_SinseiId
		    , strData_HuyoCd      : xData_HuyoCd
		    , strData_Kyakka      : xData_Kyakka
		    , strData_OyaCd       : xData_OyaCd
		    , intWkCreate         : 0
	    }
	    asMeisaiSearch(xDataMap);
	} else {
	    // 更新画面表示
	    xDataMap = {
		      strLogName          : "<% = apstrLogName %>"
		    , intPageHoukou       : 0
		    , intMaxCount         : vintMaxCount
		    , lngRcdNumber        : 0
		    , strSessionId        : $("#hidSessionId").val()
		    , strSakuseiDate      : $("#hidSakuseiDate").val()
		    , intWkUpdate         : 0
	    }
	    // divMeisaiへのAjax呼出(Wk更新を行わない)
        asKakuninSearch(xDataMap);
	}
}

<%
'************************************************************************
'*  JS関数名    : asMeisai_Preserve
'*  機能概要    : 画面の値をカンマ編集して変数に格納
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asMeisai_Preserve() {

	<%' 画面の値をカンマ編集して変数に格納 %>
	xData_SinseiId = '';
	xData_HuyoCd = '';
	xData_Kyakka = '';
	xData_OyaCd = '';
	
	for (var xIdx = 0 ;xIdx <= ($("#hidDataListCnt").val()); xIdx++){
	    if (xIdx != 0) {
	        xData_SinseiId = xData_SinseiId + ',';
	        xData_HuyoCd = xData_HuyoCd + ',';
	        xData_Kyakka = xData_Kyakka + ',';
	        xData_OyaCd = xData_OyaCd + ',';
	    }
	    xData_SinseiId = xData_SinseiId + $('#hidSinseiId_' + xIdx).val();
	    xData_HuyoCd = xData_HuyoCd + $('#hidHuyoCd_' + xIdx).val();
	    xData_Kyakka = xData_Kyakka + (($('#chkKyakka_' + xIdx).prop('checked')) ? 1: 0);
	    xData_OyaCd = xData_OyaCd + $('#hidOyaCd_' + xIdx).val();
	}

}

<%
'************************************************************************
'*  JS関数名    : asOnClick_chkKyakka
'*  機能概要    : 却下チェックボックス押下でテキストの背景色を変更する
'*  引数        : xIdx : 対象インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'************************************************************************
%>
function asOnClick_chkKyakka(xIdx) {
    var xCheckValue = (($('#chkKyakka_' + xIdx).prop('checked')) ? 1: 0);
    if (xCheckValue == '0') {
        $('#txtHuyoCd_' + xIdx).prop("disabled", false).removeClass("txtDisabled");
        $('#selOyaCd_' + xIdx).prop("disabled", false);

    } else {
        $('#txtHuyoCd_' + xIdx).prop("disabled", true).addClass("txtDisabled");
        $('#selOyaCd_' + xIdx).prop("disabled", true);
    }
}// -->
</script>
<%
End Sub
%>
