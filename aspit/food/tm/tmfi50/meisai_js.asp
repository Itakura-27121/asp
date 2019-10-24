<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
	
	If  apstrComType <> CON_TENPO Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)	
	
	End If
	
	'店舗発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	
	
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apUpdateDateFrom;
var apUpdateDateTo;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
			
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

			case "imgCmdSupport":	<%'『マスタ作成支援』（コマンド） '%>
			    <%'処理モードをセット '%>
			    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SUPPORT%>" );
			    frmReload.submit();			    
				break;


			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}

				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai(<%=P_CON_UPDATE_PHASE_UPDATE%>);
				break;
			case "imgUpdateDateFrom_Calender":	<%' 『更新日付(From)』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%' 『更新日付(To)』（カレンダー） '%>
				apUpdateDateTo.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'コード・指定方法 '%>
	$("input[name=intShiteiMethod]").click(asChangeCodeShiteiMethod);
	
	<%'表示初期化処理 '%>
	asInitialize(false);

    //発注支援方式変更時
    $(document).on('change', '.clsShienKubun', function() {
        var xId = $(this).attr('id');
        var xIdx = xId.substring(xId.lastIndexOf('_') + 1);
        
      asjOnChangeHatchuShienHoshiki(xIdx);
    });

    switch (<%=apintDefault_ShoriMode%>) {
    case <%=P_CON_SHORI_MODE_FUKUSHA_COMPLETE%>:
        asToggleDivKensaku(false);
        afShowMessage("<%= MSG_INF022 %>");
         break;
    case <%=P_CON_SHORI_MODE_JISSEKI_COMPLETE%>:
         asToggleDivKensaku(false);
        afShowMessage("<%= MSG_INF003 %>");
         break;
    default:
    }
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	<%'表示制御 '%>
	asChangeCodeShiteiMethod();

	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdSupport]").show();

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
'*  更新履歴    :Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function afValidateInput(){
	
	//G_CON_SHITEI_METHOD_VALUE					= 1		'値指定
	//G_CON_SHITEI_METHOD_RANGE					= 4		'範囲指定
	//G_CON_SHITEI_METHOD_MULTIPLE				= 2		'複数指定⇒今回未使用
	//G_CON_SHITEI_METHOD_PREFIX_SEARCH 		= 3		'前方一致⇒今回未使用
	
	<%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":

		$xObj = $("#strCodeFrom");
		$xObj2 = $("#strCodeTo");
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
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
		break;
	}
	<%'名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strShokuzaiMeisho");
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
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
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
	var xPrototypeCodeShiteiMethod = $("input[name=intShiteiMethod]:checked").val();
	switch (xPrototypeCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
		//値指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
		break;

	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strPrototypeCode").prop("disabled", true).addClass("txtDisabled");
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asMeisaiSearch() {

	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	<%' 検索条件表示用 '%>
    $("#idTenpoMeisho").val($("#idTenpoSelector option:selected").text());
    $("#idShiiresakiMeisho").val($("#idShiiresakiSelector option:selected").text());
    $("#idHattyuBunruiMeisho").val($("#idHacchuBunruiSelector option:selected").text());
    $("#idDaiBunruiMeisho").val($("#idDaiBunruiSelector option:selected").text());
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfi50/meisai_ajax_search.asp"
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
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("idTenpoSelector");

			apMeisaiParameter.addFormDefById("idTenpoMeisho");
			apMeisaiParameter.addFormDefById("rdoSettei");
			apMeisaiParameter.addFormDefById("idShiiresakiMeisho");
			apMeisaiParameter.addFormDefById("idHattyuBunruiMeisho");
			apMeisaiParameter.addFormDefById("idDaiBunruiMeisho");
			apMeisaiParameter.addFormDefById("intShiteiMethod");
			apMeisaiParameter.addFormDefById("strCodeFrom");
			apMeisaiParameter.addFormDefById("strCodeTo");
			apMeisaiParameter.addFormDefById("strShokuzaiMeisho");

			apMeisaiParameter.addFormDefById("idTenpoCd");
			apMeisaiParameter.addFormDefById("idKijunUriageKingaku");
			apMeisaiParameter.addFormDefById("idKijunNissu");

			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
				apMeisaiParameter.addFormDefById("lngTeiryo_" + xIdx);
				apMeisaiParameter.addFormDefById("intShienKubun_" + xIdx);
			}
			
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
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
		
		if (window.console) {
			window.console.log(text);
		}
		
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力項目を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;

    $xObj = $("#idKijunUriageKingaku");
    //必須チェック
	if (!cfValidateIsBlank_jQueryObj($xObj,'基準売上金額')) {
        return false;
	}
    //全角文字から半角文字へ変換
    if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
        return false;
    }
	if (!cfValidateMinus_jQueryObj($xObj)) {
        return false;
	}
	if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
        return false;
	}

	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        switch ($("#intShienKubun_" + xIdx).val()) {
            case "1":   //定量(売上連動)
            case "5":   //定量(固定)
		        <%'定量数：数値チェック(6,0) '%>
		        $xObj = $("#lngTeiryo_" + xIdx);
		        if (!cfValidateIsBlank_jQueryObj($xObj,'定量数')) {
			        return false;
		        }
                //全角文字から半角文字へ変換
                if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
	                return false;
                }		        
		        if (!cfValidateMinus_jQueryObj($xObj)) {
			        return false;
		        }
		        if (!cfValidateIsNumeric2_jQueryObj($xObj, 6, 0)) {
			        return false;
		        }
                break;
            default:
        }
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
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
	//$("img[name=imgCmdDownload]").hide();
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap.KijunUriageKingaku = $("#idKijunUriageKingaku").val();
    xDataMap.KijunNissu = $("#idKijunNissu").val();
	asConsoleLog("パラメータ取得完了");
	
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfi50/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asjOnChangeHatchuShienHoshiki
'*  機能概要    : 発注支援方式変更時処理
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asjOnChangeHatchuShienHoshiki(vid) {
	var xShienKbn = $("#intShienKubun_" + vid).val();
    switch (xShienKbn) {
	case "1": //定量(固定)
	case "5": //定量(売上連動)
		$("#lngTeiryo_" + vid).removeAttr("disabled");
		$("#lngTeiryo_" + vid).removeClass("txtDisabled");
		break;
    default:
		$("#lngTeiryo_" + vid).attr("disabled","disabled");
		$("#lngTeiryo_" + vid).addClass("txtDisabled");
		break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : vPhase(P_CON_UPDATE_PHASE_CHECK:チェック、P_CON_UPDATE_PHASE_UPDATE:更新)
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
%>
function asUpdate_Meisai(vPhase) {
    var xDiv
    if (vPhase == <%=P_CON_UPDATE_PHASE_CHECK %>) {
        xDiv = "#divDummy";
    }else {
	    <%' 明細Div・コマンドボタンを非表示 '%>
	    $("#divMeisai").hide();
	    $("img[name=imgCmdUpdate]").hide();
        xDiv = "#divMeisai";
    }
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap.UpdatePhase = vPhase;
		
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$(xDiv).load
		(  "../tmfi50/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);

            switch (xResult.intUpdatePhase) {
                case <%=P_CON_UPDATE_PHASE_CHECK%>:
//                    if (xResult.intResultCode == <%=P_CON_RESULT_CODE_UPDATE_CHECK_NEED %>) {
                        //定量(売上連動)の設定が店舗内に存在する場合のみ基準売上をチェック
//                        var $xObj;
//                        $xObj = $("#idKijunUriageKingaku");
//                        
//                        //全角文字から半角文字へ変換
//                        if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
//	                        break;
//                        }
//	                    if (!cfValidateMinus_jQueryObj($xObj)) {
//                            break;
//	                    }
//	                    if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
//                            break;
//	                    }
//                    }

//				    if (!confirm(MSG_COMF003)) {
//					    break;
//				    }

                    //実際の更新処理へ
                    asUpdate_Meisai(<%=P_CON_UPDATE_PHASE_UPDATE%>);
                    return;
                    break;
                default:
            }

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
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
