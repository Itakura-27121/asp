<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmPatternName");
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
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
//				if (!afValidateInput_MeisaiSearch()) {
//					break;
//				}

				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai(<%=P_CON_PATTERN_UPDATE_PHASE_UPDATE%>);
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
				
			case "imgCmdBack":	<%' 『戻る』（ボタン） '%>
			    <%'処理モードをセット '%>
			    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
			    frmReload.submit();
				break;
			case "imgCreateData": <%' 『データ追加』（ボタン）  '%>
	            <%'レイヤ表示 '%>
	            asOpenPopupInsertLayer();
	            break;
	        case "imgInsert_Insert": <%' 新規登録レイヤ・『登録』（ボタン）  '%>
				<%'明細更新実行 '%>
				asUpdate_Meisai(<%=P_CON_PATTERN_UPDATE_PHASE_NEW%>);
	        	break;
	        	
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	
	$("#strPatternName_Insert").keydown(function(e){
		if (cfIsKeyPressEnter(e)) {
		//	$(img[name="imgInsert_Insert"]).click();
			return false;
		}
	});
	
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
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupInsertLayer() {

    <%' レイヤ明細Divをクリア・新規登録メインを表示 '%>
    $("#divMeisai_Insert").html("");
    $("#idMessageBlock_Insert").hide();
    $("#divMain_Insert").show();
    
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#strPatternName_Insert").val("");
    
    cfOpenPopup("divInsertLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
    
    <%'ParameterObj取得'%>
    apInsertParameter = cfCreateParameterObj("frmInsert");
}


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmPatternName.reset();
	}

	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdUpdate]").show();
		$("img[name=imgCmdBack]").show();

		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
	
	//ここで、検索実行と同じイベントを起こす
	asMeisaiSearch();
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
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
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfj70/pattern_ajax_search.asp"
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
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("txtPatternUpdate_Name_" + xIdx);
				apMeisaiParameter.addFormDefById("txtPatternUpdate_Code_" + xIdx);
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
	afAjaxWaitHide();
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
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
	var xMethod = $("#frmPatternName input[name=intShiteiMethod]:checked").val();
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


<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力項目を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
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
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : vPhase(P_CON_PATTERN_UPDATE_PHASE_NEW:新規登録、P_CON_PATTERN_UPDATE_PHASE_UPDATE:更新)
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asUpdate_Meisai(vPhase) {
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
    <%' パラメータ取得 '%>
    if( vPhase == <% = P_CON_PATTERN_UPDATE_PHASE_NEW %> ){
		var xDataMap = apInsertParameter.getDataMap();
	}else{
		var xDataMap = apMeisaiParameter.getDataMap();
	}
    xDataMap.UpdatePhase = vPhase;
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    
    <%' 明細Divを非表示 '%>
    $("#divMain_Insert").hide();
    
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj70/pattern_ajax_update.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asUpdate_Meisai");
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage_Insert(xResult.strResultMessage);
                //再検索
                asMeisaiSearch();
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                <%End If%>
                asConsoleLog(e, "asUpdate_Meisai");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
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
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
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
