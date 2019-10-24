<!-- support_js_fukusha.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Support_Fukusha()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Support_Fukusha() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	'--------------------------------------------------
	' パターン設定画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If  apstrComType <> CON_TENPO Then
		'店舗セレクトボックスを利用
		Call asIncludeTenpoSelectHeader_Param("idTenpoSelector_FukushaMoto", apblnConst_DebugMode)
	    
	    '店舗セレクトボックスを利用（複写先用）
	    Call asIncludeTenpoSelectHeader_Param("idTenpoSelector_FukushaSaki", apblnConst_DebugMode)
	End If
	
	
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku_Fukusha");
	apMeisaiParameter = cfCreateParameterObj();

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
	
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			
	        //------------------------------------
	        //     STEP1
	        //------------------------------------				
			case "imgCopy":	// 『複写』（ボタン）
		        asStepImageChange_Fukusha(2);
			    $("#divStep5_Jisseki").html("");
			    break;

	        //------------------------------------
	        //     STEP2
	        //------------------------------------
	        case "imgFukushaMotoTenpoKakutei":	// 『複写元店舗確定』（ボタン）
	            asStepImageChange_Fukusha(3);
                break;
	            
	        //------------------------------------
	        //     STEP3
	        //------------------------------------
	        case "imgFukushaSakiTenpoKakutei":	// 『複写先店舗確定』（ボタン）
                //入力チェック
                if (!afValidateInput_FukushaSakiTenpoKakutei()) {
                    return;
                }
	            asStepImageChange_Fukusha(4);
	            //Ajax処理
                $("#divStep5_Fukusha").html("");
                $("#divStep4_Fukusha").html("");
				asFukushaSakiTenpoKakutei('dummy');
	            break;
	        //------------------------------------
	        //     STEP4
	        //------------------------------------
	        case "imgFukushaNaiyoHyouji":	    // 『複写内容表示』（ボタン）
	            //Ajax処理
                $("#divStep5_Fukusha").html("");
				asFukushaNaiyoHyouji();
	            break;
	        case "imgFukushaJikkou":	        // 『複写実行』（ボタン）
	            //Ajax処理
				asFukushaJikkou();
	            break;
	        case "imgFukushaSakiTenpoZensentaku":       // 『複写先店舗全選択』（ボタン）
	            $(".clsChkFukusha").prop("checked", true );
	            break;
	        case "imgFukushaSakiTenpoZensentakuKaijo":  // 『複写先店舗全選択解除』（ボタン）
	            $(".clsChkFukusha").prop("checked", false );
	            break;
	        //------------------------------------
	        //     STEP5
	        //------------------------------------	        
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				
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

		}
	})
	//---------------------------------------------------
	// 食材名称リンク押下時
	//---------------------------------------------------
	$(document).on("click", ".forLinkText_tmfi50", function() {
        asShowLayerFoodUnavailableTenpoList($(this));
    })
	//---------------------------------------------------
	// 食材使用不可店舗リスト内閉じるボタン押下時
	//---------------------------------------------------
	$(document).on("click", ".PopupCloser", function() {
	    cfClosePopup();
	})
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>
<%
'************************************************************************
'*	JS関数名    : asStepImageChange_Fukusha
'*	機能概要    : ステップ画像・ボタン表示非表示を切り替え
'*	引数        : vFlg      ：ステップ数
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asStepImageChange_Fukusha(vFlg) {
    switch(vFlg) {
        case 1:     //ステップ1
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_ON%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_DEFAULT_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_DEFAULT_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "none");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'block';
            document.getElementById('divFukusha').style.display = 'none';
            
            $("#intStepMode").val(1);
            break;
        case 2:     //ステップ2
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_ON%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            
            document.getElementById('divStep2_Fukusha').style.display = 'block';
            document.getElementById('divStep3_Fukusha').style.display = 'none';
            document.getElementById('divStep4_Fukusha').style.display = 'none';
            document.getElementById('divStep5_Fukusha').style.display = 'none';
            $("#intStepMode").val(2);
            break;
        case 3:     //ステップ3
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_ON%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            
            document.getElementById('divStep2_Fukusha').style.display = 'none';
            document.getElementById('divStep3_Fukusha').style.display = 'block';
            document.getElementById('divStep4_Fukusha').style.display = 'none';
            document.getElementById('divStep5_Fukusha').style.display = 'none';
            $("#intStepMode").val(3);
            break;
         case 4:     //ステップ4
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_ON%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            
            document.getElementById('divStep2_Fukusha').style.display = 'none';
            document.getElementById('divStep3_Fukusha').style.display = 'none';
            document.getElementById('divStep4_Fukusha').style.display = 'block';
            document.getElementById('divStep5_Fukusha').style.display = 'none'; 
            $("#intStepMode").val(4);      
         
            break;
         case 5:     //ステップ5

            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_ON%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "block");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            
            document.getElementById('divStep2_Fukusha').style.display = 'none';
            document.getElementById('divStep3_Fukusha').style.display = 'none';
            document.getElementById('divStep4_Fukusha').style.display = 'none';
            document.getElementById('divStep5_Fukusha').style.display = 'block';
            $("#intStepMode").val(5);
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asFukushaSakiTenpoKakutei
'*  機能概要    : 複写先店舗確定(ajax)
'*  引数        : vObj:ページ遷移制御用
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asFukushaSakiTenpoKakutei(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber;
    var xPageMoveFlag;

    //【ページ遷移制御】
    xlngRcdNumber = $("#hidMeisai_RcdNumber").val();
	switch (vObj.id) {
	case "imgPrevData":
		xintPageHoukou = 2;
		break;
	case "selSearchShain_DispMaxCnt":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#idFukushaSakiTenpoDisplayCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgNextData":
		xintPageHoukou = 1;
		break;
	}

    xPageMoveFlag = 0;
    if ($("#idhidFukushaSakiTenpoCdCSV").val() != undefined) {
        //ページ遷移時
        xPageMoveFlag = 1;

        //チェックボックスのチェック状態をhiddenに入れる
        asSetCheckSetting();
    }

	<%' 明細Div・コマンドボタンを非表示 '%>
//	$("#divStep4_Fukusha").hide();
//	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	$("#intShoriMode").val(<% = P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei %>);
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.strFukushaMotoTenpoMeisho = afAjaxSearch_EscapeSJIS($("#idTenpoSelector_FukushaMoto option:selected").text());  //複写元店舗名称
    xDataMap.intMeisai_MaxCount = $("#idFukushaSakiTenpoDisplayCount").val();
    xDataMap.intMeisai_PageHoukou = xintPageHoukou;
    xDataMap.lngMeisai_RcdNumber = xlngRcdNumber;
    xDataMap.intDisplayCount = $("#idFukushaSakiTenpoDisplayCount").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.intPageMoveFlag = xPageMoveFlag;
	asDebugShowMap(xDataMap, "asFukushaSakiTenpoKakutei")
	
	<%' 明細Divをクリア '%>
	$("#divStep4_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep4_Fukusha").load
		(  "../tmfi50/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaSakiTenpoKakutei_CallBack(text, status);}
		);
	//asFukushaSakiTenpoKakutei.alertOnce = true;<%'← 後で消してください '%>
}
function asFukushaSakiTenpoKakutei_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {
		    switch ($("#hidMeisaiSearchResult").val() - 0) {
		    case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			    break;
		    case <% = P_CON_RESULT_CODE_NO_DATA_SHOKUZAIKANRISETTEI %>:
			    <%' データ無し '%>
			    break;
		    default:
			    <%' エラー '%>
			    break;
		    }
		}else{
		    <%' ajaxエラー '%>
		    //afShowMessage("<%= MSG_ERR001%>");
		    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}

	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	//asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asSetCheckSetting
'*  機能概要    : チェック状態を保持
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asSetCheckSetting() {
    var xArrayTenpoCD = $("#idhidFukushaSakiTenpoCdCSV").val().split(",");

    $(".clsChkFukusha").each(function(){
        if ($(this).prop("checked")) {
            //チェックONの場合
            if ($.inArray($(this).val(), xArrayTenpoCD) == -1) {
                //チェック済店舗に無い場合は追加する
                xArrayTenpoCD.push($(this).val());
            }
        } else {
            //チェックOFFの場合
            var xTempIdx = $.inArray($(this).val(), xArrayTenpoCD);
            if (xTempIdx != -1) {
                //チェック済店舗に有る場合は削除する
                xArrayTenpoCD.splice(xTempIdx,1);
            }
        }
    });

    $("#idhidFukushaSakiTenpoCdCSV").val(xArrayTenpoCD);
    
    //1文字目が,の場合、取り除く
    var xTemp = $("#idhidFukushaSakiTenpoCdCSV").val();
    if (xTemp.indexOf(',') == 0 ) {
        $("#idhidFukushaSakiTenpoCdCSV").val(xTemp.substring(1));
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_FukushaSakiTenpoKakutei
'*  機能概要    : 入力項目を検証する(複写先店舗確定押下時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function afValidateInput_FukushaSakiTenpoKakutei() {

	// 複写先店舗名必須チェック
	if ($("#idTenpoSelector_FukushaSaki").val() == null){
		alert(cfReplaceMessage(MSG_ERR001, '複写先店舗名'));
		return false;
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asFukushaNaiyoHyouji
'*  機能概要    : 複写内容表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asFukushaNaiyoHyouji() {

    //チェックボックスのチェック状態をhiddenに入れる
    asSetCheckSetting();

    //入力チェック
    if (!afValidateInput_Step4()) {
        return false;
    }

	<%' 明細Div・コマンドボタンを非表示 '%>
//	$("#divStep5_Fukusha").hide();
//	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	$("#intShoriMode").val(<% = P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji %>);

	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.strFukushaMotoTenpoMeisho = afAjaxSearch_EscapeSJIS($("#idTenpoSelector_FukushaMoto option:selected").text());  //複写元店舗名称
    xDataMap.KijunNissu = $("#idFukushaMotoKijunNissu").val();
    xDataMap.KijunUriageKingaku = $("#idFukushaMotoKijunUriageKingaku").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
	asDebugShowMap(xDataMap, "asFukushaNaiyoHyouji")
	
	<%' 明細Divをクリア '%>
	$("#divStep5_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfi50/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaNaiyoHyouji_CallBack(text, status);}
		);
	//asFukushaNaiyoHyouji.alertOnce = true;<%'← 後で消してください '%>
}
function asFukushaNaiyoHyouji_CallBack(text, status) {
//    alert(status);
//    alert(text);
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {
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
//			    apMeisaiParameter.addFormDefById("idTenpoSelector");

//			    apMeisaiParameter.addFormDefById("idTenpoMeisho");
//			    apMeisaiParameter.addFormDefById("rdoSettei");
//			    apMeisaiParameter.addFormDefById("idShiiresakiMeisho");
//			    apMeisaiParameter.addFormDefById("idHattyuBunruiMeisho");
//			    apMeisaiParameter.addFormDefById("idDaiBunruiMeisho");
//			    apMeisaiParameter.addFormDefById("intShiteiMethod");
//			    apMeisaiParameter.addFormDefById("strCodeFrom");
//			    apMeisaiParameter.addFormDefById("strCodeTo");
//			    apMeisaiParameter.addFormDefById("strShokuzaiMeisho");

//			    apMeisaiParameter.addFormDefById("idTenpoCd");
//			    apMeisaiParameter.addFormDefById("idKijunUriageKingaku");
//			    apMeisaiParameter.addFormDefById("idKijunNissu");

			    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			
			    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				    apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
				    apMeisaiParameter.addFormDefById("lngTeiryo_" + xIdx);
				    apMeisaiParameter.addFormDefById("intShienKubun_" + xIdx);
			    }
			
			    asConsoleLog("明細ParameterObjの初期化完了");

                asStepImageChange_Fukusha(5);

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
		}else{
		    <%' ajaxエラー '%>
		    afShowMessage("<%= MSG_ERR001%>");
		    <%If apblnConst_DebugMode Then%>
		    <%'エラー内容を明細部に表示 '%>
		    $("#divStep5_Fukusha").html(text);
		    $("#divStep5_Fukusha").show();
		    <%End If%>

		    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}

	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	//asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asFukushaJikkou
'*  機能概要    : 複写実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asFukushaJikkou() {

    //チェックボックスのチェック状態をhiddenに入れる
    asSetCheckSetting();

    //入力チェック
    if (!afValidateInput_Step4()) {
        return false;
    }

    //複写してよろしいですか？
	if (!confirm("<%=MSG_COMF005%>")) {
		return false;
	}

	<%' 明細Div・コマンドボタンを非表示 '%>
//	$("#divStep5_Fukusha").hide();
//	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	$("#intShoriMode").val(<% = P_CON_FUKUSHA_MODE_FukushaJikkou %>);

	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.KijunNissu = $("#idFukushaMotoKijunNissu").val();
    xDataMap.KijunUriageKingaku = $("#idFukushaMotoKijunUriageKingaku").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
	asDebugShowMap(xDataMap, "asFukushaJikkou")
	
	<%' 明細Divをクリア '%>
//	$("#divStep5_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfi50/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaJikkou_CallBack(text, status);}
		);
	//asFukushaJikkou.alertOnce = true;<%'← 後で消してください '%>
}
function asFukushaJikkou_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {
		   // switch ($("#hidMeisaiSearchResult").val() - 0) {
		    switch ($("#hidMeisaiUpdateResult").val() - 0) {
		    case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
                //通常画面に戻り複写完了メッセージを表示
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_FUKUSHA_COMPLETE%>");
				frmReload.submit();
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
		}else{
		    <%' ajaxエラー '%>
		    afShowMessage("<%= MSG_ERR001%>");
		    <%If apblnConst_DebugMode Then%>
		    <%'エラー内容を明細部に表示 '%>
//		    $("#divStep5_Fukusha").html(text);
//		    $("#divStep5_Fukusha").show();
		    <%End If%>

		    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}

	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	//asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Step4
'*  機能概要    : 入力項目を検証する(Step4(複写内容表示、複写実行))
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function afValidateInput_Step4() {

	// 複写先が1件以上選択されていることをチェック
	if ($("#idhidFukushaSakiTenpoCdCSV").val() == ''){
		alert(MSG_ERR008_1);
		return false;
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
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
//	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	//$("img[name=imgCmdDownload]").hide();
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

    //チェックボックスのチェック状態をhiddenに入れる
    asSetCheckSetting();
	
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	
	var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap.intShoriMode = <%=P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji%>
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap.KijunUriageKingaku = $("#idKijunUriageKingaku").val();
    xDataMap.KijunNissu = $("#idKijunNissu").val();
    xDataMap.strFukushaMotoTenpoMeisho = afAjaxSearch_EscapeSJIS($("#idTenpoSelector_FukushaMoto option:selected").text());  //複写元店舗名称
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.idTenpoSelector_FukushaMoto = $("#idTenpoSelector_FukushaMoto").val();
	asConsoleLog("パラメータ取得完了");
	
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
//	$("#divMeisai").html("");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfi50/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaNaiyoHyouji_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力項目を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	
    $xObj = $("#idKijunUriageKingaku");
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
'*  引数        : vPhase(P_CON_UPDATE_PHASE_CHECK:チェック、P_CON_UPDATE_PHASE_UPDATE:更新)
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asUpdate_Meisai(vPhase) {
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap.intShoriMode = <%=P_CON_FUKUSHA_MODE_Koushin%>
    xDataMap.idTenpoSelector_FukushaMoto = $("#idTenpoSelector_FukushaMoto").val();
    xDataMap.strWorkCreateDate = $("#strWorkCreateDate").val();
    xDataMap.KijunUriageKingaku = $("#idKijunUriageKingaku").val();
    xDataMap.KijunNissu = $("#idKijunNissu").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.UpdatePhase = vPhase;
		
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$("#divDummy").load
		(  "../tmfi50/support_ajax_fukusha.asp"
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
            switch ($("#hidUpdatePhase").val() - 0) {
               /*
                case <%=P_CON_UPDATE_PHASE_CHECK%>:
                
                    if ($("#hidMeisaiUpdateResult").val() - 0 == <%=P_CON_RESULT_CODE_UPDATE_CHECK_NEED %>) {
                        //定量(売上連動)の設定が店舗内に存在する場合のみ基準売上をチェック
                        var $xObj;
                        $xObj = $("#idKijunUriageKingaku");
		                if (!cfValidateIsBlank_jQueryObj($xObj,'基準売上金額')) {
                            break;
		                }
                        //全角文字から半角文字へ変換
                        if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
	                        break;
                        }			                
	                    if (!cfValidateMinus_jQueryObj($xObj)) {
                            break;
	                    }
	                    if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
                            break;
	                    }
                    }

				    if (!confirm(MSG_COMF003)) {
					    break;
				    }

                    //実際の更新処理へ
                    asUpdate_Meisai(<%=P_CON_UPDATE_PHASE_UPDATE%>);
                    return;
                    break;
                    */
                case <%=P_CON_UPDATE_PHASE_UPDATE%>:
                    //通常画面に戻り複写完了メッセージを表示
				    $("#hidShoriMode").val("<%= P_CON_SHORI_MODE_FUKUSHA_COMPLETE%>");
				    frmReload.submit();
                default:
            }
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
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asShowLayerFoodUnavailableTenpoList
'*	機能概要    : OB設定(追加)押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
%>
function asShowLayerFoodUnavailableTenpoList(vObj) {
    var xShokuzaiCD;    //企業食材CD
    var xShokuzaiMeisho;//企業食材名称

    xShokuzaiCD     = vObj.attr("id");
    xShokuzaiMeisho = vObj.text();

    //レイヤのヘッダ部表示
    $('#idLayerFoodName').text(xShokuzaiMeisho);

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                : '<% = apstrLogName %>'
		  ,strShokuzaiCD            : xShokuzaiCD
          ,strFukushaSakiTenpoCdCSV : $("#idhidFukushaSakiTenpoCdCSV").val()
	}
	asDebugShowMap(xDataMap)

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idDivLayer_FoodUnavailableTenpoListMeisai").load
		(  "support_ajax_fukusha_FoodUnavailableTenpoListLayer.asp"
		  , xDataMap
		  , function(text, status) {asShowLayerFoodUnavailableTenpoList_CallBack(text, status);}
		);
}
function asShowLayerFoodUnavailableTenpoList_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		default:	                                            // 正常終了
            //レイヤ表示
            afShowLayer("idDivLayer_FoodUnavailableTenpoList");
            break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idDivLayer_FoodUnavailableTenpoListMeisai").html(text);
		$("#idDivLayer_FoodUnavailableTenpoListMeisai").show();
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
