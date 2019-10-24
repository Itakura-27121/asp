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
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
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
	    
	    '店舗検索レイヤーを利用
	    Call asIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)	
	         
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_FukushaMoto", apblnConst_DebugMode)
		
		'業態セレクトボックスを利用（複写先用）
		Call asIncludeGyotaiSelectHeader_Param("idGyotaiSelector_FukushaSaki", apblnConst_DebugMode)
		
	    '業態検索レイヤーを利用
	    Call asIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)	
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
	apKensakuParameter.addFormDefById("hidHacchuShienKubun");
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
		    case "imgCopy_Hacchuten":	// 『複写』（ボタン）(発注点方式)
		        <%'発注点数量パターンが１つも登録されていない場合は処理終了'%>
		        if( $("#intHacchuTenSuryouPatternCnt").val() <= 0 ){
                    afShowMessage("<%= MSG_TMFJ70_INF002 %>");
		            break;
		        }
				$("#hidHacchuShienKubun").val("<% = P_CON_COL_SHIEN_KUBUN_HACCHUTEN %>");
		        asStepImageChange_Fukusha(2);
		        cfLoadSelect_idTenpoSelector_FukushaSaki();
			    $("#divStep5_Jisseki").html("");
			    break;
			    
			case "imgCopy_Syukan":	// 『複写』（ボタン）(週間必要数量発注方式)
				$("#hidHacchuShienKubun").val("<% = P_CON_COL_SHIEN_KUBUN_SHUUKAN %>");
				cfLoadSelect_idTenpoSelector_FukushaSaki();
		        asStepImageChange_Fukusha(2);
			    $("#divStep5_Jisseki").html("");
			    break;

	        //------------------------------------
	        //     STEP2
	        //------------------------------------
	        case "imgFukushaMotoKakutei":	// 『複写元店舗確定』（ボタン）
	            asStepImageChange_Fukusha(3);
                break;
	            
	        //------------------------------------
	        //     STEP3
	        //------------------------------------
	        case "imgFukushaSakiKakutei":	// 『複写先店舗確定』（ボタン）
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
	            //$(".clsChkFukusha").prop("checked", true );
	            vObj = new Object();
	            vObj.id="ZenSentaku"
	            asFukushaSakiTenpoKakutei(vObj);
	            break;
	        case "imgFukushaSakiTenpoZensentakuKaijo":  // 『複写先店舗全選択解除』（ボタン）
	            //$(".clsChkFukusha").prop("checked", false );
	            vObj = new Object();
	            vObj.id="ZenSentakuKaijo"
	            asFukushaSakiTenpoKakutei(vObj);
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
	$(document).on("click", ".forLinkText_tmfj70", function() {
        asShowLayerFoodUnavailableTenpoList($(this));
    });
	//---------------------------------------------------
	// 食材使用不可店舗リスト内閉じるボタン押下時
	//---------------------------------------------------
	$(document).on("click", ".PopupCloser", function() {
	    cfClosePopup();
	});
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>
<%
'************************************************************************
'*	JS関数名    : asStepImageChange_Fukusha
'*	機能概要    : ステップ画像・ボタン表示非表示を切り替え
'*	引数        : vFlg      ：ステップ数
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asStepImageChange_Fukusha(vFlg) {
    switch(vFlg) {
        case 1:     //ステップ1
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_ON%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_DEFAULT_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_DEFAULT_OFF%>'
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
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_ON%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            if( $("#hidHacchuShienKubun").val() == "<% = P_CON_COL_SHIEN_KUBUN_HACCHUTEN %>" ){
            	document.getElementById('SetteiTanni_FukushaMoto_Disp').style.display = '';
            	rdoSetteiTanni_FukushaMotoChange($("input[name=rdoSetteiTanni_FukushaMoto]:checked").val());
            }else{
            	document.getElementById('SetteiTanni_FukushaMoto_Disp').style.display = 'none';
            	rdoSetteiTanni_FukushaMotoChange('<% = P_CON_RDO_SETTEITANNI_TENPO %>');
            }
            document.getElementById('divStep2_Fukusha').style.display = 'block';
            document.getElementById('divStep3_Fukusha').style.display = 'none';
            document.getElementById('divStep4_Fukusha').style.display = 'none';
            document.getElementById('divStep5_Fukusha').style.display = 'none';
            $("#intStepMode").val(2);
            break;
        case 3:     //ステップ3
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_ON%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divFukusha').style.display = 'block';
            if( $("#hidHacchuShienKubun").val() == "<% = P_CON_COL_SHIEN_KUBUN_HACCHUTEN %>" ){
            	document.getElementById('SetteiTanni_FukushaSaki_Disp').style.display = '';
            	rdoSetteiTanni_FukushaSakiChange($("input[name=rdoSetteiTanni_FukushaSaki]:checked").val());
            }else{
            	document.getElementById('SetteiTanni_FukushaSaki_Disp').style.display = 'none';
            	rdoSetteiTanni_FukushaSakiChange('<% = P_CON_RDO_SETTEITANNI_TENPO %>');
            }
            
            document.getElementById('divStep2_Fukusha').style.display = 'none';
            document.getElementById('divStep3_Fukusha').style.display = 'block';
            document.getElementById('divStep4_Fukusha').style.display = 'none';
            document.getElementById('divStep5_Fukusha').style.display = 'none';
            $("#intStepMode").val(3);
            break;
         case 4:     //ステップ4
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_ON%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_OFF%>'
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
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_ON%>'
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
'*  JS関数名    : rdoSetteiTanni_FukushaMotoChange
'*  機能概要    : 設定単位変更時のイベント
'*  引数        : vObj : クリックしたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function rdoSetteiTanni_FukushaMotoChange(vObjValue){
	switch (vObjValue) {
	case "1":
		//業態単位選択時
		$("#idTenpoSelector_FukushaMoto_Disp").hide();
		$("#idGyotaiSelector_FukushaMoto_Disp").show();
		break;
	case "2":
		//店舗単位選択時
		$("#idTenpoSelector_FukushaMoto_Disp").show();
		$("#idGyotaiSelector_FukushaMoto_Disp").hide();
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : rdoSetteiTanni_FukushaSakiChange
'*  機能概要    : 設定単位変更時のイベント
'*  引数        : vObj : クリックしたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function rdoSetteiTanni_FukushaSakiChange(vObjValue){
	switch (vObjValue) {
	case "1":
		//業態単位選択時
		$("#idTenpoSelector_FukushaSaki_Disp").hide();
		$("#idGyotaiSelector_FukushaSaki_Disp").show();
		break;
	case "2":
		//店舗単位選択時
		$("#idTenpoSelector_FukushaSaki_Disp").show();
		$("#idGyotaiSelector_FukushaSaki_Disp").hide();
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asFukushaSakiTenpoKakutei
'*  機能概要    : 複写先店舗確定(ajax)
'*  引数        : vObj:ページ遷移制御用
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asFukushaSakiTenpoKakutei(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber;
    var xPageMoveFlag;
    var xCheckBoxSentakuFlag = <% = P_CON_CHECKBOX_NATURAL %>;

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
	case "ZenSentaku":
		xCheckBoxSentakuFlag = <% = P_CON_CHECKBOX_ALL_CHECK %>
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#idFukushaSakiTenpoDisplayCount").val() - 0) * ($("#selSearchShain_DispMaxCnt").val() - 2);
		break;
	case "ZenSentakuKaijo":
		xCheckBoxSentakuFlag = <% = P_CON_CHECKBOX_ALL_NOCHECK %>
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#idFukushaSakiTenpoDisplayCount").val() - 0) * ($("#selSearchShain_DispMaxCnt").val() - 2);
		break;
	}

    xPageMoveFlag = 0;
    if ($("#idhidFukushaSakiTenpoCdCSV").val() != undefined ) {
        //ページ遷移時
        xPageMoveFlag = 1;

        //チェックボックスのチェック状態をhiddenに入れる
        asSetCheckSetting(xCheckBoxSentakuFlag);
    }

	<%' 明細Div・コマンドボタンを非表示 '%>
//	$("#divStep4_Fukusha").hide();
//	$("img[name=imgCmdUpdate]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	$("#intShoriMode").val(<% = P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei %>);
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
    xDataMap.strFukushaMotoTenpoMeisho  = afAjaxSearch_EscapeSJIS($("#idTenpoSelector_FukushaMoto option:selected").text());  //複写元店舗名称
    xDataMap.strFukushaMotoGyotaiMeisho = afAjaxSearch_EscapeSJIS($("#idGyotaiSelector_FukushaMoto option:selected").text());  //複写元店舗名称
    xDataMap.intMeisai_MaxCount = $("#idFukushaSakiTenpoDisplayCount").val();
    xDataMap.intMeisai_PageHoukou = xintPageHoukou;
    xDataMap.lngMeisai_RcdNumber = xlngRcdNumber;
    xDataMap.intDisplayCount = $("#idFukushaSakiTenpoDisplayCount").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.strFukushaSakiTenpoCdAllCSV = $("#idhidFukushaSakiTenpoCdCSV_All").val();
    xDataMap.intPageMoveFlag = xPageMoveFlag;
    xDataMap.intZenSentakuFlag = xCheckBoxSentakuFlag;

    if( $("#hidHacchuShienKubun").val() == "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>" ){	
    	xDataMap.rdoSetteiTanni_FukushaMoto = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    	xDataMap.rdoSetteiTanni_FukushaSaki = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    }
	asDebugShowMap(xDataMap, "asFukushaSakiTenpoKakutei")
	
	<%' 明細Divをクリア '%>
	$("#divStep4_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep4_Fukusha").load
		(  "../tmfj70/support_ajax_fukusha.asp"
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asSetCheckSetting(vIntCheckBoxControlFlg) {
	switch (vIntCheckBoxControlFlg) {
	case <% = P_CON_CHECKBOX_NATURAL %>:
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
		break;
	case <% = P_CON_CHECKBOX_ALL_CHECK %>:
		$("#idhidFukushaSakiTenpoCdCSV").val($("#idhidFukushaSakiTenpoCdCSV_All").val());
		break;
	case <% = P_CON_CHECKBOX_ALL_NOCHECK %>:
		$("#idhidFukushaSakiTenpoCdCSV").val("");
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_FukushaSakiTenpoKakutei
'*  機能概要    : 入力項目を検証する(複写先店舗確定押下時)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_FukushaSakiTenpoKakutei() {
	if( $("input[name=rdoSetteiTanni_FukushaSaki]:checked").val() == "<% = P_CON_RDO_SETTEITANNI_GYOTAI %>" ){
		// 複写先業態名必須チェック
		if ($("#idGyotaiSelector_FukushaSaki").val() == null){
			alert(cfReplaceMessage(MSG_ERR001, '複写先'));
			return false;
		}
	}else{
		// 複写先店舗名必須チェック
		if ($("#idTenpoSelector_FukushaSaki").val() == null){
			alert(cfReplaceMessage(MSG_ERR001, '複写先'));
			return false;
		}
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asFukushaNaiyoHyouji
'*  機能概要    : 複写内容表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asFukushaNaiyoHyouji() {

    //チェックボックスのチェック状態をhiddenに入れる
    asSetCheckSetting(<% = P_CON_CHECKBOX_NATURAL %>);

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
    xDataMap.strFukushaMotoGyotaiMeisho = afAjaxSearch_EscapeSJIS($("#idGyotaiSelector_FukushaMoto option:selected").text());  //複写元業態名称
    xDataMap.KijunNissu = $("#idFukushaMotoKijunNissu").val();
    xDataMap.KijunUriageKingaku = $("#idFukushaMotoKijunUriageKingaku").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    
    if( $("#hidHacchuShienKubun").val() == "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>" ){	
    	xDataMap.hidSetteiTanni_FukushaMoto = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    	xDataMap.hidSetteiTanni_FukushaSaki = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    }else{
    	xDataMap.hidSetteiTanni_FukushaMoto = $("#hidSetteiTanni_FukushaMoto").val()
    	xDataMap.hidSetteiTanni_FukushaSaki = $("#hidSetteiTanni_FukushaSaki").val()
    }
	asDebugShowMap(xDataMap, "asFukushaNaiyoHyouji")
	
	<%' 明細Divをクリア '%>
	$("#divStep5_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfj70/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaNaiyoHyouji_CallBack(text, status);}
		);
}
function asFukushaNaiyoHyouji_CallBack(text, status) {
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

				if( $("#hidHacchuShienKubun").val() == "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>" ){
					apMeisaiParameter.addFormDefById("idKijunUriageKingaku");  //週間必要 限定要素
				}
				
				apMeisaiParameter.addFormDefById("hidHacchuShienKubun");
			    apMeisaiParameter.addFormDefById("hidSetteiTanni_FukushaMoto");
			    apMeisaiParameter.addFormDefById("hidSetteiTanni_FukushaSaki");
			    
			    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			
			    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
					apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
					apMeisaiParameter.addFormDefById("hidPatternCd_" + xIdx);
					apMeisaiParameter.addFormDefById("txtTeiryo_" + xIdx);
					apMeisaiParameter.addFormDefById("intShienKubun_" + xIdx);
					apMeisaiParameter.addFormDefById("hidTeiryosu_HacchuTanni_" + xIdx);
					if( $("#hidHacchuShienKubun").val() == <% = P_CON_SEL_HACCHU_SHIEN_HACCHUTEN %> ){
						apMeisaiParameter.addFormDefById("txtHacchuTen_" + xIdx);
						apMeisaiParameter.addFormDefById("txtTekiseiZaikoSu_" + xIdx);
					}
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
'*  JS関数名    : asjOnChangeHatchuShienHoshiki
'*  機能概要    : 発注支援方式変更時処理
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asjOnChangeHatchuShienHoshiki(vid) {

	var xShienKbn = $("#intShienKubun_" + vid).val();
	var xSyokuzaiCd = $("#strShokuzaiCode_" + vid).val()
	
	$(".cls_hidShienKbn_syokuzai_" + xSyokuzaiCd).val(xShienKbn);

    switch (xShienKbn) {
	case "<% = P_CON_SHIEN_KUBUN_RENDO %>": //定量(売上連動)
	case "<% = P_CON_SHIEN_KUBUN_KOTEI %>": //定量(固定)
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",false);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN %>": //適正(発注点)
			//発注点ロック解除
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//定量数ロック
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
			//適用在庫数ロック解除
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//発注点 テキスト表示
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
			//発注単位部分のセルをグレー表示
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN %>": //定量(発注点)
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
			//発注点 テキスト表示
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",false);
		break;
	case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %>": //適正（発注点なし）
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled", false);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).removeClass("txtDisabled");
			//発注点 ラベル表示
		cfTekiseiZaikoSu_Hacchuten_Copy(vid);
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).show();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
    default:
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTeiryo_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).prop("disabled",true);
		$(".clsTekiseiZaikoSu_syokuzai_" + xSyokuzaiCd).addClass("txtDisabled");
		
		$(".cls_lblHacchuten_syokuzai_" + xSyokuzaiCd).hide();
		$(".clsHacchuten_syokuzai_" + xSyokuzaiCd).show();
		
		$(".clsHacchuTeiryo_syokuzai_" + xSyokuzaiCd).toggleClass("cell_field_gray",true);
		break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : cfTekiseiZaikoSuChange
'*  機能概要    : 適正在庫数 text 変更イベント
'*  引数        : vObj : オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfTekiseiZaikoSuChange(vObj) {
		var xId = $(vObj).attr('id');
		var xIdx = xId.substring(xId.lastIndexOf('_') + 1);
		if( $("#intShienKubun_" + xIdx).val() == <% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %> ){
			cfTekiseiZaikoSu_Hacchuten_Copy(xIdx);
		}
}


<%'
'************************************************************************
'*  JS関数名    : cfTekiseiZaikoSu_Hacchuten_Copy
'*  機能概要    : 適正在庫数→発注点へ内容をコピーする
'*  引数        : vIdx : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function cfTekiseiZaikoSu_Hacchuten_Copy(vIdx) {
	var xCopyValue
	if( $("#txtTekiseiZaikoSu_" + vIdx).val() != '' ){
		xCopyValue = $("#txtTekiseiZaikoSu_" + vIdx).val()
	}else{
		xCopyValue = '0';
	}
	$("#lblHacchuten_" + vIdx).html(xCopyValue);
}


<%'
'************************************************************************
'*  JS関数名    : asTeiryoChange_HacchuTanniCalc
'*  機能概要    : 定量数が変更された際に定量数(発注単位)のラベルの値を再計算する
'*  引数        : vObj : 変更されたテキストのオブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asTeiryoChange_HacchuTanniCalc(vObjId){
	var xIdx = vObjId.substring(vObjId.lastIndexOf('_') + 1);
	
	var xHacchuValue
	xHacchuValue = $("#txtTeiryo_" + xIdx).val() / $("#hidHacchuIrisu_" + xIdx).val();
	xHacchuValue = Math.ceil(xHacchuValue);
	
	$("#lblTeiryosu_HacchuTanni_" + xIdx).html(xHacchuValue);
	$("#hidTeiryosu_HacchuTanni_" + xIdx).val(xHacchuValue);
}



<%'
'************************************************************************
'*  JS関数名    : asSyokuzaiTanniTextVerticaCopy
'*  機能概要    : コピーボタンクリック時イベント
'*  引数        : CopyMotoIdx : コピー元の行インデックス
'*              : SyokuzaiCd  : 食材CD
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asSyokuzaiTanniTextVerticaCopy(CopyMotoIdx,SyokuzaiCd) {
	var xValue_Hacchuten		= $("#txtHacchuTen_" + CopyMotoIdx).val();
	var xValue_Teiryosu			= $("#txtTeiryo_" + CopyMotoIdx).val();
	var xValue_TeiseiZaikoSu	= $("#txtTekiseiZaikoSu_" + CopyMotoIdx).val();
	
	//それぞれ値を、任意のクラス内テキストへコピー
		//発注点テキスト
	$(".clsHacchuten_syokuzai_" + SyokuzaiCd).val(xValue_Hacchuten);
		//発注点ラベル（「発注点無し」用）
	$(".cls_lblHacchuten_syokuzai_" + SyokuzaiCd).html(xValue_TeiseiZaikoSu);
		//定量テキスト
	$(".clsTeiryo_syokuzai_" + SyokuzaiCd).val(xValue_Teiryosu);
		//適正在庫テキスト
	$(".clsTekiseiZaikoSu_syokuzai_" + SyokuzaiCd).val(xValue_TeiseiZaikoSu);
}


<%'
'************************************************************************
'*  JS関数名    : asBtnPlusMinusTapped
'*  機能概要    : (タブレット)＋/－のプラスボタン押下時処理
'*  引数        : vTextId : 値を操作するテキストボックスのId
'*              : vAddValue : 加算する値（減算の場合はマイナス値）
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asBtnPlusMinusTapped(vTextId,vAddValue,xSyousuten) {
	var xValue = $("#" + vTextId).val() - 0;
	var xAddValue = vAddValue - 0;
	xValue = xValue + xAddValue;
	
	//計算不能(数値以外文字の混入)は、処理を抜ける
	if( isNaN(xValue) == true ){
		return false;
	}
	
	//0以上1000000以下の数値以外の場合、処理を抜ける
	if( xValue >= 1000000 || xValue < 0){
		return false;
	}
	
	$("#" + vTextId).val(xValue.toFixed(xSyousuten));
	cfTekiseiZaikoSuChange(document.getElementById(vTextId));
	asTeiryoChange_HacchuTanniCalc(vTextId);
}



<%'
'************************************************************************
'*  JS関数名    : asFukushaJikkou
'*  機能概要    : 複写実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asFukushaJikkou() {

    //チェックボックスのチェック状態をhiddenに入れる
    asSetCheckSetting(<% = P_CON_CHECKBOX_NATURAL %>);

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
    if( $("#hidHacchuShienKubun").val() == "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>" ){	
    	xDataMap.rdoSetteiTanni_FukushaMoto = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    	xDataMap.rdoSetteiTanni_FukushaSaki = "<% = P_CON_RDO_SETTEITANNI_TENPO %>"
    }else{
    	xDataMap.hidSetteiTanni_FukushaMoto = $("#hidSetteiTanni_FukushaMoto").val()
    	xDataMap.hidSetteiTanni_FukushaSaki = $("#hidSetteiTanni_FukushaSaki").val()
    }
    xDataMap.idGyotaiSelector_FukushaSaki = $("#idhidFukushaSakiTenpoCdCSV").val();
	asDebugShowMap(xDataMap, "asFukushaJikkou")
	
	<%' 明細Divをクリア '%>
//	$("#divStep4_Fukusha").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfj70/support_ajax_fukusha.asp"
		  , xDataMap
		  , function(text, status) {asFukushaJikkou_CallBack(text, status);}
		);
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_Step4() {

	// 複写先が1件以上選択されていることをチェック
	if ($("#idhidFukushaSakiTenpoCdCSV").val() == ''){
		alert('<% = MSG_TMFJ70_INF007 %>');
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
    asSetCheckSetting(<% = P_CON_CHECKBOX_NATURAL %>);
	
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
    xDataMap.strFukushaMotoGyotaiMeisho = afAjaxSearch_EscapeSJIS($("#idGyotaiSelector_FukushaMoto option:selected").text());  //複写元業態名称
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.idGyotaiSelector_FukushaSaki = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.idTenpoSelector_FukushaMoto = $("#idTenpoSelector_FukushaMoto").val();
    xDataMap.idGyotaiSelector_FukushaMoto = $("#idGyotaiSelector_FukushaMoto").val();

	asConsoleLog("パラメータ取得完了");
	
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
//	$("#divMeisai").html("");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Fukusha").load
		(  "../tmfj70/support_ajax_fukusha.asp"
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	
	if( $("#hidHacchuShienKubun").val() == "<% = P_CON_SEL_HACCHU_SHIEN_SYUKAN %>" ){	//週間発注のみ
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
	}

	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        switch ($("#intShienKubun_" + xIdx).val()) {
            case "<% = P_CON_SHIEN_KUBUN_RENDO %>":   //定量(売上連動)
            case "<% = P_CON_SHIEN_KUBUN_KOTEI %>":   //定量(固定)
            	<%'定量数：数値チェック(6,0) '%>
				if( !asValidateTextBoxNumericChk("txtTeiryo",xIdx,"定量数",6,0) ){
					return false;
				}
                break;
            case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN %>":
            	<%'発注点：数値チェック(6,1) '%>
				if( !asValidateTextBoxNumericChk("txtHacchuTen",xIdx,"発注点",6,1) ){
					return false;
				}
				<%'適正在庫数：数値チェック(6,0) '%>
				if( !asValidateTextBoxNumericChk("txtTekiseiZaikoSu",xIdx,"適正在庫数",6,0) ){
					return false;
				}
				<%'発注点・適正在庫数：大小チェック '%>
				if( $("#txtHacchuTen_" + xIdx).val() - 0 != 0 || $("#txtTekiseiZaikoSu_" + xIdx).val() - 0 != 0 ){
					if( $("#txtHacchuTen_" + xIdx).val() - 0 >= $("#txtTekiseiZaikoSu_" + xIdx).val() - 0 ){
						alert("<% = MSG_TMFJ70_INF006 %>");
						return false;
					}
				}
                break;
            case "<% = P_CON_SHIEN_KUBUN_TEIRYO_HACCHUTEN %>":   //定量(発注点)
            	<%'発注点：数値チェック(6,1) '%>
				if( !asValidateTextBoxNumericChk("txtHacchuTen",xIdx,"発注点",6,1) ){
					return false;
				}
				<%'定量数：数値チェック(6,0) '%>
				if( !asValidateTextBoxNumericChk("txtTeiryo",xIdx,"定量数",6,0) ){
					return false;
				}
                break;
            case "<% = P_CON_SHIEN_KUBUN_TEKISEI_HACCHUTEN_NASHI %>":   //適正(発注点無し)
            	<%'適正在庫数：数値チェック(6,0) '%>
				if( !asValidateTextBoxNumericChk("txtTekiseiZaikoSu",xIdx,"適正在庫数",6,0) ){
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
'*  JS関数名    : asValidateTextBoxNumericChk
'*  機能概要    : 入力項目を検証する(明細表示部)(各数値テキストボックス入力チェック)
'*  引数        : vId : テキストボックスのid(インデックス,アンダーバー含まない)
'*              : vIdx: インデックス
'*              : vKoumokumei : 項目名
'*              : seisuketa : 整数桁
'*              : shosuketa : 小数桁
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asValidateTextBoxNumericChk(vId,vIdx,vKoumokumei,seisuketa,shosuketa) {
    $xObj = $("#" + vId + "_" + vIdx);
    if (!cfValidateIsBlank_jQueryObj($xObj,vKoumokumei)) {
        return false;
    }
    //全角文字から半角文字へ変換
    if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
        return false;
    }		        
    if (!cfValidateMinus_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xObj, seisuketa, shosuketa)) {
        return false;
    }
    return true;
}



<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : vPhase(P_CON_UPDATE_PHASE_CHECK:チェック、P_CON_UPDATE_PHASE_UPDATE:更新)
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
    xDataMap.idGyotaiSelector_FukushaMoto = $("#idGyotaiSelector_FukushaMoto").val();
    xDataMap.strWorkCreateDate = $("#strWorkCreateDate").val();
    xDataMap.KijunUriageKingaku = $("#idKijunUriageKingaku").val();
    xDataMap.KijunNissu = $("#idKijunNissu").val();
    xDataMap.strFukushaSakiTenpoCdCSV = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.idGyotaiSelector_FukushaSaki = $("#idhidFukushaSakiTenpoCdCSV").val();
    xDataMap.UpdatePhase = vPhase;

	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$("#divDummy").load
		(  "../tmfj70/support_ajax_fukusha.asp"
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
            switch ($("#hidUpdatePhase").val()) {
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
                case "<%=P_CON_UPDATE_PHASE_UPDATE%>":
                    //通常画面に戻り複写完了メッセージを表示
				    $("#hidShoriMode").val("<%= P_CON_SHORI_MODE_FUKUSHA_COMPLETE%>");
				    frmReload.submit();
				    break;
                default:
                	if( $("#hidUpdatePhase").val() == undefined ){
                		throw new Error($("#hidMeisaiSearchResult").val() - 0);
                	}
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
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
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
		  strLogName                	: '<% = apstrLogName %>'
		  ,strShokuzaiCD            	: xShokuzaiCD
          ,strFukushaSakiTenpoCdCSV		: $("#idhidFukushaSakiTenpoCdCSV").val()
          ,idGyotaiSelector_FukushaSaki : $("#idhidFukushaSakiTenpoCdCSV").val()
          ,hidSetteiTanni_FukushaSaki	: $("#hidSetteiTanni_FukushaSaki").val()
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
            csSetPopupSize();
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
