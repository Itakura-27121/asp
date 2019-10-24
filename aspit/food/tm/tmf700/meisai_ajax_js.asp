<!-- meisai_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiAjax()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiAjax() 
'*  機能概要    : 明細結果画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	//反映締設定パターンリスト作成
	asCreateReflectShimePatternList()
	window.onresize=function(){
		asScrollHeightControl();
	};
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asPageMove_Meisai
'*	機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asPageMove_Meisai(vObj) {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xSyoriMode
	var xGyoNoFrom
	var xGyoNoTo
	var xSelPage = $("#selMeisai_Page").val() - 0;
	
	switch (vObj.id) {
	case "imgMeisai_PagePrevUpdate":
		xSyoriMode = <%=P_CON_SHORI_MODE_UPDATE_PAGE_MOVE%>;
		xGyoNoFrom = (xSelPage - 2) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage - 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage - 1;
		break;
	case "imgMeisai_PagePrev2":
		xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
		xGyoNoFrom = 1;
		xGyoNoTo   = $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = 1;
		break;
	case "imgMeisai_PagePrev":
		xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
		xGyoNoFrom = (xSelPage - 2) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage - 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage - 1;
		break;
	case "selMeisai_Page":
		xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
		xGyoNoFrom = (vObj.value - 1) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = vObj.value * $("#selMeisai_MaxCount_Meisai").val();
		break;
	case "imgMeisai_PageNext":
		xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
		xGyoNoFrom = xSelPage * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage + 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage + 1;
		break;
	case "imgMeisai_PageNext2":
		xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
		xGyoNoFrom = ($("#hidMeisai_PageMax").val() - 1) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = $("#intMeisai_RcdCount").val();
		xSelPage   = $("#hidMeisai_PageMax").val();
		break;
	case "imgMeisai_PageNextUpdate":
		xSyoriMode = <%=P_CON_SHORI_MODE_UPDATE_PAGE_MOVE%>;
		xGyoNoFrom = xSelPage * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage + 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage + 1;
		break;
	}
	
    var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      		 	     : "<% = apstrLogName %>"
		, intShoriMode				 	 : xSyoriMode
		, hidSetteiTaisyoKbn		 	 : $("#hidSetteiTaisyoKbn").val()
	    , hidstrWkCreateDateTime	 	 : $("#hidstrWkCreateDateTime").val()
		, intGyoNoFrom				 	 : xGyoNoFrom
		, intGyoNoTo			 	 	 : xGyoNoTo
		, intSelPage				 	 : xSelPage
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount	     	 : $("#intMeisai_RcdCount").val()
		, intMeisaiCount                 : $("#hidMeisaiDataCount").val()
		, intGyoNoCsv                    : xObjCsv.GyoNoCsv
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intChkTorihikiSetteiCsv        : xObjCsv.ChkTorihikiSetteiCsv
		, intSelSoshinhohoCsv            : xObjCsv.SelSoshinhohoCsv
		<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
		, strHachubi0Csv                 : xObjCsv.Hachubi0Csv
		, strHachubi1Csv                 : xObjCsv.Hachubi1Csv
		, strHachubi2Csv                 : xObjCsv.Hachubi2Csv
		, strHachubi3Csv                 : xObjCsv.Hachubi3Csv
		, strHachubi4Csv                 : xObjCsv.Hachubi4Csv
		, strHachubi5Csv                 : xObjCsv.Hachubi5Csv
		, strHachubi6Csv                 : xObjCsv.Hachubi6Csv
		, strHachujikan0Csv              : xObjCsv.Hachujikan0Csv
		, strHachujikan1Csv              : xObjCsv.Hachujikan1Csv
		, strHachujikan2Csv              : xObjCsv.Hachujikan2Csv
		, strHachujikan3Csv              : xObjCsv.Hachujikan3Csv
		, strHachujikan4Csv              : xObjCsv.Hachujikan4Csv
		, strHachujikan5Csv              : xObjCsv.Hachujikan5Csv
		, strHachujikan6Csv              : xObjCsv.Hachujikan6Csv
		, intChkSyukujituHachuNohinCsv   : xObjCsv.ChkSyukujituHachuNohinCsv
		<%end if%>
		, intUpdateFlagCsv               : xObjCsv.UpdateFlagCsv
	}
	//asDebugShowMap(xDataMap, "asPageMove_Meisai")
	$("#divMeisaiResult").load
		(  "../tmf700/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*	JS関数名    : asChangeHyojiKensu
'*	機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeHyojiKensu(vintMaxCount) {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xGyoNoFrom = 1;
	var xGyoNoTo   = $("#selMeisai_MaxCount_Meisai").val();
	var xSelPage   = 1;
	
    var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();
    
    //クッキー保存 表示件数
    csSetCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount_Meisai").val());
    
    
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_PAGE_MOVE%>
		, hidSetteiTaisyoKbn		     : $("#hidSetteiTaisyoKbn").val()
	    , hidstrWkCreateDateTime	     : $("#hidstrWkCreateDateTime").val()
		, intGyoNoFrom				     : xGyoNoFrom
		, intGyoNoTo				     : xGyoNoTo
		, intSelPage				     : xSelPage
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount		     : $("#intMeisai_RcdCount").val()
		, intMeisaiCount                 : $("#hidMeisaiDataCount").val()
		, intGyoNoCsv                    : xObjCsv.GyoNoCsv
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intChkTorihikiSetteiCsv        : xObjCsv.ChkTorihikiSetteiCsv
		, intSelSoshinhohoCsv            : xObjCsv.SelSoshinhohoCsv
		<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
		, strHachubi0Csv                 : xObjCsv.Hachubi0Csv
		, strHachubi1Csv                 : xObjCsv.Hachubi1Csv
		, strHachubi2Csv                 : xObjCsv.Hachubi2Csv
		, strHachubi3Csv                 : xObjCsv.Hachubi3Csv
		, strHachubi4Csv                 : xObjCsv.Hachubi4Csv
		, strHachubi5Csv                 : xObjCsv.Hachubi5Csv
		, strHachubi6Csv                 : xObjCsv.Hachubi6Csv
		, strHachujikan0Csv              : xObjCsv.Hachujikan0Csv
		, strHachujikan1Csv              : xObjCsv.Hachujikan1Csv
		, strHachujikan2Csv              : xObjCsv.Hachujikan2Csv
		, strHachujikan3Csv              : xObjCsv.Hachujikan3Csv
		, strHachujikan4Csv              : xObjCsv.Hachujikan4Csv
		, strHachujikan5Csv              : xObjCsv.Hachujikan5Csv
		, strHachujikan6Csv              : xObjCsv.Hachujikan6Csv
		, intChkSyukujituHachuNohinCsv   : xObjCsv.ChkSyukujituHachuNohinCsv
		<%end if%>
		, intUpdateFlagCsv               : xObjCsv.UpdateFlagCsv
	}
	//asDebugShowMap(xDataMap, "asPageMove_Meisai")
	$("#divMeisaiResult").load
		(  "../tmf700/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新ボタン押下処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'*              : Rev 14.6.24 基本設定解除かつ発注F未締データ存在する仕入先がある場合の出力内容変更 by tamura
'************************************************************************
%>
function asMeisaiUpdate() {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	//更新画像非表示
	$("#imgUpdate").hide();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xGyoNoFrom = 1;
	var xGyoNoTo   = $("#selMeisai_MaxCount_Meisai").val();
	var xSelPage   = 1;
	
    var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();
    
    //更新フラグを初期化
    var xMeisaiDataCount = Number($('#hidMeisaiDataCount').val());
    for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
		$('#idhidMeisaiChangeFlag_' + jIdx).val(0);
	}
			
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_UPDATE%>
		, hidSetteiTaisyoKbn		     : $("#hidSetteiTaisyoKbn").val()
	    , hidstrWkCreateDateTime	     : $("#hidstrWkCreateDateTime").val()
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount		     : $("#intMeisai_RcdCount").val()
		, intMeisaiCount                 : $("#hidMeisaiDataCount").val()
		, intGyoNoCsv                    : xObjCsv.GyoNoCsv
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intChkTorihikiSetteiCsv        : xObjCsv.ChkTorihikiSetteiCsv
		, intSelSoshinhohoCsv            : xObjCsv.SelSoshinhohoCsv
		<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
		, strHachubi0Csv                 : xObjCsv.Hachubi0Csv
		, strHachubi1Csv                 : xObjCsv.Hachubi1Csv
		, strHachubi2Csv                 : xObjCsv.Hachubi2Csv
		, strHachubi3Csv                 : xObjCsv.Hachubi3Csv
		, strHachubi4Csv                 : xObjCsv.Hachubi4Csv
		, strHachubi5Csv                 : xObjCsv.Hachubi5Csv
		, strHachubi6Csv                 : xObjCsv.Hachubi6Csv
		, strHachujikan0Csv              : xObjCsv.Hachujikan0Csv
		, strHachujikan1Csv              : xObjCsv.Hachujikan1Csv
		, strHachujikan2Csv              : xObjCsv.Hachujikan2Csv
		, strHachujikan3Csv              : xObjCsv.Hachujikan3Csv
		, strHachujikan4Csv              : xObjCsv.Hachujikan4Csv
		, strHachujikan5Csv              : xObjCsv.Hachujikan5Csv
		, strHachujikan6Csv              : xObjCsv.Hachujikan6Csv
		, intChkSyukujituHachuNohinCsv   : xObjCsv.ChkSyukujituHachuNohinCsv
		, strHachubiKihonSettei0         : $("#idSelKihonHachubiSettei_0").val()
		, strHachubiKihonSettei1         : $("#idSelKihonHachubiSettei_1").val()
		, strHachubiKihonSettei2         : $("#idSelKihonHachubiSettei_2").val()
		, strHachubiKihonSettei3         : $("#idSelKihonHachubiSettei_3").val()
		, strHachubiKihonSettei4         : $("#idSelKihonHachubiSettei_4").val()
		, strHachubiKihonSettei5         : $("#idSelKihonHachubiSettei_5").val()
		, strHachubiKihonSettei6         : $("#idSelKihonHachubiSettei_6").val()
		, strHachujikanKihonSettei0      : $("#idSelKihonHachujikanSettei_0").val()
		, strHachujikanKihonSettei1      : $("#idSelKihonHachujikanSettei_1").val()
		, strHachujikanKihonSettei2      : $("#idSelKihonHachujikanSettei_2").val()
		, strHachujikanKihonSettei3      : $("#idSelKihonHachujikanSettei_3").val()
		, strHachujikanKihonSettei4      : $("#idSelKihonHachujikanSettei_4").val()
		, strHachujikanKihonSettei5      : $("#idSelKihonHachujikanSettei_5").val()
		, strHachujikanKihonSettei6      : $("#idSelKihonHachujikanSettei_6").val()
		, intChkSyukujituHachuNohinKihon : $('input[name="rdoKihonSyukujituSettei"]:checked').val()
		<%end if%>
		, intUpdateFlagCsv               : xObjCsv.UpdateFlagCsv
	}
	//asDebugShowMap(xDataMap, "asMeisaiUpdate")
	$("#divMeisaiUpdate").load
		(  "../tmf700/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}

function asMeisaiUpdate_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し 
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'other_update':	// 他ユーザ更新
			afShowMessage("他ユーザにより更新が行われています。検索からやり直してください。");
			break;
		case 'update_data_none':	// 更新対象データ無し 
			alert("更新対象がありません。");
			$("#divMeisaiUpdate").hide();
			$("#divMeisai").show();
			$("#imgUpdate").show();
			break;
		default:	// 正常終了
			// 明細Divを表示化
			//afShowMessage("<%= MSG_INF003%>");
			
			$("#divMeisaiResultHeader").hide();
			$("#divMeisaiResult").hide();
			$("#divMeisaiUpdate").show();
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*	JS関数名    : afCreateCsvForUpdateWork
'*	機能概要    : ワーク更新情報をCSV形式で生成
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afCreateCsvForUpdateWork() {
    var xMeisaiDataCount = Number($('#hidMeisaiDataCount').val());  //明細行数
    var xGyoNoCsv                  = '';     //行番号
    var xShiiresakiCDCsv           = '';     //仕入先CD
    var xEigyosyoCDCsv             = '';     //営業所CD
    var xChkTorihikiSetteiCsv      = '';     //取引設定(0:チェック無、1:チェック有)
    var xSelSoshinhohoCsv          = '';     //送信方法(0:無、1:FAX、2:メール、9:手動)
    var xHachubi0Csv               = '';     //発注日0（月曜納品）
    var xHachubi1Csv               = '';     //発注日1（火曜納品）
    var xHachubi2Csv               = '';     //発注日2（水曜納品）
    var xHachubi3Csv               = '';     //発注日3（木曜納品）
    var xHachubi4Csv               = '';     //発注日4（金曜納品）
    var xHachubi5Csv               = '';     //発注日5（土曜納品）
    var xHachubi6Csv               = '';     //発注日6（日曜納品）
    var xHachujikan0Csv            = '';     //発注締時間0（月曜発注）
    var xHachujikan1Csv            = '';     //発注締時間1（火曜発注）
    var xHachujikan2Csv            = '';     //発注締時間2（水曜発注）
    var xHachujikan3Csv            = '';     //発注締時間3（木曜発注）
    var xHachujikan4Csv            = '';     //発注締時間4（金曜発注）
    var xHachujikan5Csv            = '';     //発注締時間5（土曜発注）
    var xHachujikan6Csv            = '';     //発注締時間6（日曜発注）
    var xChkSyukujituHachuNohinCsv = '';	 //祝日発注納品(0:チェック無、1:チェック有)
    
    var xUpdateFlagCsv             = '';     //ワーク更新対象フラグ明細行対象(true：更新対象あり、false：更新対象無し)
	var xCheck                     = '';

    for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
    	if ($('#idhidMeisaiChangeFlag_' + jIdx).val() == 1){
	        if (xGyoNoCsv != "") {
	            xGyoNoCsv             += ',';
	            xShiiresakiCDCsv      += ',';
	            xEigyosyoCDCsv        += ',';
	            xChkTorihikiSetteiCsv += ',';
	            xSelSoshinhohoCsv     += ',';
			<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
		    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
		    		eval("xHachubi" + xIdx + "Csv += ','");
		    		eval("xHachujikan" + xIdx + "Csv += ','");
		    	}
	            xChkSyukujituHachuNohinCsv   += ',';
	    	<%end if%>
	            xUpdateFlagCsv               += ',';
	        }
	        //行番号
	        xGyoNoCsv          += $('#idhidMeisaiGyoNo_' + jIdx).val();
	        //仕入先
	        xShiiresakiCDCsv   += $('#idhidShiiresakiCD_' + jIdx).val();
	        //営業所
	        xEigyosyoCDCsv     += $('#idhidEigyosyoCD_' + jIdx).val();
	        //取引設定
	    	if($('#chkTorihikiSettei_' + jIdx).prop("checked") == true){
	    		xChkTorihikiSetteiCsv += '1';
	    	}else{
	    		xChkTorihikiSetteiCsv += '0';
	    	}
	    	//送信方法
	    	xSelSoshinhohoCsv  += $('#idSelHachuSoshinhoho_' + jIdx).val();
	    	
			<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
			//◆設定対象 自社⇒発注先仕入先時のみ
	    	//発注締日・発注締時間
	    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
	    		eval("xHachubi" + xIdx + "Csv += " + $('#idSelHachubiSettei_' + jIdx + '_' + xIdx).val());
	    		eval("xHachujikan" + xIdx + "Csv += '" + $('#idSelHachujikanSettei_' + jIdx + '_' + xIdx).val() + "'");
	    	}
	    	//祝日発注納品
	    	xChkSyukujituHachuNohinCsv += $("#idRdoSyukujituSettei" + jIdx).val();
	    	
	    	<%end if%>
	    	//ワーク更新対象フラグ
	    	xUpdateFlagCsv += 1;
	    }
        
    }
    return{GyoNoCsv:xGyoNoCsv
          ,ShiiresakiCDCsv:xShiiresakiCDCsv
          ,EigyosyoCDCsv:xEigyosyoCDCsv
          ,ChkTorihikiSetteiCsv:xChkTorihikiSetteiCsv
          ,SelSoshinhohoCsv:xSelSoshinhohoCsv
		<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
          ,Hachubi0Csv:xHachubi0Csv
          ,Hachubi1Csv:xHachubi1Csv
          ,Hachubi2Csv:xHachubi2Csv
          ,Hachubi3Csv:xHachubi3Csv
          ,Hachubi4Csv:xHachubi4Csv
          ,Hachubi5Csv:xHachubi5Csv
          ,Hachubi6Csv:xHachubi6Csv
          ,Hachujikan0Csv:xHachujikan0Csv
          ,Hachujikan1Csv:xHachujikan1Csv
          ,Hachujikan2Csv:xHachujikan2Csv
          ,Hachujikan3Csv:xHachujikan3Csv
          ,Hachujikan4Csv:xHachujikan4Csv
          ,Hachujikan5Csv:xHachujikan5Csv
          ,Hachujikan6Csv:xHachujikan6Csv
          ,ChkSyukujituHachuNohinCsv:xChkSyukujituHachuNohinCsv
        <%end if%>
          ,UpdateFlagCsv:xUpdateFlagCsv
          };
}

<%
'************************************************************************
'*	JS関数名    : asChangeTorihikiSettei
'*	機能概要    : 取引設定チェックボックス変更時フラグ立て処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeTorihikiSettei(vIdx) {
	
	//取引設定のチェックボックス on-off判断で背景色変更
	if($('#chkTorihikiSettei_' + vIdx).prop("checked") == true){
		$('.clsTdGyo' + vIdx).removeClass("cell_field_Torihikinasi").addClass("TdMeisai");
		//初期反映締設定パターン反映
		if($("#idSelShimeSetteiHojoPattern").val() == ""){
			//発注締日・発注締時間
			for (var xIdx = 0; xIdx < 7 ; xIdx++) {
				$('#idSpanDispHachubiDispSettei_' + vIdx + '_' + xIdx).text(asGetHachubiDisp(1,xIdx));
				$('#idSelHachubiSettei_' + vIdx + '_' + xIdx).val(1);
				$('#idSpanDispHachujikanDispSettei_' + vIdx + '_' + xIdx).text("10:00");
				$('#idSelHachujikanSettei_' + vIdx + '_' + xIdx).val("10:00");
			}
			//祝日発注納品
			$("#idRdoSyukujituSettei" + vIdx).val(0);
			$("#idSpanSyukujituSetteiDisp" + vIdx).text("不可");
		}else{
			var xSelShimePatternRow = $("#idSelShimeSetteiHojoPattern").val() -1;
			//発注締日・発注締時間
			for (var xIdx = 0; xIdx < 7 ; xIdx++) {
				$('#idSpanDispHachubiDispSettei_' + vIdx + '_' + xIdx).text(asGetHachubiDisp($("#hidSelShimePatternHachubi_" + xSelShimePatternRow + "_" + xIdx).val() -0,xIdx));
				$('#idSelHachubiSettei_' + vIdx + '_' + xIdx).val($("#hidSelShimePatternHachubi_" + xSelShimePatternRow + "_" + xIdx).val());
				$('#idSpanDispHachujikanDispSettei_' + vIdx + '_' + xIdx).text($("#hidSelShimePatternShimeJikan_" + xSelShimePatternRow + "_" + xIdx).val());
				$('#idSelHachujikanSettei_' + vIdx + '_' + xIdx).val($("#hidSelShimePatternShimeJikan_" + xSelShimePatternRow + "_" + xIdx).val());
			}
			//祝日発注納品
			var xCheck = $("#hidRdoShimePatternSyukujituSettei_" + xSelShimePatternRow).val();
			$("#idRdoSyukujituSettei" + vIdx).val(xCheck);
			
			if(xCheck == 1){
				$("#idSpanSyukujituSetteiDisp" + vIdx).text("可");
			}else{
				$("#idSpanSyukujituSetteiDisp" + vIdx).text("不可");
			}
		}
			
		//選択(解除)・修正ボタン表示
		$("#imgKihonSentakuGazoId" + vIdx).css("display", "block");
		$("#idShimeSyusei_" + vIdx).css("display", "block");
		$("#idSelHachuSoshinhoho_" + vIdx).css("display", "block");
	}else{
	    if (!confirm("取引設定を削除しますがよろしいですか")) {
	    	$('#chkTorihikiSettei_' + vIdx).prop("checked",true);
	    	$('#idhidMeisaiChangeFlag_' + vIdx).val(0);
	        return;
	    }
		$('.clsTdGyo' + vIdx).removeClass("TdMeisai").addClass("cell_field_Torihikinasi");
		//締日・締時間 空
		for (var xIdx = 0; xIdx < 7 ; xIdx++) {
			$('#idSpanDispHachubiDispSettei_' + vIdx + '_' + xIdx).text('');
			$('#idSelHachubiSettei_' + vIdx + '_' + xIdx).val(-1);
			$('#idSpanDispHachujikanDispSettei_' + vIdx + '_' + xIdx).text('');
			$('#idSelHachujikanSettei_' + vIdx + '_' + xIdx).val('');
		}
		//祝日発注納品
		var xCheck = $('input[name="rdoJiyuSyukujituSettei"]:checked').val();
		$("#idRdoSyukujituSettei" + vIdx).val(0);
		$("#idSpanSyukujituSetteiDisp" + vIdx).text("");
		
		//選択(解除)・修正ボタン非表示
		$("#imgKihonSentakuGazoId" + vIdx).css("display", "none");
		$("#idShimeSyusei_" + vIdx).css("display", "none");
		$("#idSelHachuSoshinhoho_" + vIdx).css("display", "none");
		$("#idSelHachuSoshinhoho_" + vIdx).val(1); //仮で設定
	}
	//asChangeMeisai(vIdx);

}
<%
'************************************************************************
'*	JS関数名    : asChangeMeisai
'*	機能概要    : 明細行変更時フラグ立て処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeMeisai(vIdx) {
	//変更フラグを立てる
	$('#idhidMeisaiChangeFlag_' + vIdx).val(1);

}
<%
'************************************************************************
'*	JS関数名    : asGetHachubiDisp
'*	機能概要    : 発注締日表示内容取得処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asGetHachubiDisp(vIdx,xWeekIndex) {
	
	switch(vIdx -0){
		case -1:
			return " ";
			break;
		case 0:
			return "当日（" + asGetWeekDisp(xWeekIndex -0) + "）";
			break;
		case 1:
			return "前日（" + asGetWeekDisp(xWeekIndex -1) + "）";
			break;
		case 2:
			return "２日前（" + asGetWeekDisp(xWeekIndex -2) + "）";
			break;
		case 3:
			return "３日前（" + asGetWeekDisp(xWeekIndex -3) + "）";
			break;
		case 4:
			return "４日前（" + asGetWeekDisp(xWeekIndex -4) + "）";
			break;
		case 5:
			return "５日前（" + asGetWeekDisp(xWeekIndex -5) + "）";
			break;
		case 6:
			return "６日前（" + asGetWeekDisp(xWeekIndex -6) + "）";
			break;
		case 7:
			return "７日前（" + asGetWeekDisp(xWeekIndex -7) + "）";
			break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asGetWeekDisp
'*	機能概要    : 発注締日表示内容取得処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asGetWeekDisp(vIdx) {
	var xjIdx = vIdx;
	if(xjIdx < 0){
		if(xjIdx < -6){
			xjIdx = xjIdx + 14
		}else{
			xjIdx = xjIdx + 7
		}
	}
	//alert(xjIdx);
	switch(xjIdx){
		case -1:
			return "";
			break;
		case 0:
			return "日";
			break;
		case 1:
			return "月";
			break;
		case 2:
			return "火";
			break;
		case 3:
			return "水";
			break;
		case 4:
			return "木";
			break;
		case 5:
			return "金";
			break;
		case 6:
			return "土";
			break;
		case 7:
			return "日";
			break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asClickKihonHachusaki
'*	機能概要    : 基本発注先選択/解除押下処理
'*	引数        : vIdx 明細行、vShiiresakiKihonSettei 仕入先基本設定有無 (1 設定有り)、vEigyosyoKihonSettei 選択営業所が元々基本設定かどうか (1 設定営業所)、基本設定営業所名
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asClickKihonHachusaki(vIdx,vShiiresakiKihonSettei,vEigyosyoKihonSettei,vEigyosyoMei) {
	
	var xKihonSetteiKubun;
	
	if(vEigyosyoKihonSettei == 1){
	//基本設定解除ボタン押下時
	    if (!confirm("基本発注先の設定がなくなりますがよろしいですか？（発注先営業所選択が未設定の場合、発注不可となります）")) {
	        return;
	    }
	    //解除のみ
	    xKihonSetteiKubun = 3;
	}else{
	//選択ボタン押下時
		if(vShiiresakiKihonSettei == 1){
		//他に基本発注先設定がされている場合
		    if (!confirm("既に設定されている基本発注先は解除され、選択された営業所が新たな基本発注先となりますがよろしいですか？")) {
		        return;
		    }
	    	//解除＆基本設定
	    	xKihonSetteiKubun = 2;
		}else{
	    	//基本設定のみ（解除必要なし）
	    	xKihonSetteiKubun = 1;
	    }
	}
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//取引設定のチェックボックス on
	$('#chkTorihikiSettei_' + vIdx).prop("checked",true);

	//変更フラグon
	$('#idhidMeisaiChangeFlag_' + vIdx).val(1);

	
	//検索範囲セット
	var xSelPage   = $("#selMeisai_Page").val();
	var xGyoNoFrom = (xSelPage - 1) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
	var xGyoNoTo   = xSelPage * $("#selMeisai_MaxCount_Meisai").val();
	
    var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();
    
    //スクロール位置セット
    $("#hidScrollTop").val($("#divMeisaiScroll").scrollTop());
    
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_UPDATE_KIHON%>
		, hidSetteiTaisyoKbn		     : $("#hidSetteiTaisyoKbn").val()
	    , hidstrWkCreateDateTime	     : $("#hidstrWkCreateDateTime").val()
		, intGyoNoFrom				     : xGyoNoFrom
		, intGyoNoTo				     : xGyoNoTo
		, intSelPage				     : xSelPage
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount		     : $("#intMeisai_RcdCount").val()
		, intMeisaiCount                 : $("#hidMeisaiDataCount").val()
		, intGyoNoCsv                    : xObjCsv.GyoNoCsv
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intChkTorihikiSetteiCsv        : xObjCsv.ChkTorihikiSetteiCsv
		, intSelSoshinhohoCsv            : xObjCsv.SelSoshinhohoCsv
		, strHachubi0Csv                 : xObjCsv.Hachubi0Csv
		, strHachubi1Csv                 : xObjCsv.Hachubi1Csv
		, strHachubi2Csv                 : xObjCsv.Hachubi2Csv
		, strHachubi3Csv                 : xObjCsv.Hachubi3Csv
		, strHachubi4Csv                 : xObjCsv.Hachubi4Csv
		, strHachubi5Csv                 : xObjCsv.Hachubi5Csv
		, strHachubi6Csv                 : xObjCsv.Hachubi6Csv
		, strHachujikan0Csv              : xObjCsv.Hachujikan0Csv
		, strHachujikan1Csv              : xObjCsv.Hachujikan1Csv
		, strHachujikan2Csv              : xObjCsv.Hachujikan2Csv
		, strHachujikan3Csv              : xObjCsv.Hachujikan3Csv
		, strHachujikan4Csv              : xObjCsv.Hachujikan4Csv
		, strHachujikan5Csv              : xObjCsv.Hachujikan5Csv
		, strHachujikan6Csv              : xObjCsv.Hachujikan6Csv
		, intChkSyukujituHachuNohinCsv   : xObjCsv.ChkSyukujituHachuNohinCsv
		, intUpdateFlagCsv               : xObjCsv.UpdateFlagCsv
		, lngKihonUpdShiiresakiCD        : $('#idhidShiiresakiCD_' + vIdx).val()
		, intKihonUpdEigyosyoCD          : $('#idhidEigyosyoCD_' + vIdx).val()
		, intKihonUpdEigyosyoMei         : afAjaxSearch_EscapeSJIS(vEigyosyoMei)
		, intKihonSetteiKubun            : xKihonSetteiKubun
		, hidScrollTop                   : $("#hidScrollTop").val()
	}
	//asDebugShowMap(xDataMap, "asClickKihonHachusaki")
	$("#divMeisaiResult").load
		(  "../tmf700/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);

}

<%
'************************************************************************
'*	JS関数名    : afOpenShimeSetteiHojoPatternLayer
'*	機能概要    : 締設定パターン登録リンク押下処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afOpenShimeSetteiHojoPatternLayer() {
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	$("#divShimeSetteiLayer").html('');
	
	//タイトル設定
	$("#spanShimeSetteiLayerTitle").text("締設定パターン登録");
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST%>
	}
	//asDebugShowMap(xDataMap, "afShimeSetteiHojoPatternLayer")
	$("#divShimeSetteiLayer").load
		(  "../tmf700/meisai_ajax_shime_pattern_vbs.asp"
		  , xDataMap
		  , function(text, status) {afOpenShimeSetteiHojoPatternLayer_CallBack(text, status);}
		);

}
function afOpenShimeSetteiHojoPatternLayer_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し 
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			afShowLayer("divShimeSetteiFrame");
			break;
		}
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

<%
'************************************************************************
'*	JS関数名    : asCreateReflectShimePatternList
'*	機能概要    : 初期反映締設定パターンセレクト作成処理
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asCreateReflectShimePatternList() {
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
	}
	//asDebugShowMap(xDataMap, "asClickKihonHachusaki")
	$("#divReflectShimePatternList").load
		(  "../tmf700/shime_pattern_select_vbs.asp"
		  , xDataMap
		  , function(text, status) {asCreateReflectShimePatternList_CallBack(text, status);}
		);

}

function asCreateReflectShimePatternList_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			$("#divReflectShimePatternList").html('');
			$("#divMeisai").html('');
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し 
			$("#divReflectShimePatternList").html('');
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divReflectShimePatternList").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		$("#divReflectShimePatternList").html('');
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
}

<%
'************************************************************************
'*	JS関数名    : afOpenShimeSetteiHojoPatternModifyLayer
'*	機能概要    : 修正ボタン押下処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afOpenShimeSetteiHojoPatternModifyLayer(vIdx) {
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	$("#divShimeSetteiLayer").html('');
	
	//選択した行を保持
	$("#hidSelMeisaiRow").val(vIdx);
	
	//発注締日・発注締時間
	var xSelHachubi = "";
	var xSelHachujikan = "";
	
	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
		if(xIdx == 0) {
			xSelHachubi    = $('#idSelHachubiSettei_' + vIdx + '_' + xIdx).val();
			xSelHachujikan = $('#idSelHachujikanSettei_' + vIdx + '_' + xIdx).val();
		}else{
			xSelHachubi    = xSelHachubi + ',' + $('#idSelHachubiSettei_' + vIdx + '_' + xIdx).val();
			xSelHachujikan = xSelHachujikan + ',' + $('#idSelHachujikanSettei_' + vIdx + '_' + xIdx).val();
		}
	}
	
	//タイトル設定
	$("#spanShimeSetteiLayerTitle").text("締設定修正");
    	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_MODIFY%>
		, arrIntHachubi				     : xSelHachubi
		, arrStrHachujikan			     : xSelHachujikan
		, intChkSyukujituHachuNohin      : $("#idRdoSyukujituSettei" + vIdx).val()	//祝日発注納品
	}
	//asDebugShowMap(xDataMap, "afShimeSetteiHojoPatternLayer")
	$("#divShimeSetteiLayer").load
		(  "../tmf700/meisai_ajax_shime_pattern_vbs.asp"
		  , xDataMap
		  , function(text, status) {afOpenShimeSetteiHojoPatternModifyLayer_CallBack(text, status);}
		);

}
function afOpenShimeSetteiHojoPatternModifyLayer_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 明細Divを表示化
	afShowLayer("divShimeSetteiFrame");
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*	JS関数名    : imgKihonGazoOver
'*	機能概要    : 基本発注先画像マウスオーバーイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function imgKihonGazoOver(vIdx,vEigyosyoKihonSettei){
	if(vEigyosyoKihonSettei == 1){
		//基本設定解除ボタン時
		$("#imgKihonSentakuGazoId" + vIdx).attr("src","<%=P_CON_IMG_BTN_KAIJO_ON%>");
	}else{
		//選択ボタン時
		$("#imgKihonSentakuGazoId" + vIdx).attr("src","<%=P_CON_IMG_BTN_SENTAKU_ON%>");
	}
}
<%
'************************************************************************
'*	JS関数名    : imgKihonGazoOut
'*	機能概要    : 基本発注先画像マウスアウトイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function imgKihonGazoOut(vIdx,vEigyosyoKihonSettei){
	if(vEigyosyoKihonSettei == 1){
		//基本設定解除ボタン時
		$("#imgKihonSentakuGazoId" + vIdx).attr("src","<%=P_CON_IMG_BTN_KAIJO%>");
	}else{
		//選択ボタン時
		$("#imgKihonSentakuGazoId" + vIdx).attr("src","<%=P_CON_IMG_BTN_SENTAKU%>");
	}
}
<%
'************************************************************************
'*	JS関数名    : imgShimeSyuseiOver
'*	機能概要    : 締設定修正画像マウスオーバーイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function imgShimeSyuseiOver(vIdx){
	$("#idShimeSyusei_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SYUSEI_ON%>");
}
<%
'************************************************************************
'*	JS関数名    : imgShimeSyuseiOut
'*	機能概要    : 締設定修正画像マウスアウトイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function imgShimeSyuseiOut(vIdx){
	$("#idShimeSyusei_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SYUSEI%>");
}

<%
'************************************************************************
'*	JS関数名    : asScrollHeightControl
'*	機能概要    : スクロール高さ調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'*              : Rev 14.6.24 基本設定解除かつ発注F未締データ存在する仕入先がある場合、メッセージ表示分のみ高さ調整 by tamura
'************************************************************************
%>
function asScrollHeightControl(){
	<%'スクロール調整%>
	var xHeight;
	var xWidth;
	var xAlertMsgHeight;
	
	//基本発注先解除で未締データが存在する場合メッセージ分高さ調整
	if($("#hidShimeDataAlertMsg").val() == undefined){
		xAlertMsgHeight = 0
	}else{
		xAlertMsgHeight = $("#hidShimeDataAlertMsg").val()
	}
	if($("#hidSetteiTaisyoKbn").val() -0 == 0){
	//自社⇒発注先仕入先
		xHeight = $(window).height() - 340;
		xWidth  = $(window).width()  - 520;
		if (xHeight > (($("#hidMeisaiHyojiGyosu").val() * 28 -0) + ($("#hidShiiresakiHeaderHyojiGyosu").val() * 22 -0))){
			//縦スクロール分足す +18
			$("#divMeisaiHeader").width(xWidth);
			$("#divMeisaiScroll").width(xWidth);
			$("#divMeisaiScroll").height($("#hidMeisaiHyojiGyosu").val() * 28 + $("#hidShiiresakiHeaderHyojiGyosu").val() * 22 +18 - xAlertMsgHeight);
			$("#divLeftColumn").height($("#hidMeisaiHyojiGyosu").val() * 28 + $("#hidShiiresakiHeaderHyojiGyosu").val() * 22 - xAlertMsgHeight);
		}else{
			//横スクロール分ひく -18
			$("#divMeisaiHeader").width(xWidth -18);
			$("#divMeisaiScroll").width(xWidth);
			$("#divLeftColumn").height(xHeight -0 - 18 - xAlertMsgHeight);
			$("#divMeisaiScroll").height(xHeight - xAlertMsgHeight);
		}
	}else{
	//発注元仕入先⇒自社
		xHeight = $(window).height() -270;
		xWidth  = <%=xWidthHeader + 18%>;
		$("#divMeisaiScroll").width(xWidth);
		$("#divMeisaiScroll").height(xHeight);
	
	}
	
}
// -->
</script>
<%
End Sub
%>
