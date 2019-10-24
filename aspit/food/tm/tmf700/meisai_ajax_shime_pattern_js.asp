<!-- meisai_ajax_shime_pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_ShimePattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ShimePattern() 
'*  機能概要    : 明細結果画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

	//閉じる前にアラート
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
 	var funDefCfClosePopup = cfClosePopup;
	var xChangeFlag = 0;
 	cfClosePopup = function() {
		for (var jIdx = 0; jIdx < 5 ; jIdx++) {
			if ($('#idShimePatternMeisaiChangeFlag_' + jIdx).val() == 1) {
				xChangeFlag = 1;
				break;
			}
		}
		if (xChangeFlag == 1){
			if (!confirm("入力中のデータは破棄されますがよろしいですか？")) {
				//いいえの場合は、処理行わない
			}else{
				funcOriginal();
 				cfClosePopup = funDefCfClosePopup;
			}
 		}else{
 			funcOriginal();
 			cfClosePopup = funDefCfClosePopup;
 		}
 	}
<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asShimePatternUpdate
'*	機能概要    : 締設定パターン登録画面での更新ボタン押下処理（ajax画面更新）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asShimePatternUpdate() {
	// ajaxWait画像を表示
	afAjaxWaitShow()
    //更新画像非表示
	$("#imgShimePatternKoshin").hide();
    //入力チェック
    if (afInputShimePatternCheck() == false){
		// ajaxWait画面非表示化
		afAjaxWaitHide();
    	$("#imgShimePatternKoshin").show();
    	return false;
    }
    
	//$("#divShimeSetteiLayer").hide();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
    var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWorkShimePattern();
    
    //変更フラグを初期化
    for (var jIdx = 0; jIdx < 5 ; jIdx++) {
		$('#idShimePatternMeisaiChangeFlag_' + jIdx).val(0);
	}
    
	// 一番上にScrollTopさせる
	scrollTo(0,1);
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST_REGIST%>
		, intShimePatternCDCsv           : xObjCsv.ShimePatternCDCsv
		, strShimePatternMeiCsv          : afAjaxSearch_EscapeSJIS(xObjCsv.ShimePatternMeiCsv)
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
	}
	//asDebugShowMap(xDataMap, "asShimePatternUpdate")
	$("#divShimeSetteiPatternRegistRegist").load
		(  "../tmf700/meisai_ajax_shime_pattern_vbs.asp"
		  , xDataMap
		  , function(text, status) {asShimePatternUpdate_CallBack(text, status);}
		);
}

function asShimePatternUpdate_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			$("#divShimePatternResult").html('');
			$("#divShimeSetteiPatternRegistRegist").html('');
			$("#cellShimeSetteiPatternLayer_Message").html("<%= MSG_ERR001%>");
			$("#divShimeSetteiPatternLayer_Message").show();
			break;
		case 'data_none':	// 検索データ無し 
			$("#divShimePatternResult").html('');
			$("#divShimeSetteiPatternRegistRegist").html('');
			$("#cellShimeSetteiPatternLayer_Message").html("<%= MSG_ERR001%>");
			$("#divShimeSetteiPatternLayer_Message").show();
			break;
		default:	// 正常終了		
			//反映締設定パターンリスト作成
			asCreateReflectShimePatternList()
			// 明細Divを表示化
			$("#divShimePatternResult").html('');
			$("#divShimeSetteiPatternRegistRegist").html('');
			$("#cellShimeSetteiPatternLayer_Message").html("<%= MSG_INF001%>");
			$("#divShimeSetteiPatternLayer_Message").show();
			break;
		}
	} else {
		// ajaxエラー
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
			$("#imgShimePatternKoshin").html('');
			$("#divShimeSetteiPatternRegistRegist").html('');
			$("#cellShimeSetteiPatternLayer_Message").html("<%= MSG_ERR001%>");
			$("#divShimeSetteiPatternLayer_Message").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asChangeShimePatternMeisai
'*	機能概要    : 締設定明細行変更時フラグ立て処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeShimePatternMeisai(vIdx) {
	//変更フラグを立てる
	$('#idShimePatternMeisaiChangeFlag_' + vIdx).val(1);

}
<%
'************************************************************************
'*	JS関数名    : afInputShimePatternCheck
'*	機能概要    : 締設定情報チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afInputShimePatternCheck()
{
	var xInputShimenitijiExsist	//締日時選択フラグ(パターン名称必須チェック用)
	var xInputShimejikanExsist	//締時間選択フラグ(パターン名称必須チェック用)
	var xBackShime
	var xTempIdx
	var xTaisyobi
	var xTempMei
	
    for (var jIdx = 0; jIdx < 5 ; jIdx++) {
    	xInputShimenitijiExsist = 0;
    	xInputShimejikanExsist  = 0;
    	xTempMei = "idTxtShimePatternMei_" + jIdx;
    	//パターン名称桁数チェック	
		if (cfValidateZenkakuLength_ById(xTempMei,50)==false){return false;}
    	//発注締日・発注締時間
    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
    		if($('#idSelShimePattern_' + jIdx + '_' + xIdx).val() != -1){
    			xInputShimenitijiExsist = 1;
    		}
    		//締日チェック
    		if ($('#idSelShimePattern_' + jIdx + '_' + xIdx).val() != -1){
    			//関連チェック
    			xTaisyobi = xIdx - $('#idSelShimePattern_' + jIdx + '_' + xIdx).val();
    			if (xTaisyobi < 0){
    				xTaisyobi = xTaisyobi + 7;
    			} 
    			
    			//締日妥当性チェック
	    		for (var xBackIdx = 1; xIdx < 7 ; xBackIdx++) {
	    			xTempIdx = xIdx - xBackIdx -0;
	    			if (xTempIdx < 0){
	    				xTempIdx = xTempIdx + 7;
	    			} 
    				//チェック処理
    				if ($('#idSelShimePattern_' + jIdx + '_' + xTempIdx).val() != -1){
	    				if(($('#idSelShimePattern_' + jIdx + '_' + xTempIdx).val() -0) < ($('#idSelShimePattern_' + jIdx + '_' + xIdx).val() - xBackIdx -0)){
	    					$('#divShimePatternRegistKoteiMeisai').scrollLeft(0);
	    					alert("設定内容が不正です");
	    					$('#idSelShimePattern_' + jIdx + '_' + xIdx).focus();
	    					return false;
	    				}
	    				break;
	    			}
	    		}
	    	}
    	}
    	//発注締日・発注締時間
    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
    		//締日チェック
    		if ($('#idSelShimePattern_' + jIdx + '_' + xIdx).val() != -1){
    			//関連チェック
    			xTaisyobi = xIdx - $('#idSelShimePattern_' + jIdx + '_' + xIdx).val();
    			if (xTaisyobi < 0){
    				xTaisyobi = xTaisyobi + 7;
    			} 
    			
	    		//締時間チェック
    			if($('#idSelShimePatternHachujikanSettei_' + jIdx + '_' + xTaisyobi).val() == ""){
					$('#divShimePatternRegistKoteiMeisai').scrollLeft(614);	//この部分のスクロール最大 714なので、 祝日部省く
    				alert("発注締日に設定された曜日は締時間の設定が必須です");
    				$('#idSelShimePatternHachujikanSettei_' + jIdx + '_' + xTaisyobi).focus();
    				return false;
    			}
	    	}
	    	//締時間存在
    		if($('#idSelShimePatternHachujikanSettei_' + jIdx + '_' + xIdx).val() != ""){
    			xInputShimejikanExsist = 1;
    		}
    	}
    
    	//パターン名称必須チェック
    	if(xInputShimenitijiExsist == 1 || xInputShimejikanExsist == 1){
    		if ($('#idTxtShimePatternMei_' + jIdx).val() == ""){
    			$('#divShimePatternRegistKoteiMeisai').scrollLeft(0);
    			alert("パターン名称が未入力です");
    			$('#idTxtShimePatternMei_' + jIdx).focus();
    			return false;
    		}
    	}
	    //締日必須チェック
	    if ($('#idTxtShimePatternMei_' + jIdx).val() != "" && xInputShimejikanExsist == 0){
	    	$('#divShimePatternRegistKoteiMeisai').scrollLeft(0);
	    	alert("納品可能曜日が未入力です");
	    	return false;
	    }
    
    }
    
    
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afCreateCsvForUpdateWorkShimePattern
'*	機能概要    : ワーク更新情報をCSV形式で生成
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afCreateCsvForUpdateWorkShimePattern() {
    var xShimePatternCDCsv         = '';     //締設定パターンCD
    var xShimePatternMeiCsv        = '';     //締設定パターン名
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
    

    for (var jIdx = 0; jIdx < 5 ; jIdx++) {
        if (jIdx != 0) {
            xShimePatternCDCsv         += ',';
            xShimePatternMeiCsv        += ',';
	    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
	    		eval("xHachubi" + xIdx + "Csv += ','");
	    		eval("xHachujikan" + xIdx + "Csv += ','");
	    	}
            xChkSyukujituHachuNohinCsv   += ',';
        }
        //パターンCD
        xShimePatternCDCsv   += $('#idTxtShimePatternCd_' + jIdx).val();
        //パターン名称
        xShimePatternMeiCsv     += $('#idTxtShimePatternMei_' + jIdx).val();
    	//発注締日・発注締時間
    	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
    		//alert($('#idSelShimePattern_' + jIdx + '_' + xIdx).val());
    		//alert($('#idSelShimePatternHachujikanSettei_' + jIdx + '_' + xIdx).val());
    		eval("xHachubi" + xIdx + "Csv += " + $('#idSelShimePattern_' + jIdx + '_' + xIdx).val());
    		eval("xHachujikan" + xIdx + "Csv += '" + $('#idSelShimePatternHachujikanSettei_' + jIdx + '_' + xIdx).val() + "'");
    	}
    	//祝日発注納品
    	if ($('#rdoShimePatternSyukujituSettei_1_' + jIdx).prop("checked") == true){
    		xChkSyukujituHachuNohinCsv += 1;
    	}else{
    		xChkSyukujituHachuNohinCsv += 0;
    	}
    }
    return{ShimePatternCDCsv:xShimePatternCDCsv
          ,ShimePatternMeiCsv:xShimePatternMeiCsv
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
          };
}

<%
'************************************************************************
'*	JS関数名    : asChangeShimePatternMeisai
'*	機能概要    : 締設定明細行変更時フラグ立て処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeShimePatternMeisai(vIdx) {
	//変更フラグを立てる
	$('#idShimePatternMeisaiChangeFlag_' + vIdx).val(1);

}
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_ShimePatternModify()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ShimePatternModify() 
'*  機能概要    : 締設定修正画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>

<script type="text/javascript">
<!--
	//閉じる前にアラート
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
 	var funDefCfClosePopup = cfClosePopup;
 	cfClosePopup = function() {
		if ($('#idShimePatternMeisaiChangeFlag').val() == 1) {
			if (!confirm("入力中のデータは破棄されますがよろしいですか？")) {
				//いいえの場合は、処理行わない
			}else{
				funcOriginal();
 				cfClosePopup = funDefCfClosePopup;
			}
		}else{
			funcOriginal();
			cfClosePopup = funDefCfClosePopup;
		}
 	}
<%
'************************************************************************
'*	JS関数名    : asReflectShimeSettei
'*	機能概要    : 締設定内容反映処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asReflectShimeSettei(vIdx,vJiyu) {
	
	
	if(vJiyu){
		//基本設定部入力チェック
		if (afInputShimePatternReflectCheck() == false){
			return false;
		}
		//選択行を取得
		var xSelMeisaiRow = $("#hidSelMeisaiRow").val();
		
		//取引設定チェックが"on"の場合確認メッセージ表示
		if($('#chkTorihikiSettei_' + xSelMeisaiRow).prop("checked") == true){
		    if (!confirm("取引設定を上書きしてよろしいですか？")) {
		        return;
		    }
		}else{
			//チェックがない場合はチェック
		    $('#chkTorihikiSettei_' + xSelMeisaiRow).prop('checked',true);
		}
		//発注締日・発注締時間
		for (var xIdx = 0; xIdx < 7 ; xIdx++) {
			$('#idSpanDispHachubiDispSettei_' + xSelMeisaiRow + '_' + xIdx).text(asGetHachubiDisp($("#idSelJiyuHachubiSettei_" + xIdx).val() -0,xIdx));
			$('#idSelHachubiSettei_' + xSelMeisaiRow + '_' + xIdx).val($("#idSelJiyuHachubiSettei_" + xIdx).val());
			$('#idSpanDispHachujikanDispSettei_' + xSelMeisaiRow + '_' + xIdx).text($("#idSelJiyuHachujikanSettei_" + xIdx).val());
			$('#idSelHachujikanSettei_' + xSelMeisaiRow + '_' + xIdx).val($("#idSelJiyuHachujikanSettei_" + xIdx).val());
		}
		//祝日発注納品
		var xCheck = $('input[name="rdoJiyuSyukujituSettei"]:checked').val();
		$("#idRdoSyukujituSettei" + xSelMeisaiRow).val(xCheck);
		
		if(xCheck == 1){
			$("#idSpanSyukujituSetteiDisp" + xSelMeisaiRow).text("可");
		}else{
			$("#idSpanSyukujituSetteiDisp" + xSelMeisaiRow).text("不可");
		}
	}else{
		//選択行を取得
		var xSelMeisaiRow = $("#hidSelMeisaiRow").val();
		
		//取引設定チェックが"on"の場合確認メッセージ表示
		if($('#chkTorihikiSettei_' + xSelMeisaiRow).prop("checked") == true){
		    if (!confirm("取引設定を上書きしてよろしいですか？")) {
		        return;
		    }
		}else{
			//チェックがない場合はチェック
		    $('#chkTorihikiSettei_' + xSelMeisaiRow).prop('checked',true);
		}
		//発注締日・発注締時間
		for (var xIdx = 0; xIdx < 7 ; xIdx++) {
			$('#idSpanDispHachubiDispSettei_' + xSelMeisaiRow + '_' + xIdx).text($("#idSpanShimePatternDisp_" + vIdx + "_" + xIdx).text());
			$('#idSelHachubiSettei_' + xSelMeisaiRow + '_' + xIdx).val($("#idSelShimePattern_" + vIdx + "_" + xIdx).val());
			$('#idSpanDispHachujikanDispSettei_' + xSelMeisaiRow + '_' + xIdx).text($("#idSpanShimePatternDispHachujikanDispSettei_" + vIdx + "_" + xIdx).text());
			$('#idSelHachujikanSettei_' + xSelMeisaiRow + '_' + xIdx).val($("#idSelShimePatternHachujikanSettei_" + vIdx + "_" + xIdx).val());
		}
		//祝日発注納品
		var xCheck = $("#idRdoShimePatternSyukujituSettei" + vIdx).val();
		$("#idRdoSyukujituSettei" + xSelMeisaiRow).val(xCheck);
		
		if(xCheck == 1){
			$("#idSpanSyukujituSetteiDisp" + xSelMeisaiRow).text("可");
		}else{
			$("#idSpanSyukujituSetteiDisp" + xSelMeisaiRow).text("不可");
		}
	}
	//ワーク更新対象フラグ
	asChangeMeisai(xSelMeisaiRow);
	//変更フラグを立てる
	$('#idShimePatternMeisaiChangeFlag').val(0);
	//レイヤー閉じる
	cfClosePopup()
}

<%
'************************************************************************
'*	JS関数名    : afInputShimePatternReflectCheck
'*	機能概要    : 締設定情報チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function afInputShimePatternReflectCheck(){
	var xInputShimenitijiExsist	//締日時選択フラグ(パターン名称必須チェック用)
	var xInputShimejikanExsist	//締時間選択フラグ(パターン名称必須チェック用)
	var xBackShime
	var xTempIdx
	var xTaisyobi
	
	xInputShimenitijiExsist = 0;
	xInputShimejikanExsist  = 0;
	//発注締日・発注締時間
	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
		if($('#idSelJiyuHachubiSettei_' + xIdx).val() != -1){
			xInputShimenitijiExsist = 1;
		}
		//締日チェック
		if ($('#idSelJiyuHachubiSettei_' + xIdx).val() != -1){
			//関連チェック
			xTaisyobi = xIdx - $('#idSelJiyuHachubiSettei_' + xIdx).val();
			if (xTaisyobi < 0){
				xTaisyobi = xTaisyobi + 7;
			} 
			//締日妥当性チェック
    		for (var xBackIdx = 1; xIdx < 7 ; xBackIdx++) {
    			xTempIdx = xIdx - xBackIdx -0;
    			if (xTempIdx < 0){
    				xTempIdx = xTempIdx + 7;
    			} 
				//チェック処理
				if ($('#idSelJiyuHachubiSettei_' + xTempIdx).val() != -1){
    				if(($('#idSelJiyuHachubiSettei_' + xTempIdx).val() -0) < ($('#idSelJiyuHachubiSettei_' + xIdx).val() - xBackIdx -0)){
    					$('#divShimePatternRegistKoteiMeisai').scrollLeft(0);
    					alert("設定内容が不正です");
    					$('#idSelJiyuHachubiSettei_' + xIdx).focus();
    					return false;
    				}
    				break;
    			}
    		}
    	}
	}
    	
	for (var xIdx = 0; xIdx < 7 ; xIdx++) {
		if($('#idSelJiyuHachujikanSettei_' + xIdx).val() != ""){
			xInputShimejikanExsist = 1;
		}
		//締時間チェック
		if ($('#idSelJiyuHachubiSettei_' + xIdx).val() != -1){
			//関連チェック
			xTaisyobi = xIdx - $('#idSelJiyuHachubiSettei_' + xIdx).val();
			if (xTaisyobi < 0){
				xTaisyobi = xTaisyobi + 7;
			} 
			if($('#idSelJiyuHachujikanSettei_' + xTaisyobi).val() == ""){
				$('#divShimePatternRegistKoteiMeisai').scrollLeft(614);	//この部分のスクロール最大 714なので、 祝日部省く
				alert("発注締日に設定された曜日は締時間の設定が必須です");
				$('#idSelJiyuHachujikanSettei_' + xTaisyobi).focus();
				return false;
			}
    	}
	}
	
    //締日必須チェック
    if (xInputShimejikanExsist == 0){
    	alert("納品可能曜日が未入力です");
    	return false;
    }

    
    
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeShimePatternMeisai
'*	機能概要    : 締設定明細行変更時フラグ立て処理
'*	引数        : vIdx
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeShimePatternMeisai(vIdx) {
	//変更フラグを立てる
	$('#idShimePatternMeisaiChangeFlag').val(1);

}
// -->
</script>
<%
End Sub
%>