<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 共通ののJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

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
			case "imgCmdJoken":	<%'『条件設定』（コマンド） '%>
				<%'処理モードをセット ' %>
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_MEISAI%>";
				document.frmReload.submit();
				break;
			case "imgCmdPattern": <%'『パターン設定』（コマンド） '%>
				<%'処理モードをセット '%>
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
				document.frmReload.submit();	
				break;	
			case "imgCmdConvert":	<%'『変換表設定』（コマンド） '%>
				<%'処理モードをセット '%>
				frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_CONVERT%>";
				frmReload.submit();
				break;	
			case "imgCmdUpdateHistory":	<%'『定期出力実行履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'定期出力実行履歴レイヤ表示'%>
				asOpenPopupDownloadHistoryLayer();
				break;	
			case "imgCmdDownloadExecuteHistory":	<%'『ダウンロード実行履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'ダウンロード実行履歴レイヤ表示'%>
				asOpenPopupDownloadExecuteHistory();
				break;	
			case "imgCmdDownload":	<%'『ダウンロード』（コマンド） '%>
				<%'出力項目選択レイヤ表示 '%>
				asOpenPopupKoumokuSelectLayer();
				break;						
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	// コマンド部の横幅調整
	csSetCommandWidth();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%
'************************************************************************
'*	Javascript関数名: asCheckSearchConfig
'*	機能概要		: セレクトボックスの入力チェック
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asCheckSearchConfig() {

	if ($("#hidComType").val() != "<%=CON_TENPO %>") {
		if ($("#idChikuSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"地区"));
			return false;
		}
		if ($("#idGyotaiSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"業態"));
			return false;
		}
		if ($("#idTenpoSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"店舗"));
			return false;
		}
	}
	if ($("#idBumonSelector").val() == null) { 
		alert(cfReplaceMessage(MSG_ERR001,"部門"));
		return false;
	}
	if ($("#idKamokuSelector").val() == null) { 
		alert(cfReplaceMessage(MSG_ERR001,"科目"));
		return false;
	}	
	if ($("#idShiiresakiSelector").val() == null) { 
		alert(cfReplaceMessage(MSG_ERR001,"仕入先"));
		return false;
	}
	if ($("#idDaiChuBunruiSelector").val() == null) { 
		alert(cfReplaceMessage(MSG_ERR001,"食材分類"));
		return false;
	}			
}

<%
'************************************************************************
'*	関数名      : asCheckCodeConfig
'*	機能概要    : 食材コード(名称)の入力チェック
'*	引数        : vIdx：削除行INDEX
'*	備考        :
'*	更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'************************************************************************
%>
function asCheckCodeConfig() {
	<%'食材コードチェック'%>
	if (!cfValidateIsSyokuzaiCd_ById("txtShokuzaiCodeFrom",$("#txtShokuzaiCodeFrom").text,true)) {
		return false;
	}	
	if (!cfValidateIsSyokuzaiCd_ById("txtShokuzaiCodeTo",$("#txtShokuzaiCodeTo").text,true)) {
		return false;
	}
	if ($("#txtShokuzaiCodeMulti").val() != "") {
		cfValidateSQL_ById("txtShokuzaiCodeMulti");
	}
	if (!cfValidateIsHankaku_ById("txtShokuzaiCodeMulti")) {
		return false;
	}
	var xShokuzaiCode_text = $("#txtShokuzaiCodeMulti").val();
	var xShokuzaiCodeList = xShokuzaiCode_text.split(/\r\n|\r|\n/);
	xShokuzaiCodeList = _.filter(xShokuzaiCodeList, function(str) {return (str != "")});
	xShokuzaiCodeList.sort();
	xShokuzaiCodeList = jQuery.unique(xShokuzaiCodeList);
	for (i = 0; i < xShokuzaiCodeList.length; i++) {
		if (xShokuzaiCodeList[i].length > 13) {
			alert("食材コードは半角13文字で入力してください。");
			return false;
		}
	}
	$("#txtShokuzaiCodeMulti").val(xShokuzaiCodeList.join("\n"));
	
	<%'食材コード大小チェック'%>
	if ($("#txtShokuzaiCodeTo").val() != "") {
		if ($("#txtShokuzaiCodeFrom").val() > $("#txtShokuzaiCodeTo").val()) {
			alert("<%= MSG_ERR003%>");
			return false;
		}
	}	
	<%'食材名称SQLチェック'%>
	if ($("#txtShokuzaiName").val() != "") {
		cfValidateSQL_ById("txtShokuzaiName");	
	}
	<%'食材名称文字数チェック'%>
	if (!cfValidateLength_ById("txtShokuzaiName",50)) {
		return false;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCode
'*  機能概要    : 入力食材コード区分変更処理(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asChangeShokuzaiCode() {

	var xShokuzaiCdKbn = $("input[name=rdoShokuzaiCodeSitei]:checked").val();
	
	switch (xShokuzaiCdKbn) {

	//【値指定】
	case "<% = P_CON_SHOKUZAI_CODE_VALUE%>":
		$("#txtShokuzaiCodeMulti").val("");
		$("#txtShokuzaiCodeTo").val("");		
		$("#txtShokuzaiCodeMulti").hide();
		$("#txtShokuzaiCodeTo").prop("disabled",true);
		$("#txtShokuzaiCodeFrom").show();
		break;
			
	//【複数指定】
	case "<% = P_CON_SHOKUZAI_CODE_MULTI%>":
		$("#txtShokuzaiCodeFrom").val("");
		$("#txtShokuzaiCodeTo").val("");		
		$("#txtShokuzaiCodeTo").prop("disabled",true);
		$("#txtShokuzaiCodeFrom").hide();
		$("#txtShokuzaiCodeMulti").show();		
		break;
		
	//【前方一致】
	case "<% = P_CON_SHOKUZAI_CODE_MATCH%>": 
		$("#txtShokuzaiCodeMulti").val("");
		$("#txtShokuzaiCodeTo").val("");			
		$("#txtShokuzaiCodeMulti").hide();
		$("#txtShokuzaiCodeTo").prop("disabled",true);
		$("#txtShokuzaiCodeFrom").show();
		break;
		
	//【範囲指定】
	case "<% = P_CON_SHOKUZAI_CODE_RANGE%>": 
		$("#txtShokuzaiCodeMulti").val("");	
		$("#txtShokuzaiCodeMulti").hide();
		$("#txtShokuzaiCodeTo").prop("disabled",false);
		$("#txtShokuzaiCodeFrom").show();		
		break;		
	}
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDownloadHistoryLayer
'*  機能概要    : 定期出力実行履歴レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 関数名変更・不要処理削除 by 吉村
'************************************************************************
%>
function asOpenPopupDownloadHistoryLayer() {
	<%' レイヤ非表示化 '%>
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
	}
	asDebugShowMap(xDataMap, "asOpenPopupDownloadHistoryLayer");
	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayerMeisai").load
		(  "../tsf170/downloadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupDownloadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupDownloadHistoryLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadHistoryLayer");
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
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}


<%
'************************************************************************
'*  JS関数名    : asDownloadFile_DownloadHistoryLayer
'*  機能概要    : 定期出力実行履歴レイヤでのダウンロード処理
'*  引数        : vPatternCd  : ﾊﾟﾀｰﾝCD
'*              : vBeginDate  : 処理開始日時
'*              : vTenpoCd    : 店舗CD
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) バグ修正・downloadHistory_layer_js.aspから移動、関数名も変更 by 吉村
'************************************************************************
%>
function asDownloadFile_DownloadHistoryLayer(vPatternCd, vBeginDate, vTenpoCd) {
    $("#downloadHistory_layer_PatternCd").val(vPatternCd);
    $("#downloadHistory_layer_BeginDate").val(vBeginDate);
    $("#downloadHistory_layer_TenpoCd").val(vTenpoCd);
    frmDownload_DownloadHistoryLayer.submit();
}
<%
'************************************************************************
'*  JS関数名    : asChangePatternSelect_DownloadHistoryLayer
'*  機能概要    : 定期出力実行履歴レイヤのパターン選択時処理
'*  引数        : vPatternCd  : ﾊﾟﾀｰﾝCD
'*              : vBeginDate  : 処理開始日時
'*              : vTenpoCd    : 店舗CD
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) downloadHistory_layer_js.aspから移動、関数名も変更 by 吉村
'************************************************************************
%>
function asChangePatternSelect_DownloadHistoryLayer() {

 	var xDataMap = {
		  intPatternCd      : $("#idPatternList").val()
		  , strLogName		: $("#hidLogName").val()
	} 
	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayerMeisai").load
		(  "../tsf170/downloadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupDownloadHistoryLayer_CallBack(text, status);}
		);	  
}

-->
</script>
<%
End Sub
%>