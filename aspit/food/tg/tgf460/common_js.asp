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
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>

<script type="text/javascript">
<!--

var apParameter;
	
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>


$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apParameter = cfCreateParameterObj("divDownloadConfig");
    apParameter.addCookieDef("chkSelectJissekizero_except");
    apMeisaiParameter = cfCreateParameterObj();
    })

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
				// 処理モードをセット
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_MEISAI%>";
				document.frmReload.submit();
				break;
			case "imgCmdPattern": <%'『パターン設定』（コマンド） '%>
				<%'処理モードをセット '%>
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
				document.frmReload.hidDataType.value = "<%= P_CON_DATA_MODE_TANAOROSHI%>";
				document.frmReload.submit();	
				break;	
			case "imgCmdConvert":	<%'『変換表設定』（コマンド） '%>
				<%'処理モードをセット '%>
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_CONVERT%>";
				document.frmReload.submit();
				break;	
			case "imgCmdUpdateHistory":	<%'『定期出力実行履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'定期出力実行履歴レイヤ表示'%>
				asOpenPopupUploadHistoryLayer();
				break;	
			case "imgCmdDownload":	<%'『ダウンロード』（コマンド） '%>
				//var Cookie = csLoadCookie("chkSelectJissekizero_except", 0);
				apParameter.saveCookie();
				csSaveCookie("chkSelectJissekizero_except", frmConfig.chkSelectJissekizero_except.value );
				<%'ダウンロード処理 '%>
				asDownloadMeisai();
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
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asCheckSearchConfig() {

	if ($("#hidDataType").val() != "<%=P_CON_DATA_MODE_FURIKAE %>") {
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
		
	} else {
		if ($("#idMotoChikuSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替元地区"));
			return false;
		}
		if ($("#idSakiChikuSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替先地区"));
			return false;
		}
		if ($("#idMotoGyotaiSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替元業態"));
			return false;
		}
		if ($("#idSakiGyotaiSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替先業態"));
			return false;
		}
		if ($("#idMotoTenpoSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替元店舗"));
			return false;
		}
		if ($("#idSakiTenpoSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替先店舗"));
			return false;
		}
		if ($("#idMotoBumonSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替元部門"));
			return false;
		}	
		if ($("#idSakiBumonSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替先部門"));
			return false;
		}
		if ($("#idMotoKamokuSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替元科目"));
			return false;
		}		
		if ($("#idSakiKamokuSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"振替先科目"));
			return false;
		}		
	}
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_FURIKAE%>" || $("#hidDataType").val() == "<%=P_CON_DATA_MODE_HAIKI %>" || $("#hidDataType").val() == "<%=P_CON_DATA_MODE_URIAGE %>") {
		if ($("#idMenuGroupSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"メニューグループ"));
			return false;
		}	
		if ($("#idMenuBumonSelector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"メニュー部門"));
			return false;
		}
		if ($("#idMenuBunrui1Selector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"メニュー分類1"));
			return false;
		}		
		if ($("#idMenuBunrui2Selector").val() == null) { 
			alert(cfReplaceMessage(MSG_ERR001,"メニュー分類2"));
			return false;
		}			
	}
	if ($("#idDaiChuBunruiSelector").val() == null) { 
		alert(cfReplaceMessage(MSG_ERR001,"食材分類"));
		return false;
	}			
}

<%
'************************************************************************
'*	Javascript関数名: asCheckCodeConfig
'*	機能概要		: メニューコード(名称)・食材コード(名称)の入力チェック
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asCheckCodeConfig() {
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_FURIKAE%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_HAIKI%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_URIAGE%>") {
		<%'メニューコードチェック'%>
		if (!cfValidateIsSyokuzaiCd_ById("txtMenuCodeFrom",$("#txtMenuCodeFrom").text,true)) {
			return false;
		}
		if (!cfValidateIsSyokuzaiCd_ById("txtMenuCodeTo",$("#txtMenuCodeTo").text,true)) {
			return false;
		}
		if ($("#txtMenuCodeMulti").val() != "") {
			cfValidateSQL_ById("txtMenuCodeMulti");
		}
		if (!cfValidateIsHankaku_ById("txtMenuCodeMulti")) {
			return false;
		}
		var xMenuCode_text = $("#txtMenuCodeMulti").val();
		var xMenuCodeList = xMenuCode_text.split(/\r\n|\r|\n/);
		xMenuCodeList.sort();
		xMenuCodeList = jQuery.unique(xMenuCodeList);
		for (i = 0; i < xMenuCodeList.length; i++) {
			if (xMenuCodeList[i].length > 20) {
				alert("メニューコードは半角20文字で入力してください。");
				return false;
			}
		}
		$("#txtMenuCodeMulti").val(xMenuCodeList.join("\n"));
			
		<%'メニューコード大小チェック'%>
		if ($("#txtMenuCodeTo").val() != "") {
			if ($("#txtMenuCodeFrom").val() > $("#txtMenuCodeTo").val()) {
				alert("<%= MSG_ERR003%>");
				return false;
			}
		}
		<%'メニュー名称SQLチェック'%>
		if ($("#txtMenuName").val() != "") {
			cfValidateSQL_ById("txtMenuName");
		}
		<%'メニュー名称文字数チェック'%>
		if (!cfValidateLength_ById("txtMenuName",50)) {
			return false;
		}
	}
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
	xShokuzaiCodeList.sort();
	xShokuzaiCodeList = jQuery.unique(xShokuzaiCodeList);
	for (i = 0; i < xShokuzaiCodeList.length; i++) {
		if (xShokuzaiCodeList[i].length > 20) {
			alert("食材コードは半角20文字で入力してください。");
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
	<%'メニュー名称文字数チェック'%>
	if (!cfValidateLength_ById("txtShokuzaiName",50)) {
		return false;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeMenuCode
'*  機能概要    : 入力メニューコード区分変更処理(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asChangeMenuCode() {

	var xMenuCdKbn = $("input[name=rdoMenuCodeSitei]:checked").val();
	
	switch (xMenuCdKbn) {

	//【値指定】
	case "<% = P_CON_MENU_CODE_VALUE%>":
		$("#txtMenuCodeMulti").val("");
		$("#txtMenuCodeTo").val("");	
		$("#txtMenuCodeMulti").hide();
		$("#txtMenuCodeTo").prop("disabled",true);
		$("#txtMenuCodeFrom").show();
		break;
			
	//【複数指定】
	case "<% = P_CON_MENU_CODE_MULTI%>":
		$("#txtMenuCodeTo").val("");	
		$("#txtMenuCodeFrom").val("");		
		$("#txtMenuCodeTo").prop("disabled",true);
		$("#txtMenuCodeFrom").hide();
		$("#txtMenuCodeMulti").show();
		break;
		
	//【前方一致】
	case "<% = P_CON_MENU_CODE_MATCH%>": 
		$("#txtMenuCodeMulti").val("");
		$("#txtMenuCodeTo").val("");
		$("#txtMenuCodeMulti").hide();
		$("#txtMenuCodeTo").prop("disabled",true);
		$("#txtMenuCodeFrom").show();
		break;
		
	//【範囲指定】
	case "<% = P_CON_MENU_CODE_RANGE%>": 
		$("#txtMenuCodeMulti").val("");
		$("#txtMenuCodeMulti").hide();
		$("#txtMenuCodeTo").prop("disabled",false);
		$("#txtMenuCodeFrom").show();		
		break;		
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCode
'*  機能概要    : 入力食材コード区分変更処理(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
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
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : 定期出力実行履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	<%' レイヤ非表示化 '%>
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, strShoriId		: vstrShoriId
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer");
	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayerMeisai").load
		(  "../tgf460/downloadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			<%' 5秒後にリロード '%>
			setTimeout(function(){asOpenPopupUploadHistoryLayer(xReloadShoriId);}, 5000);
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
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

-->
</script>
<%
End Sub
%>