<!-- copy_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Copy() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
	'共通使用DIV
	Call csCommonDivHtml()

	'地区セレクトボックスを利用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用(複写元)
	Call csIncludeTenpoSelectHeader_Param("idHukusyaMotoTenpoSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用(複写先)
	Call csIncludeTenpoSelectHeader_Param("idHukusyaSakiTenpoSelector", apblnConst_DebugMode)

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)

%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asKensakuCheckInput() == false) {break;};
				
				// 検索実行
				asCopyMeisaiSearch();
				break;
				
			case "imgCmdUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asKousinCheckInput() == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}
				
				// 検索実行
				afCopyMeisaiUpdate();
				break;
				
			case "imgCmdReturn":	// 『戻る』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    <%' 複写先絞り込み条件ラジオボタン変更時処理 %>
	$("input[name=rdoShiborikomi]").click(asChangeShiborikomiMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdReturn]").css("display", "block");
	$("img[name=imgCmdUpdate]").css("display", "none");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : function asKensakuCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asKensakuCheckInput(){
	if ($("input[name=rdoShiborikomi]:checked").val() == 0){ 	//複写絞り込み条件で店舗を選択
		// ◆複写先店舗選択ﾁｪｯｸ
		if (frmKensaku.idHukusyaSakiTenpoSelector.value==''){
			alert(cfReplaceMessage(MSG_ERR001, '複写先店舗名'));
			return false;
		}
	}else{														//複写絞り込み条件で地区/業態を選択
		// ◆複写先地区名選択ﾁｪｯｸ
		if (frmKensaku.idChikuSelector.value==''){
			alert(cfReplaceMessage(MSG_ERR001, '複写先地区名'));
			return false;
		}

		// ◆複写先業態名選択ﾁｪｯｸ
		if (frmKensaku.idGyotaiSelector.value==''){
			alert(cfReplaceMessage(MSG_ERR001, '複写先業態名'));
			return false;
		}
	}

}

<%
'************************************************************************
'*	JS関数名    : function asKousinCheckInput
'*	機能概要    : 明細部の入力チェック(更新)
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asKousinCheckInput(){	
    for (var xIdx = 0 ;xIdx <= ($("#hidHukusyaKensu").val()); xIdx++){ 
		 if($("#chkSentaku_" + xIdx +":checked").val()){  //選択
			return true;
    	 } 
	}
	alert(cfReplaceMessage(MSG_ERR001, '複写先'));
	return false;

}

<%
'************************************************************************
'*	JS関数名    : function asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : function asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : function asCopyMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asCopyMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	if ($("input[name=rdoShiborikomi]:checked").val() == 0){ 	//複写絞り込み条件で店舗を選択
		var xstrHukusyaSakiTenpo = $("#idHukusyaSakiTenpoSelector" ).val().join()
		var xstrHukusyaSakiTiku	= 0
		var xstrHukusyaSakiGyoutai = 0
		
	}else{														//複写絞り込み条件で地区/業態を選択
		var xstrHukusyaSakiTenpo = 0
		var xstrHukusyaSakiTiku	= $("#idChikuSelector" ).val().join()
		var xstrHukusyaSakiGyoutai =  $("#idGyotaiSelector" ).val().join()
	
	}
	
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		  , intHukusyaMotoTenpo 	: $("#idHukusyaMotoTenpoSelector" ).val()
		  , intShiborikomi 			: $("input[name=rdoShiborikomi]:checked").val()
		  , strHukusyaSakiTenpo 	: xstrHukusyaSakiTenpo
		  , strHukusyaSakiTiku 	: xstrHukusyaSakiTiku
		  , strHukusyaSakiGyoutai 	: xstrHukusyaSakiGyoutai
		  , intHyoujiJoken 			: $("input[name=rdoHyojiJoken]:checked").val()
		  , strKitenDay       		: agSelect_Common_KitenDay
		  ,	intModeFlug				: 0
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf350/copy_ajax.asp"
		  , xDataMap
		  , function(text, status) {asCopyMeisaiSearch_CallBack(text, status);}
		);
}
function asCopyMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			$("img[name=imgCmdUpdate]").css("display", "block");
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
'*	JS関数名    : function afCopyMeisaiUpdate
'*	機能概要    : 更新実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function afCopyMeisaiUpdate() {
	// 明細Divをクリア
//	$("#divMeisai").html("");
//	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	var xstrTenpoCdList = new Array();
	var xstrSentakuList = new Array();
	afGamenSyutoku(xstrTenpoCdList,xstrSentakuList);
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		  , intHukusyaMotoTenpo 	: $("#hidHukusyaMoto" ).val()
		  , intHukusyaKensu 		: $("#hidHukusyaKensu" ).val()
		  , strTenpoCdList			:	xstrTenpoCdList.join(",")
		  ,	strSentakuList			:	xstrSentakuList.join(",")
		  ,	intModeFlug				: 1
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf350/copy_ajax.asp"
		  , xDataMap
		  , function(text, status) {afCopyMeisaiUpdate_CallBack(text, status);}
		);
}
function afCopyMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			afShowMessage("複写登録が終了しました。");
			$("img[name=imgCmdUpdate]").css("display", "none");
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
'*	JS関数名    : function asChangeShiborikomiMethod
'*	機能概要    : 複写先絞り込み条件の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asChangeShiborikomiMethod() {
	var xShiborikomiMethod = $("input[name=rdoShiborikomi]:checked").val();
	
	switch (xShiborikomiMethod) {
	
	//【店舗】
	case "0":	
		$("#areaTenpo").css("display", "block");
		$(".areaTiku_Gyotai").css("display", "none");
		break;
		
	//【地区/業態】
	case "1": 
		$(".areaTiku_Gyotai").css("display", "block");
		$("#areaTenpo").css("display", "none");
		break;
	}
}

// ==========================================
// 機能概要: 画面に表示されている値の取得
// ==========================================
function afGamenSyutoku(xstrTenpoCdList,xstrSentakuList){
		var xItem;
		var xintSenteku

		
    for (var xIdx = 0 ;xIdx <= ($("#hidHukusyaKensu").val()); xIdx++){ 
		xItem = $("#hidHukusyaSaki_" + xIdx).val(); //店舗CD
		xstrTenpoCdList.push(xItem); 
		
		 if($("#chkSentaku_" + xIdx +":checked").val()){  //選択
    	 xintSentaku = 1;
    	 } else {
    	 xintSentaku = 0;
    	 }
		xstrSentakuList.push(xintSentaku); 
	}
}

<%
'************************************************************************
'*	Javascript関数名: function asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: なし
'*	備考			:
'*  更新履歴    	: Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	$("#rdoShiborikomi_0").click();
	$("#idHukusyaSakiTenpoSelector").val(0);
}

// -->
</script>
<%
End Sub
%>
