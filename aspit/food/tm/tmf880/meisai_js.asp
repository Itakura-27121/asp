<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		Call csIncludeTenpoSelectHeader_Param("idHaisouSelector", apblnConst_DebugMode)
		'店舗発注分類セレクトボックスを利用
		Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	End If
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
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
				
				// クッキー値保存
				alert('【tmf880】クッキー値保存を行います');
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				alert('【tmf880】検索処理(ajax)を起動します');
				asMeisaiSearch();
				break;
			case "imgCmdInsert":	// 『新規登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				alert('【tmf880】クッキー値保存を行います');
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				alert('【tmf880】レイヤ表示前処理(ajax)を起動します');
				asOpenPopupMeisaiTestLayer();
				break;
			case "imgCmdPattern":	// 『ﾊﾟﾀｰﾝ設定』（コマンド）
				alert('【tmf880】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
				frmReload.submit();
				break;
			case "imgCmdSample":	// 『サンプル』（コマンド）
				alert('【tmf880】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	alert('【tmf880】コマンドボタンの表示制御を行います');
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdPattern]").css("display", "none");
	$("img[name=imgCmdSample]").css("display", "none");
	
	// コマンド部の横幅調整
	alert('【tmf880】コマンドボタン表示レイヤーの横幅調整を行います');
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asCheckInput(){
	alert('【tmf880】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。');
	
	<%'テキスト入力・必須チェック %>
	if (!cfValidateIsBlank_ById("txtTest", "テキスト入力")) {
		return false;
	}
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asChangeKensakuDisplay() {
	alert('【tmf880】検索条件の表示を切り替えます');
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
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}



<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	alert('【tmf880】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
		, intList         : $("#selList" ).val()
		, strListName     : afAjaxSearch_EscapeSJIS($("#selList option:selected").text())
		, strTest         : afAjaxSearch_EscapeSJIS($("#txtTest").val())
		, intKensaku      : $("input[name=rdoKensaku]:checked").val()
		, lngKigyo        : $("#idKigyoSelector" ).val()
		, strGyotai       : $("#idGyotaiSelector" ).val()
		, intTenpo        : $("#idTenpoSelector" ).val()
		, intHaisou       : $("#idHaisouSelector" ).val()
		, strHacchuBunrui : $("#idHacchuBunruiSelector").val()
		, strShiiresaki   : $("#idShiiresakiSelector" ).val().join()
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf880/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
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
'*	JS関数名    : asOpenPopupMeisaiTestLayer
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asOpenPopupMeisaiTestLayer() {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	// ajaxWait画像を表示
	alert('【tmf880】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
		, intList         : $("#selList" ).val()
		, strListName     : afAjaxSearch_EscapeSJIS($("#selList option:selected").text())
		, strTest         : afAjaxSearch_EscapeSJIS($("#txtTest").val())
		, intKensaku      : $("input[name=rdoKensaku]:checked").val()
		, lngKigyo        : $("#idKigyoSelector").val()
		, strGyotai       : $("#idGyotaiSelector").val()
		, intTenpo        : $("#idTenpoSelector").val()
		, intHaisou       : $("#idHaisouSelector" ).val()
		, strHacchuBunrui : $("#idHacchuBunruiSelector").val()
		, strShiiresaki   : $("#idShiiresakiSelector" ).val().join()
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf880/meisaiTest_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupMeisaiTestLayer_CallBack(text, status);}
		);
}
function asOpenPopupMeisaiTestLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idMeisaiTestLayer");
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

// -->
</script>
<%
End Sub
%>
