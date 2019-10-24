<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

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
			case "imgCmdUpload":	// 『アップロード』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// アップロードレイヤ表示
				asOpenPopupUploadLayer();
				break;
			case "imgCmdUpdateHistory":	// 『アップロード履歴』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// アップロード履歴レイヤ表示
				asOpenPopupUploadHistoryLayer();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdUpload]").show();
	$("img[name=imgCmdUpdateHistory]").show();
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// アップロードレイヤーを初期表示
	$("img[name=imgCmdUpload]").click();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>




<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay() {
	alert('【tmfh10】検索条件の表示を切り替えます');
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
'*  JS関数名    : asSetKensakuDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0:非表示化、0以外:表示化
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
		document.imgSearchLayer.alt = '検索条件を開く';
		document.imgSearchLayer.title = '検索条件を開く';
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>';
		document.imgSearchLayer.alt = '検索条件を閉じる';
		document.imgSearchLayer.title = '検索条件を閉じる';
	}
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupUploadLayer() {
	// 明細Divをクリア
	$("#idUploadLayerMeisai").html("");
	$("#idUploadLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadLayer")
	$("#idUploadLayerMeisai").load
		(  "../tmfh10/upload_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idUploadLayer");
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
asOpenPopupUploadHistoryLayer

<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	// 明細Divをクリア
	$("#idUploadHistoryLayerMeisai").html("");
	$("#idUploadLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, strShoriId		: vstrShoriId
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer")
	$("#idUploadHistoryLayerMeisai").load
		(  "../tmfh10/uploadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			// 5秒後にリロード
			setTimeout("asOpenPopupUploadHistoryLayer(" + xReloadShoriId + ")", 5000);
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
'*  JS関数名    : asDownloadFile
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}
// -->
</script>
<%
End Sub
%>
