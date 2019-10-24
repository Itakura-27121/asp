<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<script type="text/javascript">
<!--
// 登録/更新/削除対象のキー
var xKigyoCd;
var xTenpoCd;
var xBumonCd;
var xDaibunruiCd;
var xChubunruiCd;
var xKamokuCd;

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
			
			case "imgCmdSearch": // 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検索条件の表示件数をセット
				$("input[name=hidHyojiKensu]").val($("#selHyojiKensu").val());
				
				// クッキー値保存
				asjCookieSet();
				
				// 入力検索条件をチェック
				if (asjCheckInput() == false) {break;};
				
				// 検索実行
				asjMeisaiSearch('0');
				
				break;
			
			case "imgCmdInsert": // 『新規登録』（コマンド）
				asjLayerShow('<%=P_CON_LAYER_MODE_INSERT%>');
				afShowLayer("idInsertLayer");
				break;
			
			case "imgReset": // 『リセット』（コマンド）
				//$("#frmLayer").get().reset();
				break;

			case "imgInsert": // 『登録』（コマンド）
				asjEdit('<%=P_CON_LAYER_MODE_INSERT%>');
				break;
				
			case "imgUpdate": // 『更新』（コマンド）
				asjEdit('<%=P_CON_LAYER_MODE_UPDATE%>');
				asjMeisaiSearch('0');
				break;
				
			case "imgDelete": // 『削除』（コマンド）
				asjEdit('<%=P_CON_LAYER_MODE_DELETE%>');
				break;

			case "imgFirstPage": // 先頭ページに戻る
				// 検索実行
				asjMeisaiSearch('0');
				break;

			case "imgPrevPage": // 前ページに戻る
				// 検索実行
				asjMeisaiSearch('2');
				break;

			case "imgNextPage": // 次ページに進む
				// 検索実行
				asjMeisaiSearch('1');
				break;

			case "imgLastPage": // 最終ページに進む
				var xMaxPage = $("input[name=hidMaxpage]").val() - 1;
				var xHyojiKensu = $("input[name=hidHyojiKensu]").val();
				var xRcdNumber = xHyojiKensu * xMaxPage - xHyojiKensu
				$("input[name=hidRcdNumber]").val(xRcdNumber);
				// 検索実行
				asjMeisaiSearch('1');
				break;

		}
		

		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	
	});

	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	asjCookieLoad();
	
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>





<%
'************************************************************************
'*	JS関数名    : asjCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjCheckInput(){

	if ($("#idSelTenpo").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '店舗'));
		return false;
	}

	if ($("#idSelBumon").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '部門'));
		return false;
	}

	if ($("#idSelDaibunrui").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '大分類'));
		return false;
	}

	if ($("#idSelChubunrui").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '中分類'));
		return false;
	}

	if ($("#idSelKamoku1").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '変更前科目'));
		return false;
	}

	if ($("#idSelKamoku2").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '変更後科目'));
		return false;
	}
	return true;
}



<%
'************************************************************************
'*	JS関数名    : asjChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asjSetKensakuDisplay(1);
	}else{
		//非表示にする
		asjSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asjSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjSetKensakuDisplay(vFlg){
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}



<%
'************************************************************************
'*	JS関数名    : asjMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vPageHoukou : ページ方向
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjMeisaiSearch(vPageHoukou) {

	// 明細Divを非表示化
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfi70/meisai_ajax_search.asp"
		 , {  strLogName        : "<% = apstrLogName %>"
		    , hidKessanDay      : $("input[name=hidKessanDay]").val()
		    , hidSelKigyo       : $("input[name=hidSelKigyo]").val()
		    , hidSelTenpo       : $("#idSelTenpo").val().join()
		    , hidSelBumon       : $("#idSelBumon").val().join()
		    , hidSelDaibunrui   : $("#idSelDaibunrui").val().join()
		    , hidSelChubunrui   : $("#idSelChubunrui").val().join()
		    , hidSelKamoku1     : $("#idSelKamoku1").val().join()
		    , hidSelKamoku2     : $("#idSelKamoku2").val().join()
		    , hidHyojiKensu     : $("input[name=hidHyojiKensu]").val()
			, hidHyojiJyun      : $("input[name=rdoHyojiJyun]:checked").val()
			, hidHoukou         : vPageHoukou
			, hidRcdNumber      : $("input[name=hidRcdNumber]").val()
		   }
         , function(text, status) {asjMeisaiSearch_CallBack(text, status);}
        );
}

<%
'************************************************************************
'*	JS関数名    : asjMeisaiSearch_CallBack
'*	機能概要    : コールバック(明細)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjMeisaiSearch_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				$("#divMeisai").html("");
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				$("#divMeisai").html("");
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
	asjSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asjLayerShow
'*	機能概要    : 新規登録/更新画面を表示(ajax)
'*	引数        : vMode(0：登録/1：更新)
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjLayerShow(vMode) {

	// 明細Divを非表示化
	$("#idInsertLayerMeisai").html("");
	$("#idInsertLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmfi70/meisai_ajax_showLayer.asp"
		 , {  strLogName        : "<% = apstrLogName %>"
		    , hidMode           : vMode
		    , hidKeyCd          : $("input[name=hidKeyCd]").val()
		   }
         , function(text, status) {asjLayerSearch_CallBack(text, status);}
        );

}

<%
'************************************************************************
'*	JS関数名    : asjLayerSearch_CallBack
'*	機能概要    : コールバック(レイヤー)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjLayerSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				$("#idInsertLayerMeisai").html("");
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				$("#idInsertLayerMeisai").html("");
				afShowMessage("<%= MSG_ERR002%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				afShowLayer("idInsertLayer");
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idInsertLayerMeisai").html(text);
		$("#idInsertLayerMeisai").show();
		afShowLayer("idInsertLayer");
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asjSetCd
'*	機能概要    : 科目CD、大分類CDを隠し項目にセットする
'*	引数        : vKeyCd      ：キーCD
'*	　　        : vDaibunruiCd：大分類CD
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjSetCd(vKeyCd, vDaibunruiCd) {
	$("input[name=hidKeyCd]").val(vKeyCd);
	$("input[name=hidSelDaiBunrui]").val(vDaibunruiCd);
}

<%
'************************************************************************
'*	JS関数名    : asjEdit
'*	機能概要    : 更新処理
'*	引数        : vMode(0：登録/1：更新)
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjEdit(vMode) {
	
	switch (vMode) {
	case '<%=P_CON_LAYER_MODE_INSERT%>':

		// 入力ﾁｪｯｸ
		if(!asjInputChk()){
			return false;
		}

		//登録してよろしいですか？
		if (confirm(MSG_COMF002) == false){
			return false;
		}
		
		// 設定値をセット
		xKigyoCd = $("input[name=hidSelKigyo]").val();
		xTenpoCd = $("#idTenpoSelector option:selected").val();
		xBumonCd = $("#idBumonSelector option:selected").val();
		xDaibunruiCd = $("#idDaiBunruiSelector option:selected").val();
		xDaibunruiCd = parseInt(xDaibunruiCd.substring(8), 10);
		xChubunruiCd = $("#idChuBunruiSelector option:selected").val();
		xChubunruiCd = parseInt(xChubunruiCd.substring(4), 10);
		xKamokuCd = $("#idSelLayerKamoku option:selected").val();
		break;
	case '<%=P_CON_LAYER_MODE_UPDATE%>':
		//更新してよろしいですか？？
		if (confirm(MSG_COMF003) == false){
			return false;
		}
		// 設定値をセット
		xKigyoCd = $("input[name=hidSelKigyo]").val();
		xTenpoCd = $("input[name=hidSelTenpo]").val();
		xBumonCd = $("input[name=hidSelBumon]").val();
		xDaibunruiCd = $("input[name=hidSelDaibunrui]").val();
		xChubunruiCd = $("input[name=hidSelChubunrui]").val();
		xKamokuCd = $("#idSelLayerKamoku option:selected").val();
		break;
	case '<%=P_CON_LAYER_MODE_DELETE%>':
		//削除してよろしいですか？？
		if (confirm(MSG_COMF004) == false){
			return false;
		}
		var xKeyCd = $("input[name=hidKeyCd]").val();
		var arrKey = xKeyCd.split(",");

		// 設定値をセット
		xKigyoCd = arrKey[0];
		xTenpoCd = arrKey[1];
		xBumonCd = arrKey[2];
		xDaibunruiCd = arrKey[3];
		xChubunruiCd = arrKey[4];
		break;
	default:
	}
	
	// ﾁｪｯｸOK･･･更新処理実行
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmfi70/meisai_ajax_edit.asp"
		 , {  strLogName        : "<% = apstrLogName %>"
		    , hidSelKigyo       : xKigyoCd
		    , hidSelTenpo       : xTenpoCd
		    , hidSelBumon       : xBumonCd
		    , hidSelDaibunrui   : xDaibunruiCd
		    , hidSelChubunrui   : xChubunruiCd
		    , hidSelKamoku      : xKamokuCd
		    , hidMode           : vMode
		   }
         , function(text, status) {asjEdit_CallBack(text, status, vMode);}
        );

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asjEdit_CallBack
'*	機能概要    : コールバック(レイヤー)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjEdit_CallBack(text, status, vMode) {
var xMessage;
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// "{0}コード「{1}」は、他のユーザによりデータが削除されています。"
				xMessage = '<%= MSG_ERR043%>';
				xMessage = xMessage.split("{0}").join("科目変換");
				xMessage = xMessage.split("{1}").join(xKamokuCd);
				afShowMessage(xMessage);
				break;
			case 'insert_err':	// 既にデータが登録されている
				xMessage = '<%= P_CON_INSERT_ERR_MSG%>';
				xMessage = xMessage.split("{0}").join(xTenpoCd);
				xMessage = xMessage.split("{1}").join(xDaibunruiCd);
				xMessage = xMessage.split("{2}").join(xChubunruiCd);
				xMessage = xMessage.split("{3}").join(xKamokuCd);
				afShowMessage(xMessage);
				break;
			case 'update_err':	// 登録されていない
				afShowMessage("<%= MSG_ERR002%>");
				break;
			default:	// 正常終了
				switch (vMode) {
					case '<%=P_CON_LAYER_MODE_INSERT%>':
						xMessage = '<%=MSG_INF001%>';
						break;
					case '<%=P_CON_LAYER_MODE_UPDATE%>':
						xMessage = '<%=MSG_INF003%>';
						break;
					case '<%=P_CON_LAYER_MODE_DELETE%>':
						xMessage = '<%=MSG_INF002%>';
						break;
					default:
				break;
				}
	
				if ((vMode == '<%=P_CON_LAYER_MODE_UPDATE%>') || (vMode == '<%=P_CON_LAYER_MODE_DELETE%>')) {
					// 再検索
					asjMeisaiSearch('0');
				} else {
					$("#divMeisai").html("");
				}
				// メッセージ表示
				afShowMessage(xMessage);
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idInsertLayer").html(text);
		$("#idInsertLayer").show();
		afShowLayer("idInsertLayer");
		<%End If%>
	}

	// レイヤーを閉じる
	$(".PopupCloser").click();

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asjInputChk
'*	機能概要    : 更新処理
'*	引数        : vMode(0：登録/1：更新)
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjInputChk() {

	if ($("#idTenpoSelector").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '店舗'));
		return false;
	}

	if ($("#idBumonSelector").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '部門'));
		return false;
	}

	if ($("#idDaiBunruiSelector").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '大分類'));
		return false;
	}

	if ($("#idChuBunruiSelector").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '中分類'));
		return false;
	}

	if ($("#idSelLayerKamoku").val() == null) {
		alert(cfReplaceMessage(MSG_ERR001, '変更後科目'));
		return false;
	}

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asjMoveSelPage
'*	機能概要    : ページ選択時処理
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjMoveSelPage(vMode, vHyoujiKensu, vPage) {
	var xRcdNumber = vHyoujiKensu * (vPage - 2);
	$("input[name=hidRcdNumber]").val(xRcdNumber);
	asjMeisaiSearch(vMode);
}

<%
'************************************************************************
'*	JS関数名    : asjSetHyojiKensu
'*	機能概要    : 表示件数セット
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjSetHyojiKensu(vHyojiKensu) {
	$("input[name=hidHyojiKensu]").val(vHyojiKensu);
}

<%
'************************************************************************
'*	JS関数名    : asjCookieLoad
'*	機能概要    : クッキーの読込
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjCookieLoad() {
	var xValue;

	// 表示件数
	xValue = csGetCookie("HyojiKensu");
	if (xValue == "") {
		xValue = "20";
	}
	$("#selHyojiKensu").val(xValue);
	$("input[name=hidHyojiKensu]").val(xValue);

	// 検索条件
	xValue = csGetCookie("HyojiJyun");
	if ((xValue == "") || (xValue == "undefined")) {
		xValue = "0";
	} else {
		xValue = xValue - 1;
	}
	$("input[name=rdoHyojiJyun]")[xValue].checked = true;
	
}

<%
'************************************************************************
'*	JS関数名    : asjCookieSet
'*	機能概要    : クッキーの設定
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjCookieSet() {

	csSetCookie("HyojiKensu",$("#selHyojiKensu option:selected").val());
	csSetCookie("HyojiJyun",$("input[name=rdoHyojiJyun]:checked").val());
	
}

// -->
</script>
<%
End Sub
%>
