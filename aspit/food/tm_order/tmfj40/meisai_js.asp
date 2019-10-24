<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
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
				asjSetCookie();
				
				// 入力検索条件をチェック
				if (asSearchCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch();
				break;
				
			case "imgCmdInsert":	// 『新規登録』（コマンド）
				
				// 検索実行
				asOpenPopupMeisaiTestLayer(99999,'');
				break;
				
			case "imgCmdTouroku":	// 『登録』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(1) == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF002)){break;}

				// 登録実行
				asLayer_Touroku(1);
				break;
				
			case "imgCmdUudate":	// 『更新』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(2) == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}
				
				// 検索実行
				asLayer_Touroku(2);
				break;
				
			case "imgCmdDelete":	// 『削除』（コマンド）
			
				//確認メッセージ
				if ($("#hidHaisouSettingFlag").val() == 1) {
			    	if (!confirm("配送締時間設定データが存在しますが、削除してよろしいですか？")){break;}
			    	
				}else{
					if (!confirm(MSG_COMF004)){break;}
				}

				// 検索実行
				asLayer_Touroku(3);
				break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");

	// コマンド部の横幅調整
	csSetCommandWidth();
	
	asjLoadCookie();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asSearchCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asSearchCheckInput(){
	<%'テキスト入力チェック %>
	
	//◆コードFROM
	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById("txtHaisouPatternCode_From")
	// 数値チェック(From)
	if (!cfValidateIsCode_ById("txtHaisouPatternCode_From")){return false;}
	
	//◆コードTo
	// 全角から半角へ変更(To)
	cfConvertToHankaku_ById("txtHaisouPatternCode_To")
	// 数値チェック(To)
	if (!cfValidateIsCode_ById("txtHaisouPatternCode_To")){return false;}

	 var xHaisouPatternCd_F = $("#txtHaisouPatternCode_From").val();
	 var xHaisouPatternCd_T = $("#txtHaisouPatternCode_To").val();
	//CD  範囲指定時
	if (xHaisouPatternCd_F != '' && xHaisouPatternCd_T != ''){
		// 大小比較チェック
		if (!cfValidateNumCompare_ById("txtHaisouPatternCode_From", "txtHaisouPatternCode_To")) {return false;}
	}
	
	//  ◆名称
	//名称SQLチェック
	cfValidateSQL_ById("txtHaisouPatternName");
	
	//桁数チェック
	if (cfValidateLength_ById("txtHaisouPatternName",20)==false){return false;}
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : xMosw(1:登録、2:更新)
'*	備考        :
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asCheckInput(xMode){
	<%'テキスト入力チェック %>
	
	//◆配送ﾊﾟﾀｰﾝｺｰﾄﾞのチェック
	if(xMode == 1){
		//必須チェック
		if (cfValidateIsBlank_ById("txtHaisouPatternCd_Layer","配送パターンコード")==false){return false;}
		//全角から半角へ
		cfConvertToHankaku_ById("txtHaisouPatternCd_Layer");
		//数値チェック
		if (cfValidateIsCode_ById("txtHaisouPatternCd_Layer",1)==false){return false;}
	}
	
	//◆配送ﾊﾟﾀｰﾝ名称のチェック
	//必須チェック
	if (cfValidateIsBlank_ById("txtHaisouPatternName_Layer","配送パターン名称")==false){return false;}
	//SQLチェック
	cfValidateSQL_ById("txtHaisouPatternName_Layer");
	//桁数チェック
	if (cfValidateLength_ById("txtHaisouPatternName_Layer",20)==false){return false;}

}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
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
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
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
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		    strLogName      		: "<% = apstrLogName %>"
		  , intModeFlug				: 0
		  , lngHaisouPatternCdF		: $("#txtHaisouPatternCode_From" ).val()
		  , lngHaisouPatternCdT		: $("#txtHaisouPatternCode_To" ).val()
		  , strHaisouPatternName	: afAjaxSearch_EscapeSJIS($("#txtHaisouPatternName" ).val())
		  , OnePageKensu			: $("#sel_MaxCount").val()
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmfj40/meisai_ajax_search.asp"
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
'*  JS関数名    : onChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {
	
	// divMeisaiへのAjax呼出
	var xDataMap = {
		  lngRcdNumber        	: 0
		 , strMethod           	: "asPageMove"
		 , strLogName      	   	: "<% = apstrLogName %>"
		 , HyouziKensu			: ($("#hidnDetailListCnt").val())
		 , OnePageKensu	        : vintMaxCount
		 , lngHaisouPatternCdF	: $("#hidHaisouPatternCdF" ).val()
		 , lngHaisouPatternCdT	: $("#hidHaisouPatternCdT" ).val()
		 , strHaisouPatternName	: afAjaxSearch_EscapeSJIS($("#hidHaisouPatternName" ).val())
	}
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asPageMove(vObj) {
    var xintPageHoukou;
	var xlngRcdNumber = $("#hidRcdNumber").val();
	
	switch (vObj.id) {
	case "imgPagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (-1);
		break;
	case "imgPagePrev":
		xintPageHoukou = 2;
		break;
	case "selPage":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPageNext":
		xintPageHoukou = 1;
		break;
	case "imgPageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * ($("#hidPageMax").val() - 2);
		break;
	}
	// divMeisaiへのAjax呼出
	var xDataMap = {
		 intPageHoukou       	: xintPageHoukou
		 , intMaxCount     		: $("#hidMaxCount").val()
		 , lngRcdNumber        	: xlngRcdNumber
		 , strMethod           	: "asPageMove"
		 , strLogName      		: "<% = apstrLogName %>"
		 , OnePageKensu	        : $("#selMeisai_MaxCount").val()
		 , lngHaisouPatternCdF	: $("#hidHaisouPatternCdF" ).val()
		 , lngHaisouPatternCdT	: $("#hidHaisouPatternCdT" ).val()
		 , strHaisouPatternName	: afAjaxSearch_EscapeSJIS($("#hidHaisouPatternName" ).val())
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tmfj40/meisai_ajax_search.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_CallBack(text, status);}
		);
}
function asReDisplay_CallBack(text, status) {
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
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asOpenPopupMeisaiTestLayer
'*	機能概要    : 新規作成、リンク押下時(ajax)
'*	引数        : xLinkCode : 押下された配送ﾊﾟﾀｰﾝCD
'*				: xLinkName : 押下された配送ﾊﾟﾀｰﾝ名称
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asOpenPopupMeisaiTestLayer(xLinkCode,xLinkName) {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
	   , lngLinkCode    	: xLinkCode
	   , strLinkName		: afAjaxSearch_EscapeSJIS(xLinkName)
	   , intModeFlug		: 0
	}
	
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmfj40/meisaiTouroku_layer_ajax.asp"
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
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asLayer_Touroku
'*	機能概要    : レイヤーボタン(登録・更新・削除)押下時(ajax)
'*	引数        : xMode(1:登録、2:更新、3:削除)
'*	備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asLayer_Touroku(xMode) {

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
		, intModeFlug		: xMode
		, lngLinkCode       : $("#txtHaisouPatternCd_Layer").val()
		, strLinkName       : afAjaxSearch_EscapeSJIS($("#txtHaisouPatternName_Layer").val())
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmfj40/meisaiTouroku_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asLayerSearch_CallBack(text, status);}
		);
}

function asLayerSearch_CallBack(text, status) {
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
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.12.4 新規作成 by安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	
	asjLoadCookie();
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var xValue;

	//表示件数
	xValue = csGetCookie("tmfj40Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tmfj40Hyouji", $("#sel_MaxCount").val());	//表示件数
}
// -->
</script>
<%
End Sub
%>
