<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
	'共通使用DIV
	Call csCommonDivHtml()

	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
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
				asjSetCookie();

				// 検索実行
				asMeisaiSearch();
				break;
				
			case "imgCmdHukusya":	// 『複写登録』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_COPY%>" );
				frmReload.submit();
				break;
				
			case "imgCmdUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}
				
				// 検索実行
				asMeisaiUpdate();
				break;
		    case "imgCmdEndDaySettei":  // 『取扱終了設定』
		        location.href = "../../../food/tm_order/tmfk00/default.asp";
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    <%' 設定基準のラジオボタン変更時処理 %>
	$("input[name=rdoSetteiKijun]").click(asChangeTenpoShiireMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdHukusya]").css("display", "block");
	$("img[name=imgCmdUpdate]").css("display", "none");
	<% If aplngRequest_StartMode = P_CON_START_MODE_SENNI Then %>
        $("img[name=imgCmdEndDaySettei]").css("display", "block");
    <% End If %>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	asjLoadCookie();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asCheckInput(){

    for (var xIdx = 0 ;xIdx <= ($("#hidDetaListCnt").val()); xIdx++){ 
    //if($("#chkSentaku_" + xIdx +":checked").val()){  
    	//優先順位
    	if ($("#txtYuusenJuni_" + xIdx).val() != '' ){
			// 数値チェック(From)
			if (!cfValidateIsCode_ById('txtYuusenJuni_' + xIdx)){return false;}
		}
		
		//取引終了日
		if ($("#idYear_" + xIdx).val() == '' && $("#idMonth_" + xIdx).val() == '99' && $("#idDay_" + xIdx).val() == '99' ){
		} else {
		
			//全角文字から半角文字へ変換
			cfConvertToHankaku_ById("idYear_" + xIdx);
			//最小年・最大年のチェック←1999年～2999年までになる
			if (!cfValidateYearRange_ById("idYear_" + xIdx)){ return false;}
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idYear_" + xIdx,"idMonth_" + xIdx,"idDay_" + xIdx)) {return false;}
		}
	//}
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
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
'*	JS関数名    : asSetKensakuDisplay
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
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()	
	
	var xstrKijunName
	var xlngKijunCd
	if ($("input[name=rdoSetteiKijun]:checked").val() == 0){
		xstrKijunName = $("#idTenpoSelector option:selected").text();
		xlngKijunCd = $("#idTenpoSelector").val();
	} else {
		xstrKijunName = $("#idShiiresakiSelector option:selected").text();
		xlngKijunCd = $("#idShiiresakiSelector").val();
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
		, intPageKensu 		: $("#sel_MaxCount").val()
		, intSetteiKijun 	: $("input[name=rdoSetteiKijun]:checked").val()
		, strKijunName		: afAjaxSearch_EscapeSJIS(xstrKijunName)
		, lngKijunCd		: xlngKijunCd
		, intEigyousyo	 	: $("input[name=rdoEigyousyo]:checked").val()
		, intModeFlug 		: 0
		, strKitenDay       : agSelect_Common_KitenDay
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf350/meisai_ajax.asp"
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
'*  JS関数名    : asMeisaiUpdate
'*  機能概要    : 明細部の更新処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asMeisaiUpdate() {
	var xstrKijunCdList = new Array();
	var xstrSentakuList = new Array();
	var xstrYuusenJuniList = new Array();
	var xstrJidouKenpinList = new Array();
	var xstrTorihikiEnd = new Array();

	afGamenSyutoku(xstrKijunCdList,xstrSentakuList,xstrYuusenJuniList,xstrJidouKenpinList,xstrTorihikiEnd);

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// divMeisaiへのAjax呼出
	var xDataMap = {
		  lngRcdNumber        	: 0
		, strMethod           	: "asPageMove"
		, strLogName      	   	: "<% = apstrLogName %>"
		, HyouziKensu			: ($("#hidnDetailListCnt").val())
		, intModeFlug 			: 2
		, strSystemTime			: $("#hidWkSystemTime").val()
		, intSetteiKijun		: $("#hidSetteiKijun").val()
		, lngKijunCd			: $("#hidKijunCd").val()
		, intDetaListCnt		: $("#hidDetaListCnt").val()
		,strKijunCdList			: xstrKijunCdList.join(",")
		, strSentakuList		: xstrSentakuList.join(",")
		, strJidouKenpinList  	: xstrJidouKenpinList.join(",")
		, strYuusenJuniList  	: xstrYuusenJuniList.join(",")
		, strTorihikiEnd  		: xstrTorihikiEnd.join(",")
	}
	
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	asDebugShowMap(xDataMap);
	$("#divMeisai").load
		(  "../tmf350/meisai_ajax.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiKoushin_CallBack(text, status);}
		);
		}
function asMeisaiKoushin_CallBack(text, status) {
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
		case 'koushin_data_none':
			afShowMessage("更新対象データがありませんでした。");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;			
		default:	// 正常終了
			// 明細Divを表示化
			afShowMessage( $("#hidstrMessage").val() );
			$("img[name=imgCmdUpdate]").css("display", "none");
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
'*  JS関数名    : onChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {
	// 入力検索条件をチェック
	if (asCheckInput() == false) {return;}


	var xstrKijunCdList = new Array();
	var xstrSentakuList = new Array();
	var xstrYuusenJuniList = new Array();
	var xstrJidouKenpinList = new Array();
	var xstrTorihikiEnd = new Array();

	afGamenSyutoku(xstrKijunCdList,xstrSentakuList,xstrYuusenJuniList,xstrJidouKenpinList,xstrTorihikiEnd);
		
	// divMeisaiへのAjax呼出
	var xDataMap = {
		  lngRcdNumber        	: 0
		 , strMethod           	: "asPageMove"
		 , strLogName      	   	: "<% = apstrLogName %>"
		 , HyouziKensu			: ($("#hidnDetailListCnt").val())
		 , intPageKensu	        : vintMaxCount
		, intModeFlug 			: 1
		, strSystemTime			: $("#hidWkSystemTime").val()
		, intSetteiKijun		: $("#hidSetteiKijun").val()
		, lngKijunCd			: $("#hidKijunCd").val()
		, intDetaListCnt		: $("#hidDetaListCnt").val()
		,strKijunCdList			: xstrKijunCdList.join(",")
		, strSentakuList		: xstrSentakuList.join(",")
		, strJidouKenpinList  	: xstrJidouKenpinList.join(",")
		, strYuusenJuniList  	: xstrYuusenJuniList.join(",")
		, strTorihikiEnd  		: xstrTorihikiEnd.join(",")
		, strKijunName			: afAjaxSearch_EscapeSJIS($("#hidKijunName").val())
	}
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asPageMove(vObj) {
	// 入力検索条件をチェック
	if (asCheckInput() == false) {return;}
	
	var xstrKijunCdList 	= new Array();
	var xstrSentakuList 	= new Array();
	var xstrYuusenJuniList 	= new Array();
	var xstrJidouKenpinList = new Array();
	var xstrTorihikiEnd 	= new Array();

	afGamenSyutoku(xstrKijunCdList,xstrSentakuList,xstrYuusenJuniList,xstrJidouKenpinList,xstrTorihikiEnd);
	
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
		// , intMaxCount     	: $("#hidMaxCount").val()
		, lngRcdNumber        	: xlngRcdNumber
		, strMethod           	: "asPageMove"
		, strLogName      		: "<% = apstrLogName %>"
		, intPageKensu	        : $("#selMeisai_MaxCount").val()
		, intModeFlug 			: 1
		, strSystemTime			: $("#hidWkSystemTime").val()
		, intSetteiKijun		: $("#hidSetteiKijun").val()
		, lngKijunCd       		: $("#hidKijunCd").val()
		, intDetaListCnt		: $("#hidDetaListCnt").val()
		,strKijunCdList			: xstrKijunCdList.join(",")
		, strSentakuList		: xstrSentakuList.join(",")
		, strJidouKenpinList  	: xstrJidouKenpinList.join(",")
		, strYuusenJuniList  	: xstrYuusenJuniList.join(",")
		, strTorihikiEnd  		: xstrTorihikiEnd.join(",")
		, strKijunName			: afAjaxSearch_EscapeSJIS($("#hidKijunName").val())
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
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
		(  "../tmf350/meisai_ajax.asp"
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
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		default:	// 正常終了
			// 明細Divを表示化;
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

// ==========================================
// 機能概要: 画面に表示されている値の取得
// ==========================================
function afGamenSyutoku(xstrKijunCdList,xstrSentakuList,xstrYuusenJuniList,xstrJidouKenpinList,xstrTorihikiEnd){
		var xstrKijunCd;
		var xintSentaku;
		var xintYuusenJuni;
		var xintJidouKenpin;
		var xstrTorihikiEnd;
		var xintMonth;
		var xintDay;

		
    for (var xIdx = 0 ;xIdx <= ($("#hidDetaListCnt").val()); xIdx++){
    	xstrKijunCd =  $("#hidKijunCode_" + xIdx).val();  //店舗コードか仕入先コード
		xstrKijunCdList.push(xstrKijunCd); 
    
    	 if($("#chkSentaku_" + xIdx +":checked").val()){  //選択
    	 	xintSentaku = 1;
    	 } else {
    	 	xintSentaku = 0;
    	 }
		xstrSentakuList.push(xintSentaku); 
    
    	xintYuusenJuni =  $("#txtYuusenJuni_" + xIdx).val();  //優先順位
    	if(xintYuusenJuni == "") {
    		xintYuusenJuni = "99"
    	}
		xstrYuusenJuniList.push(xintYuusenJuni); 
    
    	xintJidouKenpin =  $("input[name=rdoJidoKenpin_" + xIdx +"]:checked").val();  //自動検品区分
		xstrJidouKenpinList.push(xintJidouKenpin); 
    
    	xintYear =  $("#idYear_" + xIdx).val();  //年
		if(xintYear == ""){
			xintYear = "9999"
		}
		xintMonth =  $("#idMonth_" + xIdx).val();  //月

		xintDay =  $("#idDay_" + xIdx).val();  //日

		xstrTorihikiEnd.push(xintYear + "/" + xintMonth + "/" + xintDay);
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: なし
'*	備考			:
'*  更新履歴    	: Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {

	frmKensaku.rdoSetteiKijun[0].click();
	$("#rdoEigyousyo_0").click();
	frmKensaku.selTenpo.options[0].selected = true;
	frmKensaku.selShiiresaki.options[0].selected = true;
	asjLoadCookie();
}

<%
'************************************************************************
'*	JS関数名    : asChangeTenpoShiireMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
%>
function asChangeTenpoShiireMethod() {
	var xTenpoShiireMethod = $("input[name=rdoSetteiKijun]:checked").val();
	
	switch (xTenpoShiireMethod) {
	
	//【店舗を選択し、紐付ける仕入先を選択】
	case "0":	
		$("#areaTenpo").show();
		$("#areaShiiresaki").hide();
		
		
		break;
		
	//【仕入先を選択し、紐付ける店舗を選択】
	case "1": 
		$("#areaShiiresaki").show();
		$("#areaTenpo").hide();
		break;
	}
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var xValue;

	//表示件数
	xValue = csGetCookie("tmf350Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tmf350Hyouji", $("#sel_MaxCount").val());	//表示件数
}
// -->
</script>
<%
End Sub
%>
