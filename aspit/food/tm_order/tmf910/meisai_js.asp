<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
	'地区セレクトボックスを利用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)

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
				
				if ($("#hidHaneiKaijoFlag").val()==2){
					if (!confirm("入力内容が破棄されますが、よろしいですか？")){break;}
				}
				
				// クッキー値保存
				asjSetCookie();
				
				// 入力検索条件をチェック
				if (afCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch(0);
				
				$("#hidHaneiKaijoFlag").val(1);
				break;
				
			case "imgCmdUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}
				
				// 更新実行
				asMeisaiUpdate(0);
				
				$("#hidHaneiKaijoFlag").val(0);
				break;
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	//▼反映ボタン押下時処理Old
	$("img[name=imgOldHanei]").live("click", function(){
		//1価食材チェック
		var xintListNum = $(this).attr("value");
		if(xintListNum==-1){
			if(afHaneiCheck() == false){return false;};
		}
		
		$("#hidHaneiKaijoFlag").val(2);
		asMeisaiHanei(0,xintListNum,2);
	})
	
	//▼反映ボタン押下時処理New
	$("img[name=imgNewHanei]").live("click", function(){
		//1価食材チェック
		var xintListNum = $(this).attr("value");
		if(xintListNum==-1){
			if(afHaneiCheck() == false){return false;};
		}

		// 入力検索条件をチェック
		if (afCheckNewShiiresakiStartDay() == false) {return false;};

		$("#hidHaneiKaijoFlag").val(2);
		asMeisaiHanei(1,xintListNum,2);
	})
	
	//▼解除ボタン押下時処理Old
	$("img[name=imgOldRemove]").live("click", function(){
		var xintListNum = $(this).attr("value");
		$("#hidHaneiKaijoFlag").val(2);
		asMeisaiHanei(0,xintListNum,3);
	})
	
	//▼解除ボタン押下時処理New
	$("img[name=imgNewRemove]").live("click", function(){
		var xintListNum = $(this).attr("value");
		$("#hidHaneiKaijoFlag").val(2);
		asMeisaiHanei(1,xintListNum,3);
	})
	
	//▼設定業者食材情報ラジオボタン変更時処理
	$("input[name=hidNumber]:radio").change(function() {
		$("#hidSelHyoujiKensu").val($("#selMeisai_MaxCount").val());
		//▼反映・解除ボタンが押下されているとき
		if ($("#hidHaneiKaijoFlag").val()==2){
			if (confirm("変更後、設定食材を更新します。よろしいですか？")){
				asMeisaiUpdate(1);
			}else{
				$("#hidHaneiKaijoFlag").val(1);
			}
		}
		if($("#hidHaneiKaijoFlag").val() == 1){
				$("#hidHaneiKaijoFlag").val(1);
				asMeisaiSearch(1);			//hiddenから検索条件取得
		}
	})
	
	//▼リンク押下時の処理 
	$("#idGuidanceLink").click(function(){
		window.open('../tmf910/pdf/食材仕入先設定画面のご利用方法.pdf');
	
	});
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//Cookie読込
	asjLoadCookie();
	
	// 検索実行
	asMeisaiSearch(2);
		
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function afCheckInput(){
	
	// ▼複写先地区名選択ﾁｪｯｸ
	if (frmKensaku.idChikuSelector.value==''){
		alert(cfReplaceMessage(MSG_ERR001, "地区名"));
		return false;
	}
	
	// ▼複写先店舗選択ﾁｪｯｸ
	if (frmKensaku.idTenpoSelector.value==''){
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		return false;
	}
}

<%
'************************************************************************
'*	JS関数名    : afCheckNewShiiresakiStartDay
'*	機能概要    : 新仕入先開始日の入力チェック(新：反映押下時)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function afCheckNewShiiresakiStartDay(){

	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idFromYear");

	//▼必須チェック
	if (cfValidateIsBlank_ById('idFromYear','新仕入先開始日')==false){return false;}
	if ($("#idFromMonth option:selected").val()==0){
		alert(cfReplaceMessage(MSG_ERR001, "新仕入先開始日"));
		$("#idFromMonth").focus();
		return false;
	}
	if ($("#idFromDay option:selected").val()==0){
		alert(cfReplaceMessage(MSG_ERR001, "新仕入先開始日"));
		$("#idFromDay").focus();
		return false;
	}

	//▼最小年・最大年のチェック
	if (!cfValidateYearRange_ById("idFromYear")){ return false; }

	//▼日付の妥当性チェック
	if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}
}

<%
'************************************************************************
'*	JS関数名    : afHaneiCheck
'*	機能概要    : 1価食材チェック(企業：反映押下時)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function afHaneiCheck(){

	if($("#hidRadioButtonHyouji").val()>0){
	//▼ラジオボタン表示あり
		var xNumber			= $("input[name=hidNumber]:checked").val();
		var xrdoSyokuzaiId	= $("#rdoGyousyaSyokuzai_" + xNumber).val(); //設定予定食材ID
	}else{
	//▼ラジオボタン表示なし
		var xNumber			= $("input[name=hidNumber]:checked").val();
		var xrdoSyokuzaiId	= $("#hidGyousyaSyokuzai_1").val(); 					//設定予定食材ID
	}
	var xSyokuzaiId_Eda	= $("#hidGyousyaSyokuzaiEda_" + xNumber).val();	//設定予定食材ID枝番
	
	if (xSyokuzaiId_Eda > 1) {
		alert("企業設定に1価以外の業者食材は設定できません。");
		return false;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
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
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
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
'*	引数        : 0:検索条件入力部から値を取得、1:hiddenから値を取得
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function asMeisaiSearch(xKensakuFlag) {
	// 明細Divをクリア
	//$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	if($("#hidRadioButtonHyouji").val()>0){
	//ラジオボタン表示あり
		var xNumber			= $("input[name=hidNumber]:checked").val();
		var xrdoSyokuzaiId	= $("#rdoGyousyaSyokuzai_" + xNumber).val(); //設定予定食材ID
	}else{
	//ラジオボタン表示なし
		var xNumber			= $("input[name=hidNumber]").val();
		var xrdoSyokuzaiId	= $("#hidGyousyaSyokuzai_" + xNumber).val(); 					//設定予定食材ID
	}
	
	if(xKensakuFlag == 0){
		//検索条件入力部から情報取得
		$("#hidSelHyoujiKensu").val($("#sel_MaxCount").val());
		$("#hidintGyousyaName").val($("#chkGyousyaName:checked").val());
		$("#hidintGyousyaSyokuzaiCd").val($("#chkGyousyaSyokuzaiCd:checked").val());
		$("#hidintGyousyaSyokuzaiName").val($("#chkGyousyaSyokuzaiName:checked").val());
		$("#hidintHacchuTanka").val($("#chkHacchuTanka:checked").val());
		$("#hidintHacchuTani").val($("#chkHacchuTani:checked").val());
		$("#hidChikuSelect" ).val($("#idChikuSelector" ).val().join());
		$("#hidTenpoSelect" ).val($("#idTenpoSelector" ).val().join());
		$("#hidintDispTani").val($("input[name=rdoDispTani]:checked").val());
	}else if(xKensakuFlag == 2){
		$("#hidSelHyoujiKensu").val($("#sel_MaxCount").val());
		$("#hidintGyousyaName").val($("#chkGyousyaName:checked").val());
		$("#hidintGyousyaSyokuzaiCd").val($("#chkGyousyaSyokuzaiCd:checked").val());
		$("#hidintGyousyaSyokuzaiName").val($("#chkGyousyaSyokuzaiName:checked").val());
		$("#hidintHacchuTanka").val($("#chkHacchuTanka:checked").val());
		$("#hidintHacchuTani").val($("#chkHacchuTani:checked").val());
		$("#hidChikuSelect" ).val("0");
		$("#hidTenpoSelect" ).val("0");
		$("#hidintDispTani").val("1");
	}

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
		  , intPageKensu 		: $("#hidSelHyoujiKensu").val()
		, intGyousyaName 		: $("#hidintGyousyaName").val()
		, intGyousyaSyokuzaiCd 	: $("#hidintGyousyaSyokuzaiCd").val()
		, intGyousyaSyokuzaiName: $("#hidintGyousyaSyokuzaiName").val()
		, intHacchuTanka 		: $("#hidintHacchuTanka").val()
		, intHacchuTani 		: $("#hidintHacchuTani").val()
		, strChikuSelect  		: $("#hidChikuSelect" ).val()
		, strTenpoSelect  		: $("#hidTenpoSelect" ).val()
		, intDispTani 			: $("#hidintDispTani").val()
		, strSyokuzaiId	  		: $("#idSyokuzaiId").val()
		, strKigyoSyokuzaiCd	: $("#idKigyoSyokuzaiCd").val()
		, intModeFlag			: 0
		, intFcMode      		: "<% = apintFcMode %>"
		, strKitenDay      		: "<% = apstrKitenDay %>"
		, lngSyookuzaiID_Yotei	: xrdoSyokuzaiId
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf910/meisai_ajax_search.asp"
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
	//反映・解除ボタン制御
	asSyokuzaiInfomation_Change();
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新処理(ajax)
'*	引数        : 0:更新ボタン押下時、1:その他(設定業者食材情報ラジオボタン変更時)
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
%>
function asMeisaiUpdate(xSearchFlag) {
	// 明細Divをクリア
//	$("#divMeisaiMain").html("");
    $("#divMeisaiMain").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
		 , strKigyoSyokuzaiCd	: $("#idKigyoSyokuzaiCd").val()
		 , strSysDate			: $("#hidstrSysDate").val()
		 , intModeFlag				: 4
		 , intSearchFlag		: xSearchFlag
		 , intDispTani 			: $("#hidintDispTani").val()
	}
	asDebugShowMap(xDataMap)
	$("#divMeisaiMain").load
		(  "../tmf910/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'search':
			if($("#hidHaneiKaijoFlag").val() == 2){
				$("#hidHaneiKaijoFlag").val(1);
				asMeisaiSearch(1);			//hiddenから検索条件取得
			}
			break;
		case 'hacchu_mishime':
		    $("#hidHaneiKaijoFlag").val(1);
		    asMeisaiSearch(0);
		    alert("この食材を発注中（実績）の業態・店舗があります。\n\n発注を取り消すか、締め時間を過ぎてから\n改めて設定してください。");
		    break;
		default:	// 正常終了
			// 明細Divを表示化
			afShowMessage("<%= MSG_INF003%>");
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
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	asjLoadCookie();
	
	//業者名
	if (csGetCookie("tmf910GyousyaName") == "1") {
	$("#chkGyousyaName").attr("checked",true);
	}else{
	$("#chkGyousyaName").attr("checked",false);
	}
	
	//業者食材ｺｰﾄﾞ
	if (csGetCookie("tmf910GyousyaSyokuzaiCd") == "1") {
	$("#chkGyousyaSyokuzaiCd").attr("checked",true);
	}else{
	$("#chkGyousyaSyokuzaiCd").attr("checked",false);
	}
	
	//業者食材名
	if (csGetCookie("tmf910GyousyaSyokuzaiName") == "1") {
	$("#chkGyousyaSyokuzaiName").attr("checked",true);
	}else{
	$("#chkGyousyaSyokuzaiName").attr("checked",false);
	}
	
	//発注単価
	if (csGetCookie("tmf910HacchuTanka") == "1") {
	$("#chkHacchuTanka").attr("checked",true);
	}else{
	$("#chkHacchuTanka").attr("checked",false);
	}
	
	//発注単位
	if (csGetCookie("tmf910HacchuTani") == "1") {
	$("#chkHacchuTani").attr("checked",true);
	}else{
	$("#chkHacchuTani").attr("checked",false);
	}	
	
	$("#idChikuSelector").val("0").trigger("selected");
	$("#idTenpoSelector").val("0").trigger("selected");
}

<%
'************************************************************************
'*  JS関数名    : onChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {
		
	// divMeisaiへのAjax呼出
	var xDataMap = {
		  lngRcdNumber        		: 0
		 , strLogName      	   		: "<% = apstrLogName %>"
		 , intPageKensu	        	: vintMaxCount
		 , intModeFlag				: 1
		 , intGyousyaName			: $("#hidintGyousyaName").val()
		 , intGyousyaSyokuzaiCd		: $("#hidintGyousyaSyokuzaiCd").val()
		 , intGyousyaSyokuzaiName	: $("#hidintGyousyaSyokuzaiName").val()
		 , intHacchuTanka			: $("#hidintHacchuTanka").val()
		 , intHacchuTani			: $("#hidintHacchuTani").val()
		 , strSysDate				: $("#hidstrSysDate").val()
	}
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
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
		 intPageHoukou       		: xintPageHoukou
		, lngRcdNumber        		: xlngRcdNumber
		, strLogName      			: "<% = apstrLogName %>"
		, intPageKensu	        	: $("#selMeisai_MaxCount").val()
		, intModeFlag				: 1
		, intGyousyaName			: $("#hidintGyousyaName").val()
		, intGyousyaSyokuzaiCd		: $("#hidintGyousyaSyokuzaiCd").val()
		, intGyousyaSyokuzaiName	: $("#hidintGyousyaSyokuzaiName").val()
		, intHacchuTanka			: $("#hidintHacchuTanka").val()
		, intHacchuTani				: $("#hidintHacchuTani").val()
		, strSysDate				: $("#hidstrSysDate").val()
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisaiMain").html("");
	$("#divMeisaiMain").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tmf910/meisai_ajax_search.asp"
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
			$("#divMeisaiMain").show();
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
	
	//反映・解除ボタン制御
	asSyokuzaiInfomation_Change()
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiHanei
'*	機能概要    : 反映・解除ボタン押下時
'*	引数        : xFlag				:旧・新食材仕入先判断(0:旧、1:新)
'*	            : xintListNum		:押下ボタン位置
'*	            : xHaneiKaijoFlag	:反映・解除判断(2:反映、3:解除)
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function asMeisaiHanei(xFlag,xintListNum,xHaneiKaijoFlag) {
	// 明細Divをクリア
//	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示;
	afAjaxWaitShow()
	
	if($("#hidRadioButtonHyouji").val()>0){
	//ラジオボタン表示あり
		var xNumber			= $("input[name=hidNumber]:checked").val();
		var xrdoSyokuzaiId	= $("#rdoGyousyaSyokuzai_" + xNumber).val(); //設定予定食材ID
	}else{
	//ラジオボタン表示なし
		var xNumber			= $("input[name=hidNumber]").val();
		var xrdoSyokuzaiId	= $("#hidGyousyaSyokuzai_" + xNumber).val(); 		//設定予定食材ID
	}
	var xSyokuzaiId_Eda	= $("#hidGyousyaSyokuzaiEda_" + xNumber).val();	//設定予定食材ID枝番
	
	if(xintListNum < 0){
		var xlngChiku	= 0;
		var xlngTenpo	= 0;
	
	}else{
		var xlngChiku	= $("#hidChiku_" + xintListNum ).val();
		var xlngTenpo	= $("#hidTenpo_" + xintListNum).val();
	}
	
	if(xFlag == 1 && xHaneiKaijoFlag == 2){
	var xstrStartDay	=	$("#idFromYear").val() + '/' + $("#idFromMonth option:selected").val() + '/' + $("#idFromDay option:selected").val();
	}else{
	var xstrStartDay = 0;
	}

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
		, strSysDate			: $("#hidstrSysDate").val()
		, intGyousyaName 		: $("#hidintGyousyaName").val()
		, intGyousyaSyokuzaiCd 	: $("#hidintGyousyaSyokuzaiCd").val()
		, intGyousyaSyokuzaiName: $("#hidintGyousyaSyokuzaiName").val()
		, intHacchuTanka 		: $("#hidintHacchuTanka").val()
		, intHacchuTani 		: $("#hidintHacchuTani").val()
		, strChikuSelect  		: $("#hidChikuSelect" ).val()
		, strTenpoSelect  		: $("#hidTenpoSelect" ).val()
		, intDispTani 			: $("#hidintDispTani").val()
		, strSyokuzaiId	  		: $("#idSyokuzaiId").val()
		, strKigyoSyokuzaiCd	: $("#idKigyoSyokuzaiCd").val()
		, intModeFlag			: xHaneiKaijoFlag
		, intFcMode      		: "<% = apintFcMode %>"
		, strKitenDay      		: "<% = apstrKitenDay %>"
		, lngSyookuzaiID_Yotei	: xrdoSyokuzaiId
		, lngSyokuzaiIDEda_Yotei: xSyokuzaiId_Eda
		, intOldNewFlag			: xFlag
		, intNo					: $("#hidNo_" + xNumber ).val()
		, lngChiku				: xlngChiku	
		, lngTenpo				: xlngTenpo
		,intPageHoukou       	: 1
		, lngRcdNumber        	: $("#hidRcdNumber").val() - $("#hidMaxCount").val()
		, intPageKensu	        : $("#selMeisai_MaxCount").val()
		, strStartDay			: xstrStartDay

	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf910/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiHanei_CallBack(text, status);}
		);
}
function asMeisaiHanei_CallBack(text, status) {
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
	//反映・解除ボタン制御
	asSyokuzaiInfomation_Change();
}

<%
'************************************************************************
'*	JS関数名    : asSyokuzaiInfomation_Change
'*	機能概要    : 設定業者食材情報ラジオボタン切替
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
%>
function asSyokuzaiInfomation_Change() {
	var xintRcdCount = $("#hidRcdCount").val(); 	 							//明細表示件数
	if($("#hidRadioButtonHyouji").val()>0){
	//ラジオボタン表示あり
		var xNumber			= $("input[name=hidNumber]:checked").val();
		var xrdoSyokuzaiId	= $("#rdoGyousyaSyokuzai_" + xNumber).val(); //設定予定食材ID
	}else{
	//ラジオボタン表示なし
		var xNumber			= $("input[name=hidNumber]").val();
		var xrdoSyokuzaiId	= $("#hidGyousyaSyokuzai_" + xNumber).val(); 					//設定予定食材ID
	}
	var xSyokuzaiId_Eda	= $("#hidGyousyaSyokuzaiEda_" + xNumber).val();	//設定予定食材ID枝番
	
	//-------------------------------------------
	//	企業
	//-------------------------------------------
	//▼旧食材
	if ($("#hidOldSyokuzaiId_Kigyo").val() == xrdoSyokuzaiId &&  $("#hidOldSyokuzaiIdEda_Kigyo").val() == xSyokuzaiId_Eda){
		$("#imgOldHanei_Kigyo").css("display","none");
	}else{
		$("#imgOldHanei_Kigyo").css("display","block");
	}

	//▼新食材
	if ($("#hidNewSyokuzaiId_Kigyo").val() != 0){
		$("#imgNewHanei_Kigyo").css("display","none");
		$("#imgNewRemove_Kigyo").css("display","block");
	}else if($("#hidOldSyokuzaiId_Kigyo").val()== xrdoSyokuzaiId &&  $("#hidOldSyokuzaiIdEda_Kigyo").val() == xSyokuzaiId_Eda){
		$("#imgNewHanei_Kigyo").css("display","none");
		$("#imgNewRemove_Kigyo").css("display","none");
	}else{
		$("#imgNewHanei_Kigyo").css("display","block");
		$("#imgNewRemove_Kigyo").css("display","none");
	}

	//-------------------------------------------
	//	地区・店舗
	//-------------------------------------------
	for( var i = 0 ; i <= xintRcdCount ; i++){
		//▼旧食材
		if ($("#hidOldSyokuzaiId_" + i).val() != 0){
			$("#imgOldHanei_" + i).css("display","none");
			$("#imgOldRemove_" + i).css("display","block");
		}else if( $("#hidOldKigyouChiku_SyokuzaiId_" + i).val() == xrdoSyokuzaiId && $("#hidOldKigyouChiku_SyokuzaiIdEda_" + i).val() == xSyokuzaiId_Eda){
			$("#imgOldHanei_" + i).css("display","none");
			$("#imgOldRemove_" + i).css("display","none");
		}else{
			$("#imgOldHanei_" + i).css("display","block");
			$("#imgOldRemove_" + i).css("display","none");
		}

		//▼新食材
		if ($("#hidNewSyokuzaiId_" + i).val() != 0){
			$("#imgNewHanei_" + i).css("display","none");
			$("#imgNewRemove_" + i).css("display","block");
		}else if(( $("#hidOldSyokuzaiId_" + i).val() ==  xrdoSyokuzaiId && $("#hidOldSyokuzaiIdEda_" + i).val() == xSyokuzaiId_Eda) || ( $("#hidOldKigyouChiku_SyokuzaiId_" + i).val() == xrdoSyokuzaiId && $("#hidOldKigyouChiku_SyokuzaiIdEda_" + i).val() == xSyokuzaiId_Eda)){
			$("#imgNewHanei_" + i).css("display","none");
			$("#imgNewRemove_" + i).css("display","none");
		}else{
			$("#imgNewHanei_" + i).css("display","block");
			$("#imgNewRemove_" + i).css("display","none");

		}
	}
}

<%
'************************************************************************
'検索条件Cookie読込・保存
'************************************************************************
%>

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var xValue;

	//表示件数
	xValue = csGetCookie("tmf910Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);

}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){

	csSetCookie("tmf910Hyouji", $("#sel_MaxCount").val());											//表示件数
	csSetCookie("tmf910GyousyaName",$("input[name=chkGyousyaName]:checked").val());					//業者名
	csSetCookie("tmf910GyousyaSyokuzaiCd",$("input[name=chkGyousyaSyokuzaiCd]:checked").val());		//業者食材コード
	csSetCookie("tmf910GyousyaSyokuzaiName",$("input[name=chkGyousyaSyokuzaiName]:checked").val());	//業者食材名
	csSetCookie("tmf910HacchuTanka",$("input[name=chkHacchuTanka]:checked").val());					//発注単価
	csSetCookie("tmf910HacchuTani",$("input[name=chkHacchuTani]:checked").val());					//発注単位
}

// -->
</script>
<%
End Sub
%>
