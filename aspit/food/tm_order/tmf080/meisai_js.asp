<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
	
	'共通使用DIV
	Call csCommonDivHtml()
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
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検索実行
				asOpenPopupMeisaiTestLayer(99999);
				break;
				
			case "imgCmdTouroku":	// 『登録』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(1) == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF002)){break;}
    			
				// 一番上にScrollTopさせる
				//$(window).scrollTop(0);

				// 登録実行
				asLayer_Touroku(1);
				break;
				
			case "imgCmdUudate":	// 『更新』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(2) == false) {break;};
				
				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}
				
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検索実行
				asLayer_Touroku(2);
				break;
				
			case "imgCmdDelete":	// 『削除』（コマンド）
				//確認メッセージ
			    if (!confirm(MSG_COMF004)){break;}
				
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
								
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
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function asSearchCheckInput(){
	<%'テキスト入力チェック %>
	
	//◆コードFROM
	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById('txtKamokuCode_From')
	// 数値チェック(From)
	if (!cfValidateIsCode_ById('txtKamokuCode_From')){return false;}
	
	//◆コードTo
	// 全角から半角へ変更(To)
	cfConvertToHankaku_ById('txtKamokuCode_To')
	// 数値チェック(To)
	if (!cfValidateIsCode_ById('txtKamokuCode_To')){return false;}

	 var xKamokuCd_F = $("#txtKamokuCode_From").val();
	 var xKamokuCd_T = $("#txtKamokuCode_To").val();
	//CD  範囲指定時
	if (xKamokuCd_F != '' && xKamokuCd_T != ''){
		// 大小比較チェック
		if (!cfValidateNumCompare_ById('txtKamokuCode_From', 'txtKamokuCode_To')) {return false;}
	}
	
	//  ◆名称
	//名称SQLチェック
	cfValidateSQL_ById('txtKamokuNm');
	
	//桁数チェック
	if (cfValidateZenkakuLength_ById('txtKamokuNm',20)==false){return false;}
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : xMosw(1:登録、2:更新)
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function asCheckInput(xMode){
	<%'テキスト入力チェック %>
	
	//◆科目コードのチェック
	if(xMode == 1){
		//必須チェック
		if (cfValidateIsBlank_ById('txtKamokuCd_Layer','科目コード')==false){return false;}
		//全角から半角へ
		cfConvertToHankaku_ById('txtKamokuCd_Layer');
		//数値チェック
		if (cfValidateIsCode_ById('txtKamokuCd_Layer',1)==false){return false;}
	}
	
	//◆科目名称のチェック
	//必須チェック
	if (cfValidateIsBlank_ById('txtKamokuNm_Layer','科目名称')==false){return false;}
	//SQLチェック
	cfValidateSQL_ById('txtKamokuNm_Layer');
	//桁数チェック
	if (cfValidateLength_ById('txtKamokuNm_Layer',20)==false){return false;}
	

	//◆比率のチェック
	//全角から半角へ
	cfConvertToHankaku_ById('txtHiritu_Layer');	
	//数値・桁数チェック
	if (!cfValidateIsNumeric2_ById("txtHiritu_Layer",3,2)) {return false;}
	//マイナスチェック
	if (!cfValidateMinus_ById("txtHiritu_Layer")) {return false;}

	
	//◆行番号のチェック
	if ($("#txtGyoNum_Layer").is(':disabled') == false){
		//必須チェック
		if (cfValidateIsBlank_ById('txtGyoNum_Layer','行番号')==false){return false;}
		//全角から半角へ
		cfConvertToHankaku_ById('txtGyoNum_Layer');	
		//数値・桁数チェック
		if (!cfValidateIsNumeric2_ById("txtGyoNum_Layer",2,0)) {return false;}
		//マイナスチェック
		if (!cfValidateMinus_ById("txtGyoNum_Layer")) {return false;}
		//1以上チェック
		if ($("#txtGyoNum_Layer").val() < 1){
			alert( "1以上の数値を入力してください");
			$("#txtGyoNum_Layer").focus();
			return false;
		}
   	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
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
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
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
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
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
		    strLogName      : "<% = apstrLogName %>"
		  , intModeFlug		: 0
		  , hidKamokuCdF	: $("#txtKamokuCode_From" ).val()
		  , hidKamokuCdT	: $("#txtKamokuCode_To" ).val()
		  , hidKamokuNm		: afAjaxSearch_EscapeSJIS($("#txtKamokuNm" ).val())
		  , OnePageKensu	: $("#sel_MaxCount").val()
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf080/meisai_ajax_search.asp"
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
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {
	
	var  xOnePageKensu = vintMaxCount;
	
	// divMeisaiへのAjax呼出
	var xDataMap = {
		  lngRcdNumber        	: 0
		 , strMethod           	: "asPageMove"
		 , strLogName      	   	: "<% = apstrLogName %>"
		 , HyouziKensu			: ($("#hidnDetailListCnt").val())
		 , OnePageKensu	        : xOnePageKensu
		 , hidKamokuCdF	    	: $("#hidapintKamokuCdF" ).val()
		 , hidKamokuCdT	    	: $("#hidapintKamokuCdT" ).val()
		 , hidKamokuNm			: afAjaxSearch_EscapeSJIS($("#hidapintKamokuNm" ).val())
	}
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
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
		 , hidKamokuCdF	    	: $("#hidapintKamokuCdF" ).val()
		 , hidKamokuCdT	    	: $("#hidapintKamokuCdT" ).val()
		 , hidKamokuNm			: afAjaxSearch_EscapeSJIS($("#hidapintKamokuNm" ).val())
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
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
		(  "../tmf080/meisai_ajax_search.asp"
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
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function asOpenPopupMeisaiTestLayer(xLinkCode) {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
	   , lngLinkCode    	: xLinkCode
	   , intModeFlug		: 0
	}
	
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf080/meisaiTouroku_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupMeisaiTestLayer_CallBack(text, status);}
		);
}
function asOpenPopupMeisaiTestLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	
		<%' 集計区分のチェックボックス変更時処理 %>
		$("#chkSyukeiKubun_Layer").click(asChangeSyukeiKubunMethod);
		if( $("#chkSyukeiKubun_Layer:checked").val()){
			$("#selSyukeiKamoku_Layer").attr("disabled", "disabled");
		}
		
		<%' 予算区分のセレクトボックス変更時処理 %>
	    $("#selYosan_Layer").change(function(){
			asChangeYosanMethod();
		})

    	<%' 経費区分のラジオボタン変更時処理 %>
		$("input[name=rdoKeihi_Layer]").click(asChangeKeihiMethod);
		if( $("#rdoKeihi_Layer_0:checked").val()){
			 $("#rdoKeihi_Layer_0").click();
			 $("#txtGyoNum_Layer").val("");
		}else if( $("#rdoKeihi_Layer_1:checked").val()){
			$("#rdoKeihi_Layer_1").click();
		}else{
			$("#rdoKeihi_Layer_2").click();
		}
		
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
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function asLayer_Touroku(xMode) {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xSyukeiKubun;
	//集計区分チェックボックスの取得
	if($("#chkSyukeiKubun_Layer:checked").val()) {
     	xSyukeiKubun = 1;
   	}
   	else {
     	xSyukeiKubun = 0;
   	}
   	
   	//集計科目：活性・非活性判断
   	var xSyukeiKamoku;
   	if ($("#selSyukeiKamoku_Layer").is(':disabled') == true){
   		xSyukeiKamoku = 0;
   	} else {
   		xSyukeiKamoku = $("#selSyukeiKamoku_Layer").val();
   	}
   	
   	//予算区分：活性・非活性判断
   	var xYosan;
   	if ($("#selYosan_Layer").is(':disabled') == true){
   		xYosan = 0;
   	} else {
   		xYosan = $("#selYosan_Layer").val();
   	}
   	
   	 //比率：活性・非活性判断
   	var xHiritu;
   	if ($("#txtHiritu_Layer").is(':disabled') == true){
   		xHiritu = 0;
   	} else {
   		xHiritu =$("#txtHiritu_Layer").val();
   	}
   	
   	
   	//管理費区分：活性・非活性判断
   	var xKanrihiKubun;
   	if ($("#selKanrihi_Layer").is(':disabled') == true){
   		xKanrihiKubun = 0;
   	} else {
   		xKanrihiKubun = $("#selKanrihi_Layer").val();
   	}
   	
   	
   	//行番号：活性・非活性判断
   	var xGyoNum;
   	if ($("#txtGyoNum_Layer").is(':disabled') == true){
   		xGyoNum = 0;
   	} else {
   		xGyoNum = $("#txtGyoNum_Layer").val();
   	}
   	
   	//科目コード
   	var xKamokuCd;
	if (xMode == 1){
		xKamokuCd = $("#txtKamokuCd_Layer").val();
	} else{
		xKamokuCd = $("#txtKamokuCd_Layer").text();
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
		, intModeFlug		: xMode
		, intKamokuCd       :  xKamokuCd
		, intKamokuNm       : afAjaxSearch_EscapeSJIS($("#txtKamokuNm_Layer").val())
		, intSyukeiKubun	: xSyukeiKubun
		, intSyukeiKamoku	: xSyukeiKamoku
		, intHyojiGyomu   	: $("input[name=rdoHyojiGyomu_Layer]:checked").val()
		, intKeihi      	: $("input[name=rdoKeihi_Layer]:checked").val()
		, intYosan			: xYosan
		, strHiritu			: xHiritu
		, intKanrihi		:xKanrihiKubun 
		, intGyoNum			: xGyoNum
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf080/meisaiTouroku_layer_ajax.asp"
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
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.9.11 新規作成 by安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	
	asjLoadCookie();
}


<%
'************************************************************************
'*	JS関数名    : asChangeKeihiMethod
'*	機能概要    : 指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************
%>

//◆◆◆◆◆集計区分◆◆◆◆◆
function asChangeSyukeiKubunMethod() {
	if($("#chkSyukeiKubun_Layer:checked").val()) {
		//【チェックあり】☆
		//集計科目:非活性
		$("#selSyukeiKamoku_Layer").attr("disabled", "disabled");	
	
	}else{
	//【チェックなし】
		//集計科目；活性
		$("#selSyukeiKamoku_Layer").removeAttr("disabled");	
	}
}

//◆◆◆◆◆経費区分◆◆◆◆◆
function asChangeKeihiMethod() {
	var xChangeKeihiMethod = $("input[name=rdoKeihi_Layer]:checked").val();
	
	switch (xChangeKeihiMethod) {
	
	//【仕入科目】
	case "0":
		//予算区分：非活性
		$("#selYosan_Layer").attr("disabled", "disabled");
		
		//比率：非活性
		$("#txtHiritu_Layer").attr("disabled", "disabled");
		$("#txtHiritu_Layer").addClass("txtDisabled");
		
		//管理費区分：非活性
		$("#selKanrihi_Layer").attr("disabled", "disabled");
		
		//行番号：非活性
		$("#txtGyoNum_Layer").attr("disabled", "disabled");
		$("#txtGyoNum_Layer").addClass("txtDisabled");
		
		break;
		
	//【経費科目】【原価科目】
	case "1": 
	case "2":
		//予算区分：活性
		$("#selYosan_Layer").removeAttr("disabled");
		
		//管理費区分：活性
		$("#selKanrihi_Layer").removeAttr("disabled");
		
		//行番号：活性
		$("#txtGyoNum_Layer").removeAttr("disabled");
		$("#txtGyoNum_Layer").removeClass("txtDisabled");
		
		//比率：予算区分の状態による
		asChangeYosanMethod();
		break;
	}
}

//◆◆◆◆◆予算区分◆◆◆◆◆
function asChangeYosanMethod() {
	var xChangeYosanMethod =$("#selYosan_Layer").val();
	
	switch (xChangeYosanMethod) {
	
	//【固定】【入力】☆
	case "1":
	case "3":
		//比率：非活性
		$("#txtHiritu_Layer").attr("disabled", "disabled");
		$("#txtHiritu_Layer").addClass("txtDisabled");
		
		break;

	//【比率】
	case "2":
		//活性
		$("#txtHiritu_Layer").removeAttr("disabled");
		$("#txtHiritu_Layer").removeClass("txtDisabled");

		break;
	}
}



// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var xValue;

	//表示件数
	xValue = csGetCookie("tmf080Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tmf080Hyouji", $("#sel_MaxCount").val());	//表示件数
}
// -->
</script>
<%
End Sub
%>
