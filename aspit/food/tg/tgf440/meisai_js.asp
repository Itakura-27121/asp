<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
		'共通使用DIV
	Call csCommonDivHtml()

	If apstrwkComType <> 4 Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	End If
	
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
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
				if (asCheckInput() == false) {break;};
				
				//新規検索のため、在庫照会からの遷移ﾌﾗｸﾞを落とし、廃棄日の引き継ぎhidden値もクリアする
				$("#TransitedFromTGF480").val("0");
				$("#HaikibiFrom").val("");
				$("#HaikibiTo").val("");
				
				// 検索実行
				asMeisaiSearch();
				break;

			case "imgCmdHaikiNyuryoku":	// 『廃棄入力』（コマンド）
				asjSubmit("","","","","");
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    // 対象期間のラジオボタン変更時処理 
	$("input[name=rdoHaikibiShitei]").click(asChangeDate);
	frmKensaku.rdoHaikibiShitei[1].click();

	// 検索-食材コードのラジオボタン変更時処理
	$("input[name=rdoShokuzai]").live("click",function(){
	        var xParam = "Shokuzai";
	        asChangeCodeShiteiMethod(xParam)
	        });
	// 検索-メニューコードのラジオボタン変更時処理
	$("input[name=rdoMenu]").live("click",function(){
	        var xParam = "Menu";
	        asChangeCodeShiteiMethod(xParam)
	        });
	        
	asChangeCodeShiteiMethod("Shokuzai");
	asChangeCodeShiteiMethod("Menu");    

	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdHaikiNyuryoku]").css("display", "block");


	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//Cookie読込(表示件数のみ)
	asjLoadCookie();
	$("#idBumonSelector").change(function() {
		//廃棄入力から画面遷移
		if ($("#hidTransitFlag").val() == 1){
			$("#divKensaku").hide();
			
			//Cookie読込(廃棄日)
			asjLoadCookie_Return();
			
			if( $("#hidHaikibiFrom").val() != "" ){
				//廃棄日From取得
				var YearFrom     = $('#hidHaikibiFrom').val().substring(0, 4)
				var MonthFrom    = $('#hidHaikibiFrom').val().substring(5, 7)
				var DayFrom      = $('#hidHaikibiFrom').val().substring(8, 10)
		    
				$('#idFromYear').val(YearFrom).trigger('selected');
				$('#idFromMonth').val(MonthFrom).trigger('selected');
				$('#idFromDay').val(DayFrom).trigger('selected');			
			}
		    
			if( $("#hidHaikibiTo").val() != "" ){
				//廃棄日To取得
				var YearTo     = $('#hidHaikibiTo').val().substring(0, 4)
				var MonthTo    = $('#hidHaikibiTo').val().substring(5, 7)
				var DayTo      = $('#hidHaikibiTo').val().substring(8, 10)
		    
				$('#idToYear').val(YearTo).trigger('selected');
				$('#idToMonth').val(MonthTo).trigger('selected');
				$('#idToDay').val(DayTo).trigger('selected');				
			}
			
			//メニューコード
			$("input[name=rdoMenu]").val([$("#MenuCodeKbn").val()]);
			switch ($("#MenuCodeKbn").val()) {
				case "<% = P_CON_MEISAI_MENU_VALUE %>" :
					$("#txtMenuCode_From").val($("#MenuCodeFrom").val());
					break;    
				case "<% = P_CON_MEISAI_MENU_VALUES %>" :
					var xMenuCode = $("#MenuCodeFrom").val();
					$("#txtMenuCode").val(xMenuCode.replace(/,/g,"\n"));
					break;
				case "<% = P_CON_MEISAI_MENU_FRONTMATCH %>" :
					$("#txtMenuCode_From").val($("#MenuCodeFrom").val());
					break;
				case "<% = P_CON_MEISAI_MENU_FANGE %>" :
					$("#txtMenuCode_From").val($("#MenuCodeFrom").val());
					$("#txtMenuCode_To").val($("#MenuCodeTo").val());
					break;
			}
			//メニュー名称
			$("#txtMenuNm").val($("#MenuName").val());
			
			//食材コード
			$("input[name=rdoShokuzai]").val([$("#ShokuzaiCodeKbn").val()]);
			switch ($("#ShokuzaiCodeKbn").val()) {
				case "<% = P_CON_MEISAI_SYOKUZAI_VALUE %>" :
					$("#txtShokuzaiCode_From").val($("#ShokuzaiCodeFrom").val());
					break;    
				case "<% = P_CON_MEISAI_SYOKUZAI_VALUES %>" :
					var xShokzaiCode = $("#ShokuzaiCodeFrom").val();
					$("#txtShokuzaiCode").val(xShokzaiCode.replace(/,/g,"\n"));
					break;
				case "<% = P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" :
					$("#txtShokuzaiCode_From").val($("#ShokuzaiCodeFrom").val());
					break;
				case "<% = P_CON_MEISAI_SYOKUZAI_FANGE %>" :
					$("#txtShokuzaiCode_From").val($("#ShokuzaiCodeFrom").val());
					$("#txtShokuzaiCode_To").val($("#ShokuzaiCodeTo").val());
					break;
			}
			//食材名称
			$("#txtShokuzaiNm").val($("#ShokuzaiName").val());		
			asChangeCodeShiteiMethod("Menu");  				
			asChangeCodeShiteiMethod("Shokuzai");
			 
			//検索実行(自動)
			asMeisaiSearch();
		}
		
		//在庫照会から画面遷移
		if ($("#hidTransitFlag").val() == 2){
			$("#divKensaku").hide();
			
			//廃棄日From取得
			var YearFrom     = $('#hidHaikibiFrom').val().substring(0, 4)
			var MonthFrom    = $('#hidHaikibiFrom').val().substring(5, 7)
			var DayFrom      = $('#hidHaikibiFrom').val().substring(8, 10)
	    
			$('#idFromYear').val(YearFrom).trigger('selected');
			$('#idFromMonth').val(MonthFrom).trigger('selected');
			$('#idFromDay').val(DayFrom).trigger('selected');			
	        
			//廃棄日To取得
			var YearTo     = $('#hidHaikibiTo').val().substring(0, 4)
			var MonthTo    = $('#hidHaikibiTo').val().substring(5, 7)
			var DayTo      = $('#hidHaikibiTo').val().substring(8, 10)
	    
			$('#idToYear').val(YearTo).trigger('selected');
			$('#idToMonth').val(MonthTo).trigger('selected');
			$('#idToDay').val(DayTo).trigger('selected');			
	        
			//食材コード取得
			$("#txtShokuzaiCode_From").val($("#hidShokuzaiCd").val())
	   
			//検索実行(自動)
			asMeisaiSearch();
			
		}	
		$("#hidTransitFlag").val("");
	
	});

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function asCheckInput(){

		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idFromYear");
		
		//数値チェック
		if (!cfValidateIsNumeric_ById("idFromYear")){ return false; }
		
		//最小年・最大年のチェック
		if (!cfValidateYearRange_ById("idFromYear")){ return false; }
		
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}

	if ($("input[name=rdoHaikibiShitei]:checked").val()==1){
		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idToYear");
		
		//数値チェック
		if (!cfValidateIsNumeric_ById("idToYear")){ return false; }
		
		//最小年・最大年のチェック
		if (!cfValidateYearRange_ById("idToYear")){ return false; }
		
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idToYear","idToMonth","idToDay")) {return false;}
		
		//大小チェック
		if (!cfValidateDateCompare_ById("idFromYear","idFromMonth","idFromDay","idToYear","idToMonth","idToDay")) {return false;}
	}
	
    	
    //食材コードチェック
    switch($("input[name='rdoShokuzai']:checked").val() - 0) {
    case <%=P_CON_MEISAI_SYOKUZAI_VALUE%>:
    case <%=P_CON_MEISAI_SYOKUZAI_FRONTMATCH%>:
    case <%=P_CON_MEISAI_SYOKUZAI_FANGE%>:
	    <%'食材コードFrom/To：不正文字チェック・大小チェック%>
	    cfValidateSQL_ById("txtShokuzaiCode_From");
	    cfConvertToHankaku_ById("txtShokuzaiCode_From");
	    if (!cfValidateHankakuLength_ById("txtShokuzaiCode_From", 13)) {
		    return false;
	    }
	    if ($("input[name='rdoShokuzai']:checked").val() - 0 == <%=P_CON_MEISAI_SYOKUZAI_FANGE%>) {
		    cfValidateSQL_ById("txtShokuzaiCode_To");
		    cfConvertToHankaku_ById("txtShokuzaiCode_To");
		    if (!cfValidateHankakuLength_ById("txtShokuzaiCode_To", 13)) {
			    return false;
		    }
		    if ($("#txtShokuzaiCode_From").val() != "" && $("#txtShokuzaiCode_To").val() != "") {
			    if ($("#txtShokuzaiCode_From").val() > $("#txtShokuzaiCode_To").val()) {
				    alert("コードの範囲指定が誤っています");
				    $("#txtShokuzaiCode_From").focus();
				    return false;
			    }
		    }
	    } else {
		    $("#txtShokuzaiCode_To").val("");
	    }
	    break;
    case <%=P_CON_MEISAI_SYOKUZAI_VALUES%>:
	    <%'食材コード：不正文字チェック・桁数チェック%>
	    cfValidateSQL_ById("txtShokuzaiCode");
	    cfConvertToHankaku_ById("txtShokuzaiCode");
	    var xShokuzaiArray = $("#txtShokuzaiCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
	    for (var xIdx in xShokuzaiArray) {
		    if (xShokuzaiArray[xIdx] != "") {
			    $("#hidShokuzaiCodeMulti").val(jQuery.trim(xShokuzaiArray[xIdx]));
			    if (!cfValidateHankakuLength_ById("hidShokuzaiCodeMulti", 13)) {
				    $("#txtShokuzaiCode").focus();
				    return false;
			    }
		    } else {
			    xShokuzaiArray.splice(xIdx, 1);
		    }
	    }
	    break;
    }

    //食材名称不正文字削除
    if (!cfValidateSQL_ById("txtShokuzaiNm")) {
	    return false;
    }
	
    //食材名称文字数チェック
    if (!cfValidateZenkakuLength_ById("txtShokuzaiNm", 50)) {
	    return false;
    }	
	
    //メニューコードチェック
    switch($("input[name='rdoMenu']:checked").val() - 0) {
    case <%=P_CON_MEISAI_MENU_VALUE%>:
    case <%=P_CON_MEISAI_MENU_FRONTMATCH%>:
    case <%=P_CON_MEISAI_MENU_FANGE%>:
	    <%'メニューコードFrom/To：不正文字チェック・大小チェック%>
	    cfValidateSQL_ById("txtMenuCode_From");
	    cfConvertToHankaku_ById("txtMenuCode_From");
	    if (!cfValidateHankakuLength_ById("txtMenuCode_From", 20)) {
		    return false;
	    }
	    if ($("input[name='rdoMenu']:checked").val() - 0 == <%=P_CON_MEISAI_MENU_FANGE%>) {
		    cfValidateSQL_ById("txtMenuCode_To");
		    cfConvertToHankaku_ById("txtMenuCode_To");
		    if (!cfValidateHankakuLength_ById("txtMenuCode_To", 20)) {
			    return false;
		    }
		    if ($("#txtMenuCode_From").val() != "" && $("#txtMenuCode_To").val() != "") {
			    if ($("#txtMenuCode_From").val() > $("#txtMenuCode_To").val()) {
				    alert("コードの範囲指定が誤っています");
				    $("#txtMenuCode_From").focus();
				    return false;
			    }
		    }
	    } else {
		    $("#txtMenuCode_To").val("");
	    }
	    break;
    case <%=P_CON_MEISAI_MENU_VALUES%>:
	    <%'メニューコード：不正文字チェック・桁数チェック%>
	    cfValidateSQL_ById("txtMenuCode");
	    cfConvertToHankaku_ById("txtMenuCode");
	    var xMenuArray = $("#txtMenuCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
	    for (var xIdx in xMenuArray) {
		    if (xMenuArray[xIdx] != "") {
			    $("#hidMenuCodeMulti").val(jQuery.trim(xMenuArray[xIdx]));
			    if (!cfValidateHankakuLength_ById("hidMenuCodeMulti", 20)) {
				    $("#txtMenuCode").focus();
				    return false;
			    }
		    } else {
			    xMenuArray.splice(xIdx, 1);
		    }
	    }
	    break;
    }
	
    //メニュー名称不正文字削除
    if (!cfValidateSQL_ById("txtMenuNm")) {
	    return false;
    }
	
    //メニュー名称文字数チェック
    if (!cfValidateZenkakuLength_ById("txtMenuNm", 50)) {
	    return false;
    }
	    	
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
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
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*				: Rev 15.3.30 WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄのデータ作成(一覧⇒入力への遷移に使用するﾒﾆｭｰ内の食材CD）を追加 by 藤本
'************************************************************************
%>
function asMeisaiSearch() {
	//-- メニューコード
	var xMenuCd_From
	if($("input[name=rdoMenu]:checked").val() == <%= P_CON_MEISAI_MENU_VALUES %>){
		// 複数選択時
		xMenuCd_From = $("#txtMenuCode").val();
		xMenuCd_From = xMenuCd_From.replace(/\r\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\r/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xMenuCd_From = $("#txtMenuCode_From").val();
	}
	//-- 食材コード
	var xShokuzaiCd_From
	if($("input[name=rdoShokuzai]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		xShokuzaiCd_From = $("#txtShokuzaiCode").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#txtShokuzaiCode_From").val();
	}
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	

	if($("input[name=rdoHaikibiShitei]:checked").val()==0){
		var xstrHaikibiTo = 0;
	}else{
		var xstrHaikibiTo = $("#idToYear").val() + "/" + $("#idToMonth").val() + "/" + $("#idToDay").val();
	}	

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      	: "<% = apstrLogName %>"
		, intHaikibiShitei 	: $("input[name=rdoHaikibiShitei]:checked").val()
		, intTempo 			: $("#idTenpoSelector").val()
		, intBumon 			: $("#idBumonSelector").val()
		, intBumontext 		: afAjaxSearch_EscapeSJIS($("#idBumonSelector option:selected").text())
		, intPageKensu 		: $("#sel_MaxCount").val()
		, strHaikibiFrom    : $("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val()
		, strHaikibiTo	    : xstrHaikibiTo
		, strShokuzaiCdFrom	: xShokuzaiCd_From
		, strShokuzaiCdTo	: $("#txtShokuzaiCode_To").val()
		, intShokuzaiCdKbn	: $("input[name=rdoShokuzai]:checked").val()
		, strShokuzaiNm		: afAjaxSearch_EscapeSJIS($("#txtShokuzaiNm").val())
		, strMenuCdFrom		: xMenuCd_From
		, strMenuCdTo		: $("#txtMenuCode_To").val()
		, intMenuCdKbn		: $("input[name=rdoMenu]:checked").val()
		, strMenuNm			: afAjaxSearch_EscapeSJIS($("#txtMenuNm").val())		
		, intFlug			: 0
		, intFcMode      	: "<% = apintFcMode %>"
		, strKitenDay      	: "<% = apstrKitenDay %>"
	}
	asDebugShowMap(xDataMap)
	// Ajax実行
	csAspitLoad({
		 selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf440/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
        	switch (text) {
        		case 'timeout':	// タイムアウト
        			afShowMessage("<%= MSG_ERR001%>");
        			break;
        		case 'err':	// エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        		case 'data_none':	// 検索データ無し
        			afShowMessage("<%= MSG_INF007%>");
        			break;
        		default:	// 正常終了
        			// 明細Divを表示化
        			$("#divMeisai").show();
        			//tgf450遷移から戻った際に再セットする検索値を保持
        			$("#tgf440HaikiShitei").val($("#hidHaikiShitei").val());
        			$("#tgf440HaikiFrom").val($("#hidHaikiFrom").val());
        			$("#tgf440HaikiTo").val($("#hidHaikiTo").val());
        			$("#tgf440HaikiTenpo").val($("#hidHaikiTenpo").val());
        			$("#tgf440HaikiBumon").val($("#hidHaikiBumon").val());
        			$("#tgf440HaikiBumonName").val($("#hidHaikiBumonName").val());
        			break;
        	}
        }
        ,error      : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*  JS関数名    : onChange_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function onChange_MaxCount(vintMaxCount) {
		
	// divMeisaiへのAjax呼出
	var xDataMap = {
		   intPageHoukou    : 0
		 , lngRcdNumber     : 0
		 , intMaxCount     	: $("#hidMaxCount").val()
		 , strMethod        : "asPageMove"
		 , strLogName      	: "<% = apstrLogName %>"
		 , intPageKensu	    : vintMaxCount
		 , intFlug			: 1
		 , strWkSystemTime  : $("#hidWkSystemTime").val()
	}
	asReDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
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
		  intPageHoukou      : xintPageHoukou
		, intMaxCount     	: $("#hidMaxCount").val()
		, lngRcdNumber      : xlngRcdNumber
		, strMethod         : "asPageMove"
		, strLogName      	: "<% = apstrLogName %>"
		, intPageKensu	    : $("#selMeisai_MaxCount").val()
		, intFlug			: 1
		, strWkSystemTime   : $("#hidWkSystemTime").val()
		, ShokuzaiShiteiFlg : $("#hidShokuzaiShiteiFlg").val()
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// 明細Divをクリア
	//$("#divMeisai_Main").html("");
	$("#divMeisai_Main").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	asDebugShowMap(vDataMap);
	// Ajax実行
	csAspitLoad({
		selector   : "#divMeisai_Main"
        ,name       : "asReDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf440/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,success    : function(text) { // 正常系処理
        	switch (text) {
        		case 'timeout':	// タイムアウト
        			afShowMessage("<%= MSG_ERR001%>");
        			$("img[name=imgCmdUpdate]").css("display", "none");
        			break;
        		case 'err':	// エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			$("img[name=imgCmdUpdate]").css("display", "none");
        			break;
        		case 'data_none':	// 検索データ無し
        			afShowMessage("<%= MSG_INF007%>");
        			$("img[name=imgCmdUpdate]").css("display", "none");
        			break;
        		default:	// 正常終了
        			// 明細Divを表示化;
        			$("#divMeisai_Main").show();
        			break;
        	}
        }
        ,error      : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_F
'*	機能概要		: 曜日名表示(廃棄日From)
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function afGetYoubi_F() {
	cfSetWeekdayName_ById("idFromYear","idFromMonth","idFromDay","idFromYoubi");
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_T
'*	機能概要		: 曜日名表示(廃棄日To)
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function afGetYoubi_T() {
	cfSetWeekdayName_ById("idToYear","idToMonth","idToDay","idToYoubi");
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeDate
'*	機能概要    : 廃棄日のラジオボタン変更時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
function asChangeDate() {
	
	var xDateF
	
	switch ($("input[name=rdoHaikibiShitei]:checked").val()) {
	case "0":
    	//0:単日指定
		$("#idHaikibi_To select, #idHaikibi_To input").prop("disabled", true);
		$("#idHaikibi_From ").css("visibility", "hidden");
		$("#idCalenderTo_T").css("display","");
		$("#idCalenderTo").css("display","none");
			
		<%' 曜日取得 %>
		afGetYoubi_F();
		break;
		
	case "1":
    	//1:範囲指定
		$("#idHaikibi_To select, #idHaikibi_To input").prop("disabled", false);
		$("#idHaikibi_From").css("visibility", "visible");
		$("#idCalenderTo").css("display","");
		$("#idCalenderTo_T").css("display","none");	
			
		<%' 曜日取得 %>
		afGetYoubi_F()
		afGetYoubi_T();
		break;
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.10.8 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	afGetYoubi_F();
	afGetYoubi_T();
	frmKensaku.rdoHaikibiShitei[1].click();
	$("#idTenpoSelector").change();
	
	asjLoadCookie();
}

<%
'************************************************************************
'*	JS関数名    : asChangeCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : xstrIdName : オブジェクトのId名(「txt~~~code_」の~~~の部分)
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
//var xstrIdName;
function asChangeCodeShiteiMethod(xstrIdName) {
    
	var xMenuCodeShiteiMethod = $("input[name=rdo" + xstrIdName + "]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 
		$("#txt" + xstrIdName + "Code_To").removeAttr("disabled");
		$("#txt" + xstrIdName + "Code_To").removeClass("txtDisabled");

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").hide();
		$("#txt" + xstrIdName + "Code").show();
		
		break;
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
	xValue = csGetCookie("tgf440Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tgf440Hyouji", $("#sel_MaxCount").val());	//表示件数
}

// ==========================================
// 機能概要: 検索条件Cookie読込(廃棄入力から戻ってきたとき)
// ==========================================
function asjLoadCookie_Return(){

	//廃棄日指定
	if( $("#tgf440HaikiShitei").val() != "" ){
		frmKensaku.rdoHaikibiShitei[$("#tgf440HaikiShitei").val()].click();
	}
	
	//廃棄日From
	if ( $("#tgf440HaikiFrom").val() != "") {
		$("#idFromYear").val([$("#tgf440HaikiFrom").val().slice(0,4)]);
		$("#idFromMonth").val([$("#tgf440HaikiFrom").val().slice(5,7)]);
		$("#idFromDay").val([$("#tgf440HaikiFrom").val().slice(-2)]);
	}else{
		$("#idFromYear").val([$("#idHaikibi_Selector").val().slice(0,4)]);
		$("#idFromMonth").val([$("#idHaikibi_Selector").val().slice(5,7)]);
		$("#idFromDay").val([$("#idHaikibi_Selector").val().slice(-2)]);
	}
	
	//廃棄日To
	if( $("#tgf440HaikiTo").val() != "" ){
		$("#idToYear").val([$("#tgf440HaikiTo").val().slice(0,4)]);
		$("#idToMonth").val([$("#tgf440HaikiTo").val().slice(5,7)]);
		$("#idToDay").val([$("#tgf440HaikiTo").val().slice(-2)]);
	}else{
		$("#idToYear").val("0000");
		$("#idToMonth").val("00");
		$("#idToDay").val("00");
	}

	//部門名
	$("#idSelect_Bumon_Name").val($("#tgf440HaikiBumonName").val());
}

// ====================================================
// 機能概要: 明細のﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjSubmit(jTransitFlag,jHaikibi,jTempo,jBumon,jMenu){
	
	$("#TransitFlag").val(jTransitFlag);
	$("#Haikibi").val(jHaikibi);
	$("#Tempo").val(jTempo);
	$("#Bumon").val(jBumon);
	$("#Menu").val(jMenu);
    
	$("#MenuCodeKbn").val($("#hidMenuCodeKbn").val());
	$("#MenuCodeFrom").val($("#hidMenuCodeFrom").val());
	$("#MenuCodeTo").val($("#hidMenuCodeTo").val());
	$("#MenuName").val($("#hidMenuName").val());
	
	$("#ShokuzaiShiteiFlg").val($("#hidShokuzaiShiteiFlg").val());
	$("#MenuList_WkSystemTime").val($("#hidWkSystemTime").val());

	$("#ShokuzaiCodeKbn").val($("#hidShokuzaiCodeKbn").val());
	$("#ShokuzaiCodeFrom").val($("#hidShokuzaiCodeFrom").val());
	$("#ShokuzaiCodeTo").val($("#hidShokuzaiCodeTo").val());
	$("#ShokuzaiName").val($("#hidShokuzaiName").val());
	
	var xParameter = cfCreateParameterObj("formsubmit");
    var xDataMap = xParameter.getDataMap();
	asDebugShowMap(xDataMap);

	document.formsubmit.submit();
}

// -->

</script>
<%
End Sub
%>
