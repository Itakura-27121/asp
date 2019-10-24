<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Layer1()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : 食材検索設定画面(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 17.9.25  No.17_040 セレクトボックス未生成の場合は無視するように修正 by 松尾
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
		    case "imgSubSearch":	// 『検索』（コマンド）
		        if ($("#idDaiBunruiSelector").val() || $("#idChuBunruiSelector").val() || $("#idShiiresakiHaisouPatternSelectorLayer").val()) {
		            // 一番上にScrollTopさせる
		            $(window).scrollTop(0);
				
		            // クッキー値保存
		            asjSetCookie();
				
		            // 入力検索条件をチェック
		            if (asCheckInput_Layer() == false) {break;};
				
		            // 検索実行
		            asLayerMeisaiSearch();
		        }
		        break;
			case "imgSetting":	// 『設定』（コマンド）

				// 処理モードをセット
				var xIdx //インデックス(押下された行)
		        xIdx = $("img[name=imgSetting]").index(this); //インデックスをセット
				
				//設定処理
				afLineAddition(xIdx)
				
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	}).css("cursor","pointer");

	//検索条件部画像押下
	$("#idMinimize").live("click", function(){
		asChangeCommonRecipeHedderDisplay();
	})
})
// -->
</script>
<%
End Sub
%>

<%
Sub asCreateJavascriptHtml_Layer2()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Layer2() 
'*  機能概要    : 食材検索設定画面(ﾚｲﾔｰ)のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************	

	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelector", apblnConst_DebugMode)
	'仕入先配送パターンセレクトボックスを利用
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelectorLayer", apblnConst_DebugMode)
	'企業セレクトボックスを利用(2)
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector2", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
  //食材コードのラジオボタン変更時処理
	$("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
	
	//Cookie読込
	asjLoadCookie();

});

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');
	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		
		break;
		
	//【範囲指定】
	case "3": 
		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "1": 
		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		
		break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asCheckInput_Layer
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asCheckInput_Layer(){
	// ◆食材コード
	if ($("input[name=rdoShokuzai]:checked").val() == "1") {
		//複数指定	
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xShokuzaiF =  $("#txtSyokuzaiCode").val()
		xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(",,", ",");	
	
		var xTempArray = xShokuzaiF.split(",");
		
		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
				$("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
				
				//桁数チェック
				if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeTmp",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				
				//英数値チェック(かつ必須チェック)
				if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeTmp','食材コード',true)){
					$("#txtSyokuzaiCode").focus();
					return false;
				}

			} else {
				xTempArray.splice(i, 1);
			}
		}
		
		if (xTempArray.length > 50) {
			alert("50件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}
	} else {
		
		//名称SQLチェック
		cfValidateSQL_ById('txtSyokuzaiCode_From');
		
		//英数値チェック
		if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true)==false ){return false;}
	
		if ($("input[name=rdoShokuzai]:checked").val() == "3") {
		//範囲指定
			//名称SQLチェック
			cfValidateSQL_ById('txtSyokuzaiCode_To');
		
			//英数値チェック
			if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true)==false ){return false;}

			// 大小比較チェック
			if (!(afValidateValCompare_ById('txtSyokuzaiCode_From', 'txtSyokuzaiCode_To'))) {return false;}
		
		}
	}
	
	//  ◆食材名称	
	//名称SQLチェック
	cfValidateSQL_ById('txtSyokuzaiNm');
	
	//桁数チェック
	if (cfValidateZenkakuLength_ById('txtSyokuzaiNm', 50)==false){return false;}
	
	//  ◆規格	
	//名称SQLチェック
	cfValidateSQL_ById('txtKikaku');
	
	//桁数チェック
	if (cfValidateZenkakuLength_ById('txtKikaku', 20)==false){return false;}
	
	return true;
}


//機能概要 文字大小比較チェック
function afValidateValCompare_ById(xId1,xId2) {
	return afValidateValCompare_jQueryObj($("#"+xId1), $("#"+xId2))
}
function afValidateValCompare(xObj1,xObj2) {
	return afValidateValCompare_jQueryObj($(xObj1), $(xObj2))
}
function afValidateValCompare_jQueryObj($Obj1, $Obj2) {

	var xValue1=$Obj1.val();
	var xValue2=$Obj2.val();
	if (xValue1!="" && xValue2!=""){
		if (xValue1 > xValue2){
			alert("範囲指定が誤っています");
			csFocus($Obj1);
			return false;
		}
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : aslayerMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asLayerMeisaiSearch() {
    // 明細Divをクリア
    $("#divLayerMessage1").hide();
    $("#divLayerMessage2").hide();
	$("#divDummyMeisaiLayer").html("");
	$("#divDummyMeisaiLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	
	//食材コード:複数選択時
	if($("input[name=rdoShokuzai]:checked").val() == 1){

		jShokuzaiF =  $("#txtSyokuzaiCode").val()
		jShokuzaiF = jShokuzaiF.replace(/\r\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\r/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(",,", ",");
		
	}else{
		//複数選択以外
		jShokuzaiF =  $("#txtSyokuzaiCode_From" ).val();
	}
	
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		, lngDaibunruiCD			: $("#idDaiBunruiSelector option:selected").val()
		, lngChubunruiCD			: $("#idChuBunruiSelector option:selected").val()
		, intrdoShokuzai	    	: $("input[name=rdoShokuzai]:checked").val()
		, strShokuzaiCdF	    	: jShokuzaiF
		, strShokuzaiCdT	    	: $("#txtSyokuzaiCode_To" ).val()
		, strSyokuzaiNm        		: afAjaxSearch_EscapeSJIS($("#txtSyokuzaiNm").val())
		, strKikaku       			: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		, intToriatukaiSyokuzai 	: $("input[name=rdoToriatukaiSyokuzai]:checked" ).val()
		, intHaisouPattern		 	: $("#idShiiresakiHaisouPatternSelectorLayer option:selected").val()
		, intOrderBookTouroku 		: $("input[name=rdoOrderBookTouroku]:checked" ).val()
		, strHedderShiirebi			: $("input[name=hidNouhinDay]").val()
		, intHedderTenpoCD        	: $("input[name=hidTenpoCD]").val()
		, lngHedderShiiresakiCD     : $("input[name=hidShiiresakiCD]").val()
		, OnePageKensu				: $("#sel_MaxCount").val()
		, strKitenDay	 		 	: $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 	: $("#idSelect_Common_Mode").val()
	//	, intTankaHensyuFlg			: $("input[name=hidTankaHensyuJoken]").val()
		, lngSentakuKigyoCD			: $("input[name=hidKigyoCD]").val()
		, lngEigyousyoCD			: $("input[name=Select_Common_LogonEigyoshoCd]").val()
		, lngKamokuHininKubun	    : $("#hidKamokuHininKubun").val()
	}
	asDebugShowMap(xDataMap, "asLayerMeisaiSearch")
	$("#divDummyMeisaiLayer").load
		(  "../tjf060/kensaku_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asLayerMeisaiSearchLayer_CallBack(text, status);}
		);
}
function asLayerMeisaiSearchLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage_Layer("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("#divLayerMessage1").show();
		    $("#divLayerMessage2").show();

		    $("#imgCmdConfirm").show();
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divDummyMeisaiLayer").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage_Layer("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divDummyMeisaiLayer").html(text);
		$("#divDummyMeisaiLayer").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetHedderDisplay(1);
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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
		 intPageHoukou       			: xintPageHoukou
		 , lngRcdNumber        			: xlngRcdNumber
		 , strLogName      				: "<% = apstrLogName %>"
		 , lngDaibunruiCD 				: $("#hidDaibunruiCD").val()
		 , lngChubunruiCD 				: $("#hidChubunruiCDr").val()
		 , intrdoShokuzai 				: $("#hidrdoShokuzai").val() 
		 , strShokuzaiCdF 				: $("#hidShokuzaiCdF").val()
		 , strShokuzaiCdT 				: $("#hidShokuzaiCdT").val()
 		 , strSyokuzaiNm 				: afAjaxSearch_EscapeSJIS($("#histrSyokuzaiNm").val())
		 , strKikaku 					: afAjaxSearch_EscapeSJIS($("#hidKensakuHedderKikaku").val())		  
		 , intToriatukaiSyokuzai 		: $("#hidToriatukaiSyokuzai").val()
		 , intHaisouPattern		 		: $("#hidHaisouPatternSelect").val()
		 , intOrderBookTouroku 			: $("#hidOrderBookTouroku").val()
		 , strHedderShiirebi 			: $("input[name=hidNouhinDay]").val()
		 , intHedderTenpoCD        		: $("input[name=hidTenpoCD]").val()
		 , lngHedderShiiresakiCD 		: $("input[name=hidShiiresakiCD]").val()
		 , OnePageKensu	        		: $("#hidMaxCount").val()		 
		 , strKitenDay	 		 		: $("#idSelect_Common_KitenDay").val()
		 , intFcMode			 	 	: $("#idSelect_Common_Mode").val()
	   //, intTankaHensyuFlg			: $("input[name=hidTankaHensyuJoken]").val()
		 , lngSentakuKigyoCD			: $("input[name=hidKigyoCD]").val()
		 , lngKamokuHininKubun	        : $("#hidKamokuHininKubun").val()
	}
	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asReDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divDummyMeisaiLayer").html("");
	$("#divDummyMeisaiLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap, "asLayerMeisaiSearch")
	$("#divDummyMeisaiLayer").load
		(  "../tjf060/kensaku_ajax_search.asp"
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
			afShowMessage_Layer("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage_Layer("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divDummyMeisaiLayer").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage_Layer("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divDummyMeisaiLayer").html(text);
		$("#divDummyMeisaiLayer").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: クリア押下時の処理
'*	引数			: 
'*	備考			:
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 17.9.25  No.17_040 セレクトボックス未生成の場合は無視するように修正 by 松尾
'************************************************************************
%>
function asjClearSubWin() {
    if ($("#idDaiBunruiSelector").val() || $("#idChuBunruiSelector").val() || $("#idShiiresakiHaisouPatternSelectorLayer").val()) {
        if (confirm(MSG_COMF016)) {
            <%'リセット処理 %>
            <%' 検索条件をクリア %>
            frmSyokuzaiSearch.reset();	
            $("#idDaiBunruiSelector").change();
            $("#idShiiresakiHaisouPatternSelectorLayer").val($("#idShiiresakiHaisouPatternSelectorLayer_InitValue").val()).prop("selected", "selected")
            // 検索条件入力部表示化
            asSetHedderDisplay(0);
		
            //明細部非表示
            $("#divSyokuzaiMeisai").hide();
            $("#divLayerMessage1").hide();
            $("#divLayerMessage2").hide();	
            //Cookieの読み込み
            asjLoadCookie();
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : afLineAddition
'*	機能概要    : 親画面の明細追加処理
'*	引数        : vIdx:押下されたIndex
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'************************************************************************
%>
function afLineAddition(vIdx) {

	var xMeisaiIdx 	//追加する行取得
	xMeisaiIdx = 0;
	for (var i=0;i<6;i++){
		if ($("input[name=hidMeisaiKoushin]").eq(i).val() == "9"){
			xMeisaiIdx = i;
			break;
		}
	}
    //==========================================
    //  科目違い伝票登録否認区分 = 1 (認めない）のとき・・・科目CDのチェックを行う
    //==========================================
	if ($("input[name=hidKamokuHininKubun]").val() == "1"){
	    if (xMeisaiIdx > 0){
            //１行目の科目と選択食材の科目が違う場合はメッセージ出力して終了
	        if ($("input[name=hidMeisai_KamokuCD]").eq(0).val() != $("input[name=hidKensaku_KamokuCD]").eq(vIdx).val()){
	            var xMessage 
	            xMessage = "選択した食材ＣＤ " + $("input[name=hidKensaku_SyokuzaiCD]").eq(vIdx).val() + " は科目が１行目と異なります。\n";
	            xMessage = xMessage + "（１行目：" + $("input[name=hidMeisai_KamokuName]").eq(0).val() + "　" + (parseInt(xMeisaiIdx) + 1) + "行目：" + $("input[name=hidKensaku_KamokuName]").eq(vIdx).val() + "）\n";
	            xMessage = xMessage + "伝票には１行目と同じ科目の食材のみ登録できます。\n";
	            xMessage = xMessage + $("input[name=hidKensaku_KamokuName]").eq(vIdx).val() + "は別伝票で登録して下さい。";
	            alert(xMessage);
	            return;
	        }
	    }
	}

	//==========================================
	//  隠し項目に追加
	//==========================================
	
	$("input[name=hidMeisaiKoushin]").eq(xMeisaiIdx).val("2");	                                                       // [更新フェーズ]
	$("input[name=hidKikaku]").eq(xMeisaiIdx).val($("input[name=hidKensaku_Kikaku]").eq(vIdx).val());                  //【規格】	
	$("input[name=hidIrisu]").eq(xMeisaiIdx).val($("input[name=hidKensaku_Irisu]").eq(vIdx).val())                     //【入数】
	$("input[name=hidKigyoSyokuCD]").eq(xMeisaiIdx).val($("input[name=hidKensaku_SyokuzaiCD]").eq(vIdx).val());		   //【企業食材ｺｰﾄﾞ】
	$("input[name=hidGyosyaSyokuCD]").eq(xMeisaiIdx).val($("input[name=hidKensaku_GyosyaSyokuzaiCD]").eq(vIdx).val()); //【業者食材ｺｰﾄﾞ】
	$("input[name=hidMeisaiSyukkaSu]").eq(xMeisaiIdx).val("0");														   //【出荷数量】
	
	if($("input[name=hidKensaku_Syokuti]").eq(vIdx).val() == "1"){
		//【単価：本部売価】【マスタ単価】
		$("input[name=hidMeisaiTanka]").eq(xMeisaiIdx).val("");
		$("input[name=hidMTanka]").eq(xMeisaiIdx).val("");
		$("input[name=hidMTankatxt]").eq(xMeisaiIdx).val("");
		$("input[name=hidNomalTanka]").eq(xMeisaiIdx).val("");     //出荷単価(固定値用)
		//【店舗単価：店舗売価ﾞ】【マスタ店舗単価】
		$("input[name=hidMeisaiTenTanka]").eq(xMeisaiIdx).val("");
		$("input[name=hidMTenTanka]").eq(xMeisaiIdx).val("");
		$("input[name=hidMTenTankatxt]").eq(xMeisaiIdx).val("");
		$("input[name=hidNomalTenpoTanka]").eq(xMeisaiIdx).val("");//店舗出荷単価(固定値用)
	}else{
		//【単価：本部売価】【マスタ単価】
		$("input[name=hidMeisaiTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val());
		$("input[name=hidMTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val());
		$("input[name=hidMTankatxt]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val());
		$("input[name=hidNomalTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val());		//出荷単価(固定値用)
		//【店舗単価：店舗売価ﾞ】【マスタ店舗単価】
		$("input[name=hidMeisaiTenTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val());
		$("input[name=hidMTenTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val());
		$("input[name=hidMTenTankatxt]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val());
		$("input[name=hidNomalTenpoTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val());	//店舗出荷単価(固定値用)
	}
	$("input[name=hidMeisaiKingaku]").eq(xMeisaiIdx).val("0");	                                                        	//【金額】
	$("input[name=hidMeisaiTenKingaku]").eq(xMeisaiIdx).val("0");													    	//【店舗金額】
	$("input[name=hidSoubaKbn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_SoubaKbn]").eq(vIdx).val());			    	// [相場品区分]
	$("input[name=hidZeiKbn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_SyouhiKbn]").eq(vIdx).val());			    	// [消費税区分]
	$("input[name=hidSyokuchiKbn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_Syokuti]").eq(vIdx).val());			    	// [諸口区分]
	$("input[name=hidVMTekiFlg]").eq(xMeisaiIdx).val($("input[name=hidKensaku_VMTekiFlg]").eq(vIdx).val());			    	// [店舗仕入単価適用ﾌﾗｸﾞ]
	$("input[name=hidVMFLG]").eq(xMeisaiIdx).val($("input[name=hidKensaku_VMFLG]").eq(vIdx).val());					    	// [VM単価の使用判断ﾌﾗｸﾞ]
	$("input[name=hidVMUPRt]").eq(xMeisaiIdx).val($("input[name=hidKensaku_UPRate]").eq(vIdx).val());	                	// UP率
	$("input[name=hidVMUPKn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_UPMoney]").eq(vIdx).val());	                	// UP額
	$("input[name=hidVMHasuKbn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HasuSyoriKubun]").eq(vIdx).val());        	// 端数処理区分
	$("input[name=hidVMHsuketa]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HasuKeta]").eq(vIdx).val());	            	// 端数桁数
	$("input[name=hidTankaKbn]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoTankaTekiyouKubun]").eq(vIdx).val());		//店舗単価適用区分
	$("input[name=hidUpTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_UpTanka]").eq(vIdx).val());						//元店舗売価
	$("input[name=hidSyokuzaiID]").eq(xMeisaiIdx).val($("input[name=hidKensaku_SyokuzaiID]").eq(vIdx).val());				//食材ID
	$("input[name=hidMasterTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_HonbuBaika]").eq(vIdx).val());				//仕入単価
	$("input[name=hidMasterTanka1]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka1]").eq(vIdx).val());			//旧本部売価
	$("input[name=hidMasterTanka2]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka2]").eq(vIdx).val());			//新本部売価
	$("input[name=hidMasterTanka3]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka3]").eq(vIdx).val());			//業者旧本部売価
	$("input[name=hidMasterTanka4]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka4]").eq(vIdx).val());			//業者新本部売価
	$("input[name=hidMasterTanka5]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka5]").eq(vIdx).val());			//前回旧本部売価
	$("input[name=hidMasterTanka6]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka6]").eq(vIdx).val());			//前回新本部売価
	$("input[name=hidMasterTanka7]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka7]").eq(vIdx).val());			//前回業者旧本部売価
	$("input[name=hidMasterTanka8]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTanka8]").eq(vIdx).val());			//前回業者新本部売価
	$("input[name=hidMasterTenTanka1]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka1]").eq(vIdx).val());
	$("input[name=hidMasterTenKbn1]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenKbn1]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka2]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka2]").eq(vIdx).val());
	$("input[name=hidMasterTenKbn2]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenKbn2]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka3]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka3]").eq(vIdx).val());
	$("input[name=hidMasterTenKbn3]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenKbn3]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka4]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka4]").eq(vIdx).val());
	$("input[name=hidMasterTenKbn4]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenKbn4]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka5]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka5]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka6]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka6]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka7]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka7]").eq(vIdx).val());
	$("input[name=hidMasterTenTanka8]").eq(xMeisaiIdx).val($("input[name=hidKensaku_MasterTenTanka8]").eq(vIdx).val());
	$("input[name=hidMotoNyuTTanka]").eq(xMeisaiIdx).val($("input[name=hidKensaku_TenpoBaika]").eq(vIdx).val());
    
	$("input[name=hidMeisai_KamokuCD]").eq(xMeisaiIdx).val($("input[name=hidKensaku_KamokuCD]").eq(vIdx).val());	    //科目CD
	$("input[name=hidMeisai_KamokuName]").eq(xMeisaiIdx).val($("input[name=hidKensaku_KamokuName]").eq(vIdx).val());	//科目名称
	
    //==========================================
	//  親画面の仕入伝票画面明細部に食材を追加
	//==========================================
	
	$("font[name=fntSyokuzaiaNm]").eq(xMeisaiIdx).text($("input[name=hidKensaku_KigyoSyokuzaiName]").eq(vIdx).val());		//【食材名】
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		$("font[name=fntKikaku]").eq(xMeisaiIdx).text($("input[name=hidKikaku]").eq(xMeisaiIdx).val());						//【規格】
	<%Else%>
		if($("input[name=hidKikaku]").eq(xMeisaiIdx).val()==""){
			$("font[name=fntKikaku]").eq(xMeisaiIdx).text($("input[name=hidKikaku]").eq(xMeisaiIdx).val());
		}else{
			$("font[name=fntKikaku]").eq(xMeisaiIdx).text("【" + $("input[name=hidKikaku]").eq(xMeisaiIdx).val() + "】");
		}
	<%End If%>
	
	$("input[name=txtSyukkaQuantity]").eq(xMeisaiIdx).val("");																//【出荷数量】※新規登録の際は、仕入数量編集可
	$("input[name=txtSyukkaQuantity]").eq(xMeisaiIdx).css("display","block");
	$("font[name=fntSyukkaTani]").eq(xMeisaiIdx).text($("input[name=hidKensaku_SyukkaTani]").eq(vIdx).val());				//【出荷単位】
	//【出荷単価】
	var xSyukkaTanka =  $("input[name=hidMeisaiTanka]").eq(xMeisaiIdx).val()
	    xSyukkaTanka =  cfFmtPoint(xSyukkaTanka,2);  		//小数変換
	    xSyukkaTanka = cfTextChgNumToStr(xSyukkaTanka,1);	//本部売価：3桁区切り
	$("font[name=fntTanka]").eq(xMeisaiIdx).text(xSyukkaTanka);
	$("input[name=txtTanka]").eq(xMeisaiIdx).val(xSyukkaTanka);
	//【店舗単価】
	var xTenTanka = $("input[name=hidMeisaiTenTanka]").eq(xMeisaiIdx).val()
	    xTenTanka =  cfFmtPoint(xTenTanka,2);  		//小数変換
	    xTenTanka = cfTextChgNumToStr(xTenTanka,1);	//本部売価：3桁区切り
	$("font[name=fntTenpoTanka]").eq(xMeisaiIdx).text(xTenTanka);
	$("input[name=txtTenpoTanka]").eq(xMeisaiIdx).val(xTenTanka);
	
	$("font[name=fntIrisu]").eq(xMeisaiIdx).text($("input[name=hidKensaku_Irisu]").eq(vIdx).val());						//【入数】
	$("font[name=fntJuchuSu]").eq(xMeisaiIdx).text("0");                                                                //【受注数】
	$("font[name=fntJuchuTani]").eq(xMeisaiIdx).text($("input[name=hidKensaku_JuchuTani]").eq(vIdx).val());             //【受注単位】
	$("font[name=fntSyokuzaiCD]").eq(xMeisaiIdx).text($("input[name=hidKensaku_GyosyaSyokuzaiCD]").eq(vIdx).val());		//【業者食材ｺｰﾄﾞ】
	$("font[name=fntKingaku]").eq(xMeisaiIdx).text($("input[name=hidMeisaiKingaku]").eq(xMeisaiIdx).val());				//【金額】
	$("font[name=fntTenpoKingaku]").eq(xMeisaiIdx).text($("input[name=hidMeisaiTenKingaku]").eq(xMeisaiIdx).val());     //【店舗金額】
    
    //(ソフメリ対応企業の場合)提供時間セレクトの生成
	if( $("#hidSoftoMeritUseFlg").val() == "<% cwStr(P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST) %>" ){
	    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then 'PC%>
	        afCreateTeikyoTimeSelectBox($("select[name=selTeikyoTime]").eq(xMeisaiIdx).attr("id"));
	        $("img[name=imgJisshiDateCalender]").eq(xMeisaiIdx).css("display","inline");

	        $("input[name=hidJisshiDateY]").eq(xMeisaiIdx).val($("#idNouhinYear").val());
	        $("input[name=hidJisshiDateM]").eq(xMeisaiIdx).val($("#idNouhinMonth").val());
	        $("input[name=hidJisshiDateD]").eq(xMeisaiIdx).val($("#idNouhinDay").val());
	        afJisshiDateLabelSet(xMeisaiIdx);
	        $("span[name=lblJisshiDate]").eq(xMeisaiIdx).css("display","inline");
	        $("select[name=selTeikyoTime]").eq(xMeisaiIdx).css("display","block");
	        $("input[name=txtShokusyu]").eq(xMeisaiIdx).css("display","block");
	        $("input[name=txtRyoriName]").eq(xMeisaiIdx).css("display","block");
        <%End If%>
	}
	
	//=========================================
	//食材追加に伴う処理
	//=========================================
	
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC%>
		//xMeisaiIdxが5になったら、レイヤーを閉じる
		if(xMeisaiIdx==5){
			$("#imgDenpyoSyokuzaiTuika").css("display","none");
			$("#imgCloser").click();
		}
		
		//「単価修正する/しない」ラジオボタン判断(PC時のみ)
		afTankaSyuuseiJudge(1);
		
	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	'ｽﾏｰﾄﾌｫﾝ端末 %>
		//明細ブロックの表示
		$("div[name=CloneMoto]").eq(xMeisaiIdx).toggle(true);
		$("input[name=txtTanka]").eq(xMeisaiIdx).css("display","block");
		$("font[name=fntTanka]").eq(xMeisaiIdx).css("display","none");
		$("input[name=txtTenpoTanka]").eq(xMeisaiIdx).css("display","block");
		$("font[name=fntTenpoTanka]").eq(xMeisaiIdx).css("display","none");				
		if (xMeisaiIdx < 6-1) {
			return true;
		} else {
			cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
			//検索明細部リセット
			asjClearSubWin_Return()
			
			//追加ボタン：非表示
			$("#tblAddMeisaiRow").css("display","none");
		}
	<%Else
	'ﾀﾌﾞﾚｯﾄ端末%>
        //明細ブロックの表示	
		$("tr[name=CloneMoto]").eq(xMeisaiIdx).toggle(true);
		$("input[name=txtTanka]").eq(xMeisaiIdx).css("display","block");
		$("font[name=fntTanka]").eq(xMeisaiIdx).css("display","none");		
		$("input[name=txtTenpoTanka]").eq(xMeisaiIdx).css("display","block");		
		$("font[name=fntTenpoTanka]").eq(xMeisaiIdx).css("display","none");
		if (xMeisaiIdx < 6-1) {
			return true;
		} else {
			cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
			//検索明細部リセット
			asjClearSubWin_Return()
			
			//追加ボタン:非表示
			$("#tblAddMeisaiRow").css("display","none");
		}
		<%End If%>
        
}

<%
'************************************************************************
'*	機能概要    : 検索部表示/非表示制御処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
//=======================================================================
//  機能概要      : 共通ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeCommonRecipeHedderDisplay(){
	if (document.getElementById('divHedderOpenClose').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(0);
	}else{
		//非表示にする
		asSetHedderDisplay(1);
	}
}

//=======================================================================
//  機能概要      : 明細部ﾍｯﾀﾞｰ表示･非表示切替
//=======================================================================
function asSetHedderDisplay(vFlg){
	switch(vFlg){
		case 0:
			$("#divHedderOpenClose").show();
			//画像はOPENの画像に
			$("#idMinimize").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
			break;
		case 1:
			$("#divHedderOpenClose").hide();
			//画像はOPENの画像に
			$("#idMinimize").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
			break;
	}
}

<%
'************************************************************************
'*	機能概要    : (ソフメリ対象企業専用)提供時間のセレクトボックス生成
'*	引数        : vObjId : 対象セレクトのId
'*	備考        : 
'*  更新履歴    : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function afCreateTeikyoTimeSelectBox(vObjId) {
    // セレクト内部をクリア
    $("#" + vObjId).html("");
    // ajaxWait画像を表示
    afAjaxWaitShow()

    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
    var xDataMap = {
        strLogName      		 : "<% = apstrLogName %>"
		, intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_TEIKYO_TIME_BOX_CREATE) %>
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
		, strUriageDay			 : $("input[name=hidUriageDay]").val()
    }
    asDebugShowMap(xDataMap)
    $("#" + vObjId).load
		(  "../tjf060/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {afCreateTeikyoTimeSelectBox_CallBack(text, status);}
		);
}
function afCreateTeikyoTimeSelectBox_CallBack(text, status) {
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
            default:	// コメント表示あり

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
        };
    // ajaxWait画面非表示化
    afAjaxWaitHide();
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

	//▼表示件数
	xValue = csGetCookie("tsf050Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "10";
	}
	$("#sel_MaxCount").val(xValue);
	
	//▼食材コード(ラジオボタン)
	xValue = csGetCookie("tsf050SyokuzaiCD");
	if (xValue == "" || xValue == "undefined") {
		xValue = "0";
	}
	frmSyokuzaiSearch.rdoShokuzai[xValue].click();
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("tsf050Hyouji", $("#sel_MaxCount").val());	//表示件数
	csSetCookie("tsf050SyokuzaiCD",$("input[name=rdoShokuzai]:checked").val());	//食材コード
}

<%'【▼ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ処理】▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin_Return
'*	機能概要		: 食材検索戻る押下時の処理
'*	引数			: 
'*	備考			:
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asjClearSubWin_Return() {

    <%'リセット処理 %>
    <%' 検索条件をクリア %>
	frmSyokuzaiSearch.reset();	
	$("#idDaiBunruiSelector").change();

	//明細部非表示
	$("#divSyokuzaiMeisai").hide();

	//Cookieの読み込み
	asjLoadCookie();
	
	cfSlidePage("divSearchPage_Syokuzai", "divDisplayAll", "right");
}

<%'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲%>
// -->
</script>
<%
End Sub
%>