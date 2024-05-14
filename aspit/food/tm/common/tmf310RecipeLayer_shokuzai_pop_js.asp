<!-- tmf310RecipeLayer_shokuzai_pop_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: tmf310RecipeLayer_shokuzai_pop_js.asp
'*  機能概要	: ポップアップ表示
'*  備考		: ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Sub asTMF310LayerCreateJavascriptHtml_DefaultSyokuzai()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_DefaultSyokuzai()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考		: ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************

%>
<script type="text/javascript">
<!--
history.forward();


	var xValue;
    
	if ($(document).on) {
        
	    //閉じるボタン押下
	    $(document).on("click", "#imgTMF310LayerSubwinClose", function(){
	        window.close();
	    })
	
	    // 食材コード・指定方法
	    $(document).on("click", "input[name=rdoSyokuzaiSearchCode]", function(){
	        asTMF310LayerRdoChangeSearch(2);
	    })

	}else{
	    //閉じるボタン押下
	    $("#imgTMF310LayerSubwinClose").live("click", function(){
	        window.close();
	    })
	
	    // 食材コード・指定方法
	    $("input[name=rdoSyokuzaiSearchCode]").live("click", function(){
	        asTMF310LayerRdoChangeSearch(2);
	    })

	}
	var xValue
	//食材検索ラジオボタン設定
	xValue = asTMF310LayerGetCookieWithDefault("rdoSyokuzaiCode", "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoSyokuzaiSearchCode]").val([xValue]);
	xValue = asTMF310LayerGetCookieWithDefault("selKensu", "<% = P_CON_TMF310_LAYER_MAX_COUNT_DEFAULT %>");
	$("input[name=selSyokuzaiSearchDispCount]").val([xValue]);
	asTMF310LayerRdoChangeSearch(2);
	
    // -->

    <%'
	'************************************************************************
    '*  JS関数名    : asClosePopup
    '*  機能概要    : ポップアップのクローズ処理
    '*  備考        : 
    '*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by H.Ishikawa
    '************************************************************************
	%>
    var apWindowTMFK20;
	function asClosePopup() {
	    if (apWindowTMFK20 != null && !apWindowTMFK20.closed) {
	        apWindowTMFK20.close();
	    }
	}
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		call asTMF310LayerCreateJavascriptSyokuzaiSearchHtml_Meisai()
	End If
	
End Sub

Sub asTMF310LayerCreateJavascriptSyokuzaiSearchHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptSyokuzaiSearchHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	'--------------------------------------------------
	'大分類セレクトボックスを利用（Value：企業CD8桁+大分類CD4桁）
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idTMF310LayerSyokuzaiSearchDaiBunruiSelector", agblnDebugMode)
	'中分類セレクトボックスを利用（Value：大分類CD4桁+中分類CD4桁）
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idTMF310LayerSyokuzaiSearchChuBunruiSelector", agblnDebugMode)
	'仕入先セレクトボックスを利用（Value：仕入先CD）
	Call csIncludeShiiresakiSelectHeader_Param("idTMF310LayerShiiresakiSelectorSecond", agblnDebugMode)


%>

<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asTMF310LayerMeisaiSyokuzaiSearchInitial
'*	機能概要    : 初期食材検索(ajax)
'*	引数        : vPhase : フェーズ
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerMeisaiSyokuzaiSearchInitial(vPhase) {
	
    $("#hidTMF310LayerSyokuzaiPageHoukou").val(0);
    $("#hidTMF310LayerSyokuzaiSearchRecNum").val(0);
    asTMF310LayerMeisaiSyokuzaiSearch(vPhase)
}
<%
'************************************************************************
'*	JS関数名    : asTMF310LayerMeisaiSyokuzaiSearch
'*	機能概要    : 食材検索(ajax)
'*	引数        : vPhase : フェーズ
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerMeisaiSyokuzaiSearch(vPhase) {

	//ウィンドウフェーズ (0:ポップアップ 1:レイヤ)
	var xParentFlg = $("#hidTMF310LayerWindowKbn").val() -0;

	// 明細Divを非表示化
	$("#TMF310Layer_search_syokuzai_detail").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xNewOldKbn
	var xFirstSecondKbn
	var xNewOldDisp
	var xParamNm
	var xSelKigyoCd
	var xSelGyotaiCd
	var xSelTenpoCd
	var xSelGyotaiList
	var xSelTenpoList
	var xFirstSecondKbn
	var xMenuSiyoFlg
	var xTaisyobi	
	var xMeisaiPhase	
	var xMenuPhase
	var xHanseihinRecipeTani
	var xMenuCd
	var xGyotaiTenpoTransitionFlg
	var xDebugMode
	var xZeiHyojiKbn = 0;
	var xNewReserveDay;

	if(xParentFlg == 0){
		//ポップアップウィンドウ
		xNewOldKbn = $("#hidTMF310LayerNewOldKbn").val()
		xFirstSecondKbn = $("#hidTMF310LayerFirstSecondKbn").val()
		
		if(xNewOldKbn == 0 ){
			xNewOldDisp = "Common";
		}else{
			xNewOldDisp = "New";
		}
		if(xFirstSecondKbn == 1){
			xParamNm = xNewOldDisp + "First";
		}else{
			xParamNm = xNewOldDisp + "Second";
		}
		var xKaisu = (window.opener.$("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val() -0)
		var xSelZumiSyokuzaiCdComma = "";
		
		for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
			if(xIdx == 0){
				xSelZumiSyokuzaiCdComma = window.opener.$("#hidTMF310Layer" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val();
			}else{
				xSelZumiSyokuzaiCdComma = xSelZumiSyokuzaiCdComma + "," + window.opener.$("#hidTMF310Layer" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val();
			}
		}
		xSelKigyoCd =  window.opener.$("#hidTMF310LayerSelKigyoCd" ).val();
		xSelGyotaiCd = window.opener.$("#hidTMF310LayerSelGyotaiCd" ).val();
    	xSelTenpoCd = window.opener.$("#hidTMF310LayerSelTenpoCd" ).val();
		//xFirstSecondKbn = window.opener.$("#hidTMF310LayerFirstSecondKbn" ).val();
		xMenuSiyoFlg = window.opener.$("#hidTMF310LayerMenuSiyoFlg" ).val();
		xTaisyobi = window.opener.$("#hidTMF310LayerTaisyobi" ).val();
		xMenuPhase = window.opener.$("#hidTMF310LayerMenuPhase" ).val();
		xHanseihinRecipeTani = window.opener.$("#hidTMF310LayerHanseihinRecipeTani" ).val();
		xMenuCd = window.opener.$("#hidTMF310LayerSelMenuCd" ).val();
		xGyotaiTenpoTransitionFlg = window.opener.$("#hidTMF310LayerGyotaiTenpoTransitionFlg" ).val();
		xDebugMode = window.opener.$("#hidTMF310LayerDebugMode" ).val();
	}else{
		//レイヤー
		xNewOldKbn = "";
		xFirstSecondKbn = "";
		xNewOldDisp = "";
		xParamNm = "";
		
		xSelKigyoCd 	= $("#hidTMF310LayerSelKigyoCd" ).val();
		xSelGyotaiCd 	= $("#hidTMF310LayerSelGyotaiCd" ).val();
		xSelTenpoCd 	= $("#hidTMF310LayerSelTenpoCd" ).val();
		xSelGyotaiList 	= $("#hidTMF310LayerSelGyotaiList" ).val();
		xSelTenpoList 	= $("#hidTMF310LayerSelTenpoList" ).val();
		xFirstSecondKbn = "";
		xMenuSiyoFlg 	= $("#hidTMF310LayerMenuSiyoFlg" ).val();
		xTaisyobi 		= $("#hidTMF310LayerSyokuzaiSearchTaisyobi" ).val();
		xMenuPhase = $("#hidTMF310LayerMenuPhase" ).val();
		xHanseihinRecipeTani = $("#hidTMF310LayerHanseihinRecipeTani" ).val();
		xMenuCd = "";
		xGyotaiTenpoTransitionFlg = $("#hidTMF310LayerGyotaiTenpoTransitionFlg" ).val();
		xDebugMode = $("#hidTMF310LayerDebugMode" ).val();
	}
	

	var xPageHoukou = $("#hidTMF310LayerSyokuzaiPageHoukou").val();
	var xRecNum = $("#hidTMF310LayerSyokuzaiSearchRecNum").val();
	var xSyokuzaiMeisai_Page = $("#selTMF310LayerSyokuzaiMeisai_Page" ).val();
	var xSelPage = $("#hidTMF310LayerSyokuzaiSearchSelPage").val();
	xNewReserveDay = $("#hidTMF310LayerSyokuzaiSearchNewReserveDay").val();
	
	if($("#hidTMF310LayerSyokuzaiPageHoukou").val() === undefined){
		xPageHoukou = "";
	}else{
		xPageHoukou = $("#hidTMF310LayerSyokuzaiPageHoukou").val();
	}
	if($("#hidTMF310LayerSyokuzaiSearchRecNum").val() === undefined){
		xRecNum = "";
	}else{
		xRecNum = $("#hidTMF310LayerSyokuzaiSearchRecNum").val();
	}
	if($("#selTMF310LayerSyokuzaiMeisai_Page").val() === undefined){
		xSyokuzaiMeisai_Page = "";
	}else{
		xSyokuzaiMeisai_Page = $("#selTMF310LayerSyokuzaiMeisai_Page").val();
	}
	if($("#hidTMF310LayerSyokuzaiSearchSelPage").val() === undefined){
		xSelPage = "";
	}else{
		xSelPage = $("#hidTMF310LayerSyokuzaiSearchSelPage").val();
	}
	if ($("#hidTMF310LayerSyokuzaiSearchZeiHyojiKbn").val() != undefined){
        xZeiHyojiKbn = $("#hidTMF310LayerSyokuzaiSearchZeiHyojiKbn").val();
    }
	
	//レイヤ用
	if($("#hidTMF310LayerMeisaiPhaseSyokuzaiChange").val() === undefined){
		xMeisaiPhase = "";
	}else{
		xMeisaiPhase = $("#hidTMF310LayerMeisaiPhaseSyokuzaiChange").val();
	}
	
	
	var xShiireCd 						= $("#idTMF310LayerShiiresakiSelectorSecond").val();
	var xDaibunruiCd 					= $("#idTMF310LayerSyokuzaiSearchDaiBunruiSelector").val();
	var xChubunruiCd 					= $("#idTMF310LayerSyokuzaiSearchChuBunruiSelector").val();
	var xSyokuzaiSearchNm 				= $("#txtTMF310LayerSyokuzaiSearchName").val();	
	var xRdoSyokuzaiSearchNameSearchKbn = $("input[name='rdoSyokuzaiSearchName']:checked").val() -0;
	var xrdoSyokuzaiHandling            = $("input[name='rdoSyokuzaiHandling']:checked").val() -0;
	var xSyokuzaiSearchCdFrom
	var xSyokuzaiSearchCdTo
	var xSyokuzaiSearchCdSearchKbn
	var xSyokuzaiSearchCdMulti = "";
	//食材ｺｰﾄﾞ検索部
	xSyokuzaiSearchCdSearchKbn = $("input:radio[name='rdoSyokuzaiSearchCode']:checked").val() -0;
	
	switch(xSyokuzaiSearchCdSearchKbn){
		case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>:
			xSyokuzaiSearchCdFrom = $("#txtTMF310LayerSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = "";
			break;
		case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var i;
			var xTemp = $("#txtTMF310LayerSyokuzaiSearchCode").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			var xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
				} else {
					xTempArray.splice(i, 1);
				}
			}
			$("#hidTMF310LayerSyokuzaiSearchCodeMulti").val( xTempArray.join(",") );
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidTMF310LayerSyokuzaiSearchCodeMulti").val()=="") {
				//$("#rdoMenuCode").val(<%= P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#txtTMF310LayerSyokuzaiSearchCode_From").val("");
				$("#txtTMF310LayerSyokuzaiSearchCodeTo").val("");
			}
			xSyokuzaiSearchCdFrom = "";
			xSyokuzaiSearchCdTo = "";
			xSyokuzaiSearchCdMulti = $("#hidTMF310LayerSyokuzaiSearchCodeMulti").val();
			break;
		case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_FORWARD%>:
			xSyokuzaiSearchCdFrom = $("#txtTMF310LayerSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = "";
			break;
		case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_RANGE%>:
			xSyokuzaiSearchCdFrom = $("#txtTMF310LayerSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = $("#txtTMF310LayerSyokuzaiSearchCode_To").val();
			break;
		
	}
	
	var xMeisaiPhase = 0;
	if (window.opener.$("#hidMeisaiPhase" ).val() != undefined){
	    xMeisaiPhase = window.opener.$("#hidMeisaiPhase" ).val();
	}
	
	csSetCookie("rdoSyokuzaiCode", $("input[name=rdoSyokuzaiSearchCode]:checked").val());
	
	$("#idTMF310LayerSyokuzaiSearchLayerMessageBlock").hide();
	$("#idTMF310LayerSyokuzaiSearchLayerButtonBlock").hide();
	// Ajax実行

	var xDataMap =
			{ hidPhase    						: vPhase
		    , hidLogName						: "<%=agstrLogName%>"
		  	, hidHyojiKbn 						: $("#hidTMF310LayerHyojiKbn").val()
		  	, hidWindowKbn						: xParentFlg
		  	, hidMeisaiPhase					: xMeisaiPhase
		  	, hidNewOldKbn						: xNewOldDisp
		  	, hidSelKigyoCd 					: xSelKigyoCd
		  	, hidSelGyotaiCd 					: xSelGyotaiCd
		  	, hidSelTenpoCd 					: xSelTenpoCd
		  	, hidSelGyotaiList 					: xSelGyotaiList
		  	, hidSelTenpoList 					: xSelTenpoList
		  	, hidFirstSecondKbn 				: xFirstSecondKbn
		  	, hidMenuSiyoFlg 					: xMenuSiyoFlg
		  	, hidTaisyobi 						: xTaisyobi
		  	, hidMeisaiPhaseSyokuzaiChange		: xMeisaiPhase
		  	, hidSelZumiSyokuzaiCdComma 		: xSelZumiSyokuzaiCdComma
		    , hidSyokuzaiPageHoukou				: xPageHoukou
			, hidSyokuzaiSearchRecNum			: xRecNum
		    , selSyokuzaiMeisai_Page			: xSyokuzaiMeisai_Page
		    , hidSyokuzaiSearchSelPage			: xSelPage
		    , selSyokuzaiSearchDispCount		: $("#selTMF310LayerSyokuzaiSearchDispCount").val()
		    , hidSyokuzaiSearchShiireCd			: xShiireCd
		    , hidSyokuzaiSearchDaibunruiCd		: xDaibunruiCd
		    , hidSyokuzaiSearchChubunruiCd		: xChubunruiCd
		    , hidSyokuzaiSearchCdFrom			: xSyokuzaiSearchCdFrom
		    , hidSyokuzaiSearchCdTo				: xSyokuzaiSearchCdTo
		    , hidSyokuzaiSearchCdMulti			: xSyokuzaiSearchCdMulti
		    , hidSyokuzaiSearchCdSearchKbn		: xSyokuzaiSearchCdSearchKbn
		    , hidSyokuzaiSearchNm				: afAjaxSearch_EscapeSJIS(xSyokuzaiSearchNm)
		    , hidSyokuzaiSearchNameSearchKbn	: xRdoSyokuzaiSearchNameSearchKbn
		    , hidSyokuzaiSearchHandling			: xrdoSyokuzaiHandling
			, hidMenuPhase 						: xMenuPhase
		  	, hidHanseihinRecipeTani 			: xHanseihinRecipeTani
		  	, hidSelMenuCd 						: xMenuCd
		  	, hidStrSyoriTime 					: $("#hidTMF310LayerStrSyoriTime").val()
		    , hidGyotaiTenpoTransitionFlg		: xGyotaiTenpoTransitionFlg
		    , hidDebugMode						: xDebugMode
		    , hidZeiHyojiKbn					: xZeiHyojiKbn
		    , hidNewReserveDay					: xNewReserveDay
			}


	csAspitLoad({
	    selector   : "#TMF310Layer_search_syokuzai_detail"
        ,name       : "asTMF310LayerMeisaiSyokuzaiSearch"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_shokuzai_search_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
	        case 'err':	// エラー
	            afTMF310LayerSyokuzaiLayerShowMessage("<%= MSG_ERR001%>");
	            break;
	        case 'data_none':	// 検索データ無し
	            afTMF310LayerSyokuzaiLayerShowMessage("<%= MSG_INF007%>");
	            break;
	        default:	// 正常終了
	            // 明細Divを表示化
	            $("#TMF310Layer_search_syokuzai_detail").show();
	            break;
	        }
	    }
            ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                // ajaxエラー
                afTMF310LayerSyokuzaiLayerShowMessage("<%= MSG_ERR001%>");
                <%If agblnDebugMode Then%>
                // エラー内容をHTML表示
                $("#TMF310Layer_search_syokuzai_detail").html(responseText);
                $("#TMF310Layer_search_syokuzai_detail").show();
                <%End If%>
	    }
            ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                // セッション切れチェック
                if (!csSessionCheck_Ajax(responseText)) {return;}
                // ajaxWait画面非表示化
                afAjaxWaitHide();
	    }
    });
}

<%
'************************************************************************
'*	JS関数名    : asOpenNewWindowTMFK20
'*	機能概要    : TMFK20へ遷移
'*	引数        : 無し  
'*	備考        : 無し
'*  更新履歴    : Rev 17.6.14 新規作成 by ishikawa
'************************************************************************
%>
function asOpenNewWindowTMFK20(){
  
    apWindowTMFK20
        = window.open("../../../food/common_t/vbs_null.asp"
    			    , "WindowTMFK20"
				    , "height=800,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    frmOpenTMFK20.hidKigyoCd.value              = window.opener.$("#hidTMF310LayerSelKigyoCd").val();
    frmOpenTMFK20.hidPopupMotoId.value          = "<% cwStr(SESSION("PROCID")) %>";
    frmOpenTMFK20.hidMenuSiyoFlg.value          = window.opener.$("#hidTMF310LayerMenuSiyoFlg").val();   
    
    //業態
    if (frmOpenTMFK20.hidMenuSiyoFlg.value == "<%= P_CON_TMF310_LAYER_MENU_SIYO_FLG_GYOTAI %>"){
        frmOpenTMFK20.hidGyotaiTenpoCd.value = window.opener.$("#hidTMF310LayerSelGyotaiCd").val();
    //店舗
    } else {
        frmOpenTMFK20.hidGyotaiTenpoCd.value = window.opener.$("#hidTMF310LayerSelTenpoCd").val();
    }
    //食材ｺｰﾄﾞ検索部
    switch(Number($("input:radio[name='rdoSyokuzaiSearchCode']:checked").val())){       
        case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>:
            frmOpenTMFK20.hidSyokuzaiSearchCdFrom.value = $("#txtTMF310LayerSyokuzaiSearchCode_From").val() 
            frmOpenTMFK20.hidSyokuzaiSearchCdTo.value = $("#txtTMF310LayerSyokuzaiSearchCode_From").val() 
            break;
        case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_RANGE%>:
            frmOpenTMFK20.hidSyokuzaiSearchCdFrom.value = $("#txtTMF310LayerSyokuzaiSearchCode_From").val() 
            frmOpenTMFK20.hidSyokuzaiSearchCdTo.value = $("#txtTMF310LayerSyokuzaiSearchCode_To").val()
            break;
        default:
            frmOpenTMFK20.hidSyokuzaiSearchCdFrom.value = "" 
            frmOpenTMFK20.hidSyokuzaiSearchCdTo.value = ""
            break;
    }
    frmOpenTMFK20.hidShiireCd.value = $("#idTMF310LayerShiiresakiSelectorSecond").val()
    frmOpenTMFK20.hidDaibunruiCd.value =  Number($("#idTMF310LayerSyokuzaiSearchDaiBunruiSelector").val().slice(-4))
    frmOpenTMFK20.hidChubunruiCd.value = Number($("#idTMF310LayerSyokuzaiSearchChuBunruiSelector").val().slice(-4))
    //食材名称検索部
    var xSyokuzaiSearchName
    xSyokuzaiSearchName = $("#txtTMF310LayerSyokuzaiSearchName").val().replace("　"," ").split(" ")
    switch(Number($("input[name='rdoSyokuzaiSearchName']:checked").val())){
        case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_AND%>:
            frmOpenTMFK20.hidSyokuzaiSearchNm.value =  xSyokuzaiSearchName[0]
            break;
        case <%=P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_OR%>:
            frmOpenTMFK20.hidSyokuzaiSearchNm.value =  xSyokuzaiSearchName[0]
            break;
        default:
            frmOpenTMFK20.hidSyokuzaiSearchNm.value = ""
            break;
    }
    frmOpenTMFK20.hidSearchExecuteFlg.value = 1; 
    frmOpenTMFK20.hidStartMode.value = 2; 

    frmOpenTMFK20.submit();
}


<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePrevPage2
'*	機能概要    : 先頭のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchMovePrevPage2(){
	var xRcdNumber = $("#hidTMF310LayerSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidTMF310LayerSyokuzaiSearchSelPage").val() -0;
	$("#hidTMF310LayerSyokuzaiSearchSelPage").val(0);
	asTMF310LayerjSyokuzaiSearchSearch(0, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePrevPage
'*	機能概要    : 前のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchMovePrevPage(){
	var xRcdNumber = $("#hidTMF310LayerSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidTMF310LayerSyokuzaiSearchSelPage").val() -0;
	$("#hidTMF310LayerSyokuzaiSearchSelPage").val((xSelPage - 1));
	asTMF310LayerjSyokuzaiSearchSearch(2, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMoveNextPage
'*	機能概要    : 次のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchMoveNextPage(){
	var xRcdNumber = $("#hidTMF310LayerSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidTMF310LayerSyokuzaiSearchSelPage").val() -0;
	$("#hidTMF310LayerSyokuzaiSearchSelPage").val((xSelPage + 1));
	asTMF310LayerjSyokuzaiSearchSearch(1, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMoveNextPage2
'*	機能概要    : 最終のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchMoveNextPage2(){
	var xDispMaxCnt = $("#selTMF310LayerSyokuzaiSearchDispCount").val();
	asTMF310LayerjSyokuzaiSearchSearch(1, xDispMaxCnt * ($("#hidTMF310LayerSyokuzaiSearchPageMax").val() - 2) );
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePage
'*	機能概要    : 指定のページへ遷移
'*	引数        : vPhase : フェーズ
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchMovePage(vPhase) {

	var xDispMaxCnt = $("#selTMF310LayerSyokuzaiSearchDispCount").val();
	asTMF310LayerjSyokuzaiSearchSearch(1, xDispMaxCnt * (vPhase - 2) );
}
<%
'************************************************************************
'*	JS関数名    : asTMF310LayerjSyokuzaiSearchSearch
'*	機能概要    : ページ移行処理
'*	引数        : vHoukou 検索方向
'*	            : vRcdNumber レコードナンバー
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerjSyokuzaiSearchSearch(vHoukou, vRcdNumber) {
    $("#hidTMF310LayerSyokuzaiPageHoukou").val(vHoukou);
    $("#hidTMF310LayerSyokuzaiSearchRecNum").val(vRcdNumber);
	asTMF310LayerMeisaiSyokuzaiSearch(<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_KENSAKU%>);
}
<%
'************************************************************************
'*  JS関数名    : afSyokuzaiSearchLayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMsg : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'************************************************************************
%>
// サブレイヤーに指定メッセージを表示する
function afTMF310LayerSyokuzaiLayerShowMessage(vMsg) {
    $("#spanSyokuzaiSearchLayerMessage").html(vMsg);
    
    $("#idTMF310LayerSyokuzaiSearchLayerMessageBlock").show();
    $("#idTMF310LayerSyokuzaiSearchLayerButtonBlock").show();
    
}
<%
'************************************************************************
'*	JS関数名    : asSyokuzaiSearchReset
'*	機能概要    : 食材設定画面のリセット
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerSyokuzaiSearchReset(){
	frmSyokuzaiSearch.reset();
	
	var xValue;
	xValue = asTMF310LayerGetCookieWithDefault("rdoSyokuzaiCode", "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoSyokuzaiSearchCode]").val([xValue]);
	asTMF310LayerRdoChangeSearch(2);
	
	$("#idTMF310LayerSyokuzaiSearchDaiBunruiSelector").val(0);
	$("#idTMF310LayerSyokuzaiSearchDaiBunruiSelector").trigger("change");
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").width($(document).width())
                         .height($(document).height())
                         .show();
    $("#idTMF310LayerCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}
// -->
</script>
<%
End Sub
%>
