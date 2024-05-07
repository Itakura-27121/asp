<!-- syokuzai_pop_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: syokuzai_pop_js.asp
'*  機能概要	: ポップアップ表示
'*  備考		: ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_pop_js.asp』を使用しています★★★
'*      		: ★★★レシピ設定レイヤ以外での食材検索ではこのファイルが使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Sub asCreateJavascriptHtml_DefaultSyokuzai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_DefaultSyokuzai()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

%>
<script type="text/javascript">
<!--
history.forward();


	var xValue;

	//閉じるボタン押下
	$("#imgSubwinClose").live("click", function(){
		window.close();
	})
	
	// 食材コード・指定方法
	$("input[name=rdoSyokuzaiSearchCode]").click(function(){
		asRdoChangeSearch(2);
	})
	var xValue
	//食材検索ラジオボタン設定
	xValue = asGetCookieWithDefault("rdoSyokuzaiCode", "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoSyokuzaiSearchCode]").val([xValue]);
	xValue = asGetCookieWithDefault("selKensu", "<% = P_CON_MAX_COUNT_DEFAULT %>");
	$("input[name=selSyokuzaiSearchDispCount]").val([xValue]);
	asRdoChangeSearch(2);
	
// -->
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Call asCreateJavascriptSyokuzaiSearchHtml_Meisai()
	End If
	
End Sub

Sub asCreateJavascriptSyokuzaiSearchHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptSyokuzaiSearchHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	'--------------------------------------------------
	'大分類セレクトボックスを利用（Value：企業CD8桁+大分類CD4桁）
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idSyokuzaiSearchDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用（Value：大分類CD4桁+中分類CD4桁）
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idSyokuzaiSearchChuBunruiSelector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用（Value：仕入先CD）
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelectorSecond", apblnConst_DebugMode)


%>

<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asMeisaiSyokuzaiSearchInitial
'*	機能概要    : 初期食材検索(ajax)
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asMeisaiSyokuzaiSearchInitial(xPhase) {
	
	$("#hidSyokuzaiPageHoukou").val(0);
	$("#hidSyokuzaiSearchRecNum").val(0);
	asMeisaiSyokuzaiSearch(xPhase)
}
<%
'************************************************************************
'*	JS関数名    : asMeisaiSyokuzaiSearch
'*	機能概要    : 食材検索(ajax)
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asMeisaiSyokuzaiSearch(xPhase) {

	//ウィンドウフェーズ (0:ポップアップ 1:レイヤ)
	var xParentFlg = $("#hidWindowKbn").val() -0;

	// 明細Divを非表示化
	$("#search_syokuzai_detail").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xNewOldKbn
	var xFirstSecondKbn
	var xNewOldDisp
	var xParamNm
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

	if(xParentFlg == 0){
		//ポップアップウィンドウ
		xNewOldKbn = $("#hidNewOldKbn").val()
		xFirstSecondKbn = $("#hidFirstSecondKbn").val()
		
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
		var xKaisu = (window.opener.$("#hid" + xParamNm + "RecipeAddKaisu").val() -0)
		var xSelZumiSyokuzaiCdComma = "";
		
		for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
			if(xIdx == 0){
				xSelZumiSyokuzaiCdComma = window.opener.$("#hid" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val();
			}else{
				xSelZumiSyokuzaiCdComma = xSelZumiSyokuzaiCdComma + "," + window.opener.$("#hid" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val();
			}
		}
		

		xSelGyotaiCd = window.opener.$("#hidSelGyotaiCd" ).val();
		xSelTenpoCd = window.opener.$("#hidSelTenpoCd" ).val();
		//xFirstSecondKbn = window.opener.$("#hidFirstSecondKbn" ).val();
		xMenuSiyoFlg = window.opener.$("#hidMenuSiyoFlg" ).val();
		xTaisyobi = window.opener.$("#hidTaisyobi" ).val();
		xMenuPhase = window.opener.$("#hidMenuPhase" ).val();
		xHanseihinRecipeTani = window.opener.$("#hidHanseihinRecipeTani" ).val();
		xMenuCd = window.opener.$("#hidSelMenuCd" ).val();
		xGyotaiTenpoTransitionFlg = window.opener.$("#hidGyotaiTenpoTransitionFlg" ).val();
	}else{
		//レイヤー
		xNewOldKbn = "";
		xFirstSecondKbn = "";
		xNewOldDisp = "";
		xParamNm = "";
		
		xSelGyotaiCd 	= $("#hidSelGyotaiCd" ).val();
		xSelTenpoCd 	= $("#hidSelTenpoCd" ).val();
		xSelGyotaiList 	= $("#hidSelGyotaiList" ).val();
		xSelTenpoList 	= $("#hidSelTenpoList" ).val();
		xFirstSecondKbn = "";
		xMenuSiyoFlg 	= $("#hidMenuSiyoFlg" ).val();
		xTaisyobi 		= $("#hidSyokuzaiSearchTaisyobi" ).val();
		xMenuPhase = $("#hidMenuPhase" ).val();
		xHanseihinRecipeTani = $("#hidHanseihinRecipeTani" ).val();
		xMenuCd = "";
		xGyotaiTenpoTransitionFlg = $("#hidGyotaiTenpoTransitionFlg" ).val();
	}
	

	var xPageHoukou = $("#hidSyokuzaiPageHoukou").val();
	var xRecNum = $("#hidSyokuzaiSearchRecNum").val();
	var xSyokuzaiMeisai_Page = $("#selSyokuzaiMeisai_Page" ).val();
	var xSelPage = $("#hidSyokuzaiSearchSelPage").val();
	
	if($("#hidSyokuzaiPageHoukou").val() === undefined){
		xPageHoukou = "";
	}else{
		xPageHoukou = $("#hidSyokuzaiPageHoukou").val();
	}
	if($("#hidSyokuzaiSearchRecNum").val() === undefined){
		xRecNum = "";
	}else{
		xRecNum = $("#hidSyokuzaiSearchRecNum").val();
	}
	if($("#selSyokuzaiMeisai_Page").val() === undefined){
		xSyokuzaiMeisai_Page = "";
	}else{
		xSyokuzaiMeisai_Page = $("#selSyokuzaiMeisai_Page").val();
	}
	if($("#hidSyokuzaiSearchSelPage").val() === undefined){
		xSelPage = "";
	}else{
		xSelPage = $("#hidSyokuzaiSearchSelPage").val();
	}
	
	//レイヤ用
	if($("#hidMeisaiPhaseSyokuzaiChange").val() === undefined){
		xMeisaiPhase = "";
	}else{
		xMeisaiPhase = $("#hidMeisaiPhaseSyokuzaiChange").val();
	}
	
	
	var xShiireCd 						= $("#idShiiresakiSelectorSecond").val();
	var xDaibunruiCd 					= $("#idSyokuzaiSearchDaiBunruiSelector").val();
	var xChubunruiCd 					= $("#idSyokuzaiSearchChuBunruiSelector").val();
	var xSyokuzaiSearchNm 				= $("#txtSyokuzaiSearchName").val();
	var xRdoSyokuzaiSearchNameSearchKbn = $("input[name='rdoSyokuzaiSearchName']:checked").val() -0;
	var xRdoSyokuzaiHandling			= $("input[name='rdoSyokuzaiHandling']:checked").val() -0;
	var xSyokuzaiSearchCdFrom
	var xSyokuzaiSearchCdTo
	var xSyokuzaiSearchCdSearchKbn
	var xSyokuzaiSearchCdMulti = "";
	//食材ｺｰﾄﾞ検索部
	xSyokuzaiSearchCdSearchKbn = $("input:radio[name='rdoSyokuzaiSearchCode']:checked").val() -0;
	
	switch(xSyokuzaiSearchCdSearchKbn){
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
			xSyokuzaiSearchCdFrom = $("#txtSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var i;
			var xTemp = $("#txtSyokuzaiSearchCode").val()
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
			$("#hidSyokuzaiSearchCodeMulti").val( xTempArray.join(",") );
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidSyokuzaiSearchCodeMulti").val()=="") {
				//$("#rdoMenuCode").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#txtSyokuzaiSearchCode_From").val("");
				$("#txtSyokuzaiSearchCodeTo").val("");
			}
			xSyokuzaiSearchCdFrom = "";
			xSyokuzaiSearchCdTo = "";
			xSyokuzaiSearchCdMulti = $("#hidSyokuzaiSearchCodeMulti").val();
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			xSyokuzaiSearchCdFrom = $("#txtSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			xSyokuzaiSearchCdFrom = $("#txtSyokuzaiSearchCode_From").val();
			xSyokuzaiSearchCdTo = $("#txtSyokuzaiSearchCode_To").val();
			break;
		
	}
	
	
	
	csSetCookie("rdoSyokuzaiCode", $("input[name=rdoSyokuzaiSearchCode]:checked").val());
	
	$("#idSyokuzaiSearchLayerMessageBlock").hide();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap =
			{ hidPhase    						: xPhase
		    , hidLogName						: "<%=apstrLogName%>"
		  	, hidHyojiKbn 						: $("#hidHyojiKbn").val()
		  	, hidWindowKbn						: xParentFlg
		  	, hidMeisaiPhase					: $("#hidMeisaiPhase" ).val()
		  	, hidNewOldKbn						: xNewOldDisp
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
		    , selSyokuzaiSearchDispCount		: $("#selSyokuzaiSearchDispCount").val()
		    , hidSyokuzaiSearchShiireCd			: xShiireCd
		    , hidSyokuzaiSearchDaibunruiCd		: xDaibunruiCd
		    , hidSyokuzaiSearchChubunruiCd		: xChubunruiCd
		    , hidSyokuzaiSearchCdFrom			: xSyokuzaiSearchCdFrom
		    , hidSyokuzaiSearchCdTo				: xSyokuzaiSearchCdTo
		    , hidSyokuzaiSearchCdMulti			: xSyokuzaiSearchCdMulti
		    , hidSyokuzaiSearchCdSearchKbn		: xSyokuzaiSearchCdSearchKbn
		    , hidSyokuzaiSearchNm				: afAjaxSearch_EscapeSJIS(xSyokuzaiSearchNm)
		    , hidSyokuzaiSearchNameSearchKbn	: xRdoSyokuzaiSearchNameSearchKbn
			, hidSyokuzaiHandling				: xRdoSyokuzaiHandling
			, hidMenuPhase 						: xMenuPhase
		  	, hidHanseihinRecipeTani 			: xHanseihinRecipeTani
		  	, hidSelMenuCd 						: xMenuCd
		  	, hidStrSyoriTime 					: $("#hidStrSyoriTime").val()
		    , hidGyotaiTenpoTransitionFlg		: xGyotaiTenpoTransitionFlg
		    , hidZeiHyojiKbn		            : $("#hidZeiHyojiKbn").val()
			}
	
	//asDebugShowMap(xDataMap);
	$("#search_syokuzai_detail").load
		(  "../tmf310/syokuzai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSyokuzaiSearch_CallBack(text, status);}
		);
		
}
function asMeisaiSyokuzaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afSyokuzaiLayerShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				afSyokuzaiLayerShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				$("#search_syokuzai_detail").show();
				break;
		}
	} else {
		// ajaxエラー
		afSyokuzaiLayerShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#search_syokuzai_detail").html(text);
		$("#search_syokuzai_detail").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePrevPage2
'*	機能概要    : 先頭のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchMovePrevPage2(){
	var xRcdNumber = $("#hidSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidSyokuzaiSearchSelPage").val() -0;
	$("#hidSyokuzaiSearchSelPage").val(0);
	asjSyokuzaiSearchSearch(0, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePrevPage
'*	機能概要    : 前のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchMovePrevPage(){
	var xRcdNumber = $("#hidSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidSyokuzaiSearchSelPage").val() -0;
	$("#hidSyokuzaiSearchSelPage").val((xSelPage - 1));
	asjSyokuzaiSearchSearch(2, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMoveNextPage
'*	機能概要    : 次のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchMoveNextPage(){
	var xRcdNumber = $("#hidSyokuzaiSearchRecNum").val();
	var xSelPage = $("#hidSyokuzaiSearchSelPage").val() -0;
	$("#hidSyokuzaiSearchSelPage").val((xSelPage + 1));
	asjSyokuzaiSearchSearch(1, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMoveNextPage2
'*	機能概要    : 最終のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchMoveNextPage2(){
	var xDispMaxCnt = $("#selSyokuzaiSearchDispCount").val();
	asjSyokuzaiSearchSearch(1, xDispMaxCnt * ($("#hidSyokuzaiSearchPageMax").val() - 2) );
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchMovePage
'*	機能概要    : 指定のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchMovePage(xPage) {

	var xDispMaxCnt = $("#selSyokuzaiSearchDispCount").val();
	asjSyokuzaiSearchSearch(1, xDispMaxCnt * (xPage - 2) );
}
<%
'************************************************************************
'*	JS関数名    : asjSyokuzaiSearchSearch
'*	機能概要    : ページ移行処理
'*	引数        : xHoukou 検索方向 xRcdNumber レコードナンバー
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSyokuzaiSearchSearch(xHoukou, xRcdNumber) {
	$("#hidSyokuzaiPageHoukou").val(xHoukou);
	$("#hidSyokuzaiSearchRecNum").val(xRcdNumber);
	asMeisaiSyokuzaiSearch(<%=P_CON_SYOKUZAI_POP_MODE_KENSAKU%>);
}
<%
'************************************************************************
'*  JS関数名    : afSyokuzaiSearchLayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
// サブレイヤーに指定メッセージを表示する
function afSyokuzaiLayerShowMessage(xMsg) {
	$("#spanSyokuzaiSearchLayerMessage").html(xMsg);
	$("#idSyokuzaiSearchLayerMessageBlock").show();
}
<%
'************************************************************************
'*	JS関数名    : asSyokuzaiSearchReset
'*	機能概要    : 食材設定画面のリセット
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSyokuzaiSearchReset(){
	frmSyokuzaiSearch.reset();
	
	var xValue;
	xValue = asGetCookieWithDefault("rdoSyokuzaiCode", "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoSyokuzaiSearchCode]").val([xValue]);
	asRdoChangeSearch(2);
	
	$("#idSyokuzaiSearchDaiBunruiSelector").val(0);
	$("#idSyokuzaiSearchDaiBunruiSelector").trigger("change");
}
// -->
</script>
<%
End Sub
%>
