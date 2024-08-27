<!-- recipe_ajax_search_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_AjaxRecipe()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_AjaxRecipe() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : ★★★「Rev 17.1.11」よりレシピマスタでは『tmf310RecipeLayer_ajax_js.asp』を使用していますが★★★
'*              : ★★★このﾌｧｲﾙは半製品生産入力(tgf410)で使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 14.10.17 共通ﾚｼﾋﾟを複写する場合、削除済み食材は省く by 西野
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
<script type="text/javascript">
<!--
$(function(){
	//レシピ更新
	$("#imgRecipeSyokuzaiKoshin").live("click", function(){
		asRecipeSyokuzaiKoshin();
	})
	//共通レシピ全削除ボタン押下時処理
	$("#imgCommonRecipeSyokuzaiAllDelete").live("click", function(){
		if(confirm("共通レシピ情報の全食材を削除しますがよろしいですか？")){
			asRecipeSyokuzaiAllDelete(<%=P_CON_RECIPE_COMMON%>);
		}
	})
	//新レシピ全削除ボタン押下時処理
	$("#imgNewRecipeSyokuzaiAllDelete").live("click", function(){
		if(confirm("新レシピ情報の全食材を削除しますがよろしいですか？")){
			asRecipeSyokuzaiAllDelete(<%=P_CON_RECIPE_NEW%>);
		}
	})
	//共通レシピを複写押下処理
	$("#divCommonRecipeCopy").live("click", function(){
		if(confirm("現在入力中の新レシピ情報がクリアされますが、よろしいですか？")){
			asCommonRecipeCopy();
		}
	})
	//閉じる前にアラート
	<%' cfClosePopupに割り込み %>
	var funcOriginal = cfClosePopup;
	cfClosePopup = function() {
		if ($("#hidInputMeisaiModify").val() != undefined){
			if ($("#hidInputMeisaiModify").val() == "true") {
				if (!confirm("編集内容は破棄されますがよろしいですか？")) {
					return false;
				}
				$("#hidInputMeisaiModify").val("false");
			}
		}
		funcOriginal();
	}
	
})


var subWin;
<%
'************************************************************************
'*	JS関数名    : asWindowClose
'*	機能概要    : 食材検索ウィンドウ閉じる
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
<%
'************************************************************************
'*	JS関数名    : cfPreClosePopup
'*	機能概要    : レイヤ閉じる時処理（レシピ設定画面用）
'*	引数        : 無し
'*	備考        : サブウィンドウを閉じるため共通のcfPreClosePopupを上書きしている(元々この関数は上書き用)
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function cfPreClosePopup()
{
	if (document.getElementById('divRecipeSetteiFrame').style.display == 'none'){
		asWindowClose();
	}
}

<%
'************************************************************************
'*	JS関数名    : asRecipeDispChangeSetteiTani
'*	機能概要    : レシピ設定画面 設定単位変更時
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function asRecipeDispChangeSetteiTani() {
	//設定単位に因る First画面 Second画面の表示入替
	if (document.getElementById("divCommonSecondRecipe").style.display == "none") {
		$("#divCommonFirstRecipe").css("display", "none");
		$("#divCommonSecondRecipe").css("display", "block");
		$("#divNewFirstRecipe").css("display", "none");
		$("#divNewSecondRecipe").css("display", "block");
		$("#hidActiveFirstSecondKbn").val(2);		
	}else{
		$("#divCommonFirstRecipe").css("display", "block");
		$("#divCommonSecondRecipe").css("display", "none");
		$("#divNewFirstRecipe").css("display", "block");
		$("#divNewSecondRecipe").css("display", "none");
		$("#hidActiveFirstSecondKbn").val(1);		
	}
	//参照設定
	if($("#hidMenuSiyoFlg").val()==<%=P_CON_GYOTAIMENU%>){
	//業態メニュー
		if($("#hidActiveRecipeTani").val()==<%=P_CON_RECIPEKBN_GYOTAI%>){
		//業態/店舗設定の場合
			$("#hidActiveRecipeTani").val(<%=P_CON_RECIPEKBN_GYOTAITENPO%>);
			if($("#hidDefRecipeTani").val() == <%=P_CON_RECIPEKBN_GYOTAI%>){
				$("#divChkMenuGenkaKoshinFlg").css("display", "none");
			}
		}else{
		//業態設定の場合
			$("#hidActiveRecipeTani").val(<%=P_CON_RECIPEKBN_GYOTAI%>);
			if($("#hidDefRecipeTani").val() == <%=P_CON_RECIPEKBN_GYOTAI%>){
				$("#divChkMenuGenkaKoshinFlg").css("display", "block");
			}
		}
	}else{
	//店舗メニュー
		if($("#hidActiveRecipeTani").val()==<%=P_CON_RECIPEKBN_TENPO%>){
		//店舗設定の場合
			$("#hidActiveRecipeTani").val(<%=P_CON_RECIPEKBN_GYOTAITENPO%>);
			$(".referenceClass").addClass("nodisp");
		}else{
		//業態/店舗設定の場合
			$("#hidActiveRecipeTani").val(<%=P_CON_RECIPEKBN_TENPO%>);
			$(".referenceClass").removeClass("nodisp");
		}
	}
}

<%
'************************************************************************
'*	JS関数名    : asOpenSyokuzaiSubWin
'*	機能概要    : 食材検索ウィンドウ起動
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
//企業食材検索ｳｨﾝﾄﾞｳオープン
function asOpenSyokuzaiSubWin(xNewOldKbn,xActiveFirstSecondKbn){
	asWindowClose();
	
	var url	
	url = 'syokuzai_pop_vbs.asp'
	url = url + '?hidPhase=1';
	url = url + '&hidLogName=<%=apstrLogName%>';
	url = url + '&hidHyojiKbn=<%=P_CON_SYOKUZAI_POP_HYOJIKBN_RECIPE%>';
	url = url + '&hidSelGyotaiCd= ' + $("#hidSelGyotaiCd").val()
	url = url + '&hidSelTenpoCd= ' + $("#hidSelTenpoCd").val()
	url = url + '&hidNewOldKbn=' + xNewOldKbn;
	url = url + '&hidFirstSecondKbn=' + xActiveFirstSecondKbn
	url = url + '&hidMenuSiyoFlg=' + $("#hidMenuSiyoFlg").val()
	url = url + '&hidTaisyobi=' + $("#hidTaisyobi").val()
	url = url + '&selKensu=' + $("#selMenuMeisai_DisplayCount").val();

	var option

	option = 'width=830,height=650,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	subWin.focus();
}
<%
'************************************************************************
'*	JS関数名    : asDelSyokuzai
'*	機能概要    : レシピ食材表示を削除
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asDelSyokuzai(xIdx,xNewOldKbn,xFirstSecondKbn){

	var xNewOldDisp
	var xParamNm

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
	$("#div" + xParamNm + "RecipeData" + xIdx).hide();
	$("#div" + xParamNm + "RecipeData" + xIdx).html("");
	$("#hid" + xParamNm + "RecipeDelFlg" + xIdx).val(1);
	
	$('#hidInputMeisaiModify').val('true');
	
	asMathTotalKingaku(xNewOldKbn,xFirstSecondKbn);
}

<%
'************************************************************************
'*	JS関数名    : asRecipeSyokuzaiAllDelete
'*	機能概要    : レシピ食材表示を全削除
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asRecipeSyokuzaiAllDelete(xNewOldKbn){
	var xFirstSecondKbn
	var xNewOldDisp
	var xParamNm

	if(xNewOldKbn == 0 ){
		xNewOldDisp = "Common";
	}else{
		xNewOldDisp = "New";
	}


	if($("#hidDefRecipeTani").val()==$("#hidActiveRecipeTani").val()){
		xFirstSecondKbn=1;
		xParamNm = xNewOldDisp + "First";
	}else{
		xFirstSecondKbn=2;
		xParamNm = xNewOldDisp + "Second";
	}
	var xSu
	var xIdx
	xSu = $("#hid" + xParamNm + "RecipeAddKaisu").val();
	
	for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
		$("#div" + xParamNm + "RecipeData" + xIdx).hide();
		$("#div" + xParamNm + "RecipeData" + xIdx).html("");
		$("#hid" + xParamNm + "RecipeDelFlg" + xIdx).val(1);
	}
	
	$('#hidInputMeisaiModify').val('true');
	
	asMathTotalKingaku(xNewOldKbn,xFirstSecondKbn);
}

<%
'************************************************************************
'*	JS関数名    : asRecipeSyokuzaiKoshin
'*	機能概要    : レシピ設定更新処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asRecipeSyokuzaiKoshin() {
	//サブウィンドウ閉じる
    asWindowClose();
    
	var xIdx
	var xSu
	var xSyokuzaiCdComma = "";
	var xSuryoComma = "";
	var xHattyuCtrlKbnComma = "";
	var xDelFlgComma = "";
	var xTempDelFlg = 0;
	
	var xCommonSyokuzaiCdComma = "";
	var xCommonSuryoComma = "";
	var xCommonHattyuCtrlKbnComma = "";
	var xCommonDelFlgComma = "";
	var xNewSyokuzaiCdComma = "";
	var xNewSuryoComma = "";
	var xNewHattyuCtrlKbnComma = "";
	var xNewDelFlgComma = "";
	var xNewOldDisp
	var xNewOldKbn
	var xParamNm
	var xCommonRecipeTorokuryo = "";
	var xNewRecipeTorokuryo = "";

	var xActiveRecipeTani = "";
	var xMenuSiyoFlg = "";
	var xSelGyotaiCd = 0;
	var xSelTenpoCd =0;
	
	var xCommonSyokuzaiDataSonzaiFlg = 0;	//共通レシピ登録データ有無フラグ
	var xNewSyokuzaiDataSonzaiFlg = 0;		//新レシピ登録データ有無フラグ
	
	<%'半製品時%>
	var xHanseihinRecipeTani = 0;
	
	
	if ($("#hidActiveRecipeTani").val() != undefined){
		xActiveRecipeTani = $("#hidActiveRecipeTani").val();
	}
	if ($("#hidMenuSiyoFlg").val() != undefined){
		xMenuSiyoFlg = $("#hidMenuSiyoFlg").val();
	}
	if ($("#hidSelGyotaiCd").val() != undefined){
		xSelGyotaiCd = $("#hidSelGyotaiCd").val();
	}
	if ($("#hidSelTenpoCd").val() != undefined){
		xSelTenpoCd = $("#hidSelTenpoCd").val();
	}
	
	for(xNewOldKbn = 0;xNewOldKbn <=2;xNewOldKbn = xNewOldKbn +2){
		
		xSyokuzaiCdComma = "";
		xSuryoComma = "";
		xHattyuCtrlKbnComma = "";
		xDelFlgComma = "";
		
		if(xNewOldKbn == 0 ){
			xNewOldDisp = "Common";
		}else{
			xNewOldDisp = "New";
		}
		
		if($("#hidDefRecipeTani").val()==$("#hidActiveRecipeTani").val()){
			xParamNm = xNewOldDisp + "First";
		}else{
			xParamNm = xNewOldDisp + "Second";
		}
		
		xSu = $("#hid" + xParamNm + "RecipeAddKaisu").val();
		
		
		for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
			if($("#txt" + xParamNm + "RecipeSuryo" + xIdx).val() - 0 == 0){
			//数量が0のものは削除とみなす
				xTempDelFlg = 1
			}else{
				xTempDelFlg = $("#hid" + xParamNm + "RecipeDelFlg" + xIdx).val();
			}
			if(xTempDelFlg == undefined){
			//共通ﾚｼﾋﾟで削除したものを複写した時用
				xTempDelFlg = 1;
			}
			if(xSyokuzaiCdComma ==''){
				xSyokuzaiCdComma = $("#hid" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()
				xSuryoComma = $("#txt" + xParamNm + "RecipeSuryo" + xIdx).val()
				xHattyuCtrlKbnComma = $("#chk" + xParamNm + "RecipeHattyuCtrl" + xIdx).attr("checked")
				xDelFlgComma = xTempDelFlg				
			}else{
				xSyokuzaiCdComma = xSyokuzaiCdComma + "," + $("#hid" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()
				xSuryoComma = xSuryoComma + "," + $("#txt" + xParamNm + "RecipeSuryo" + xIdx).val()
				xHattyuCtrlKbnComma = xHattyuCtrlKbnComma + "," + $("#chk" + xParamNm + "RecipeHattyuCtrl" + xIdx).attr("checked")
				xDelFlgComma = xDelFlgComma + "," + xTempDelFlg
			}
			

			if(xTempDelFlg == 0){
				//使用数量チェック
				//削除ﾌﾗｸﾞが立っていないもののみ
				if (afNumCheck(document.frmRecipeSettei.elements["txt" + xParamNm + "RecipeSuryo" + xIdx], 6, 3)==false){return false;}
				
				//登録データ存在フラグ
				if(xNewOldKbn == 0 ){
					xCommonSyokuzaiDataSonzaiFlg = 1;
				}else{
					xNewSyokuzaiDataSonzaiFlg = 1;
				}
			}
		}
		
		if(xNewOldKbn == 0 ){
			xCommonSyokuzaiCdComma = xSyokuzaiCdComma
			xCommonSuryoComma = xSuryoComma
			xCommonHattyuCtrlKbnComma = xHattyuCtrlKbnComma
			xCommonDelFlgComma = xDelFlgComma
			xCommonRecipeTorokuryo = $("#hidCommonRecipeTorokuryo").val()
		}else{
			xNewSyokuzaiCdComma = xSyokuzaiCdComma
			xNewSuryoComma = xSuryoComma
			xNewHattyuCtrlKbnComma = xHattyuCtrlKbnComma
			xNewDelFlgComma = xDelFlgComma
			xNewRecipeTorokuryo = $("#hidNewRecipeTorokuryo").val()
		}
		<%If apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN Then%>
		<%'ﾚｼﾋﾟ登録量チェック%>
			if (afNumCheck(document.frmRecipeSettei.elements["hid" + xNewOldDisp + "RecipeTorokuryo"], 6, 3)==false){return false;}
			if (document.frmRecipeSettei.elements["hid" + xNewOldDisp + "RecipeTorokuryo"].value == 0){
				alert("レシピ登録量に\n0 は登録できません。");
				document.frmRecipeSettei.elements["hid" + xNewOldDisp + "RecipeTorokuryo"].focus()
				return false;
			}
		<%end if%>
	}
	//共通レシピ設定なし、新レシピ設定ありの場合NG
	if((xCommonSyokuzaiDataSonzaiFlg == 0) && (xNewSyokuzaiDataSonzaiFlg == 1)){
		alert("共通レシピを設定してください。");
		return false;
	}
	if(xNewSyokuzaiDataSonzaiFlg == 1) {
		//新開始日チェック
		if(afChkNewKaisibi() == false){return false;};
	}
	if(!confirm("更新してもよろしいですか？")){
		return false;
	}
	
	//レシピ更新後、明細ワーク更新対象のメニューCDセット
	$("#hidWkUpdMenuCd").val($("#hidSelMenuCd").val());
	
	//業態ﾒﾆｭｰかつ業態/店舗のレシピ設定単位の場合、原価更新を行うかどうかのフラグをチェックなしとする
	var xChkMenuGenkaKoshinFlg	
	if($("#hidMenuPhase").val() == <%=P_CON_GYOTAIMENU%> && xActiveRecipeTani == <%=P_CON_RECIPEKBN_GYOTAITENPO%> && $("#hidDefRecipeTani").val() == <%=P_CON_RECIPEKBN_GYOTAI%>){
		xChkMenuGenkaKoshinFlg = "false";
	}else{
		xChkMenuGenkaKoshinFlg = $("#chkMenuGenkaKoshinFlg").attr("checked");
	}
	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMenuRecipeMeisai").load
		(  "../tmf310/recipe_ajax_search.asp"
		 ,{  hidPhase							: <%=P_CON_SHORI_MODE_RECIPE_UPDATE%>
		    , hidLogName						: "<%=apstrLogName%>"
		    , hidStrSyoriTime					: $("#hidStrSyoriTime").val()
			, hidSelGyotaiCd					: xSelGyotaiCd
		    , hidSelTenpoCd						: xSelTenpoCd
		    , hidMenuPhase						: $("#hidMenuPhase").val()
		    , hidSelMenuCd						: $("#hidSelMenuCd").val()
		    , hidActiveRecipeTani				: xActiveRecipeTani
		    , hidMenuSiyoFlg					: xMenuSiyoFlg
		    , hidCommonRecipeSyokuzaiCdComma 	: xCommonSyokuzaiCdComma
		    , hidCommonRecipeSuryoComma 		: xCommonSuryoComma
		    , hidCommonRecipeHattyuCtrlKbnComma : xCommonHattyuCtrlKbnComma
		    , hidCommonRecipeDelFlgComma 		: xCommonDelFlgComma
		    , hidNewRecipeSyokuzaiCdComma 		: xNewSyokuzaiCdComma
		    , hidNewRecipeSuryoComma 			: xNewSuryoComma
		    , hidNewRecipeHattyuCtrlKbnComma 	: xNewHattyuCtrlKbnComma
		    , hidNewRecipeDelFlgComma 			: xNewDelFlgComma
		    , selNewStartYear					: $("#selNewStartYear").val()		    
		    , selNewStartMonth					: $("#selNewStartMonth").val()		    
		    , selNewStartDay					: $("#selNewStartDay").val()
    		, hidHanseihinRecipeTani			: $("#hidHanseihinRecipeTani").val()
		    , hidCommonRecipeTorokuryo 			: xCommonRecipeTorokuryo
		    , hidNewRecipeTorokuryo 			: xNewRecipeTorokuryo
		    , chkMenuGenkaKoshinFlg 			: xChkMenuGenkaKoshinFlg
		    , hidGyotaiTenpoTransitionFlg 		: $("#hidGyotaiTenpoTransitionFlg").val()
           }
         , function(text, status) {asRecipeSyokuzaiKoshin_CallBack(text, status);}
        );
}
function asRecipeSyokuzaiKoshin_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				asRecipeSetteiLayer_ShowMessage("<%= MSG_ERR001%>");
				break;
			case 'err_dll':	// 原価更新dll でエラー
				asRecipeSetteiLayer_ShowMessage("処理がタイムアウトになりました。<br><br>レシピデータは登録されましたが、メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				asRecipeSetteiLayer_ShowMessage("<%= MSG_INF003%>");
				
				<%'明細部ﾘﾛｰﾄﾞ処理%>
				var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
				var xPage = $("#selMenuMeisai_Page").val();
				$("#hidPageHoukou").val(1);
				$("#hidRecNum").val(xDispMaxCnt * (xPage - 2));
				
				//WK更新フラグ
				$("#hidWkUpdAfterUpdFlg").val(1);
				
				<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
					//asMeisaiSearchAjax(<%=P_CON_SHORI_MODE_MEISAI_TANITU%>,1);
					afMeisaiProcess(<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
					
				<%else%>
					afMeisaiHanseihinProcess(<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
				<%end if%>
				break;
		}
	} else {
		// ajaxエラー
		asRecipeSetteiLayer_ShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(2);

	
	
}
<%
'************************************************************************
'*	JS関数名    : asTanituSearchSyokuzai
'*	機能概要    : 単一食材検索 レシピ設定画面(ajax)
'*	引数        : xNewOldKbn,xFirstSecondKbn,xSyokuzaiCd
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asTanituSearchSyokuzai(xNewOldKbn,xFirstSecondKbn){
	var xSyokuzaiCd
	var xNewOldDisp
	var xParamNm
	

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
	
		
	xSyokuzaiCd = $("#hid" + xParamNm + "SearchSyokuzaiCd").val();
	
	//半製品の場合は、自半製品をレシピ設定できないようにする
	<%if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then%>
		if($("#hidSelMenuCd" ).val() == xSyokuzaiCd){
			alert("レシピ設定を行う半製品を\n食材としてレシピに設定することはできません。");
			$("#hidEditSearchSyokuzaiCtrlFlg").val(0);
			return false;
		}
	<%end if%>
	
	$("#hidHyojiKbn" ).val(<%=P_CON_SYOKUZAI_POP_HYOJIKBN_RECIPE%>);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	var xDataMap =
			{ hidPhase    					: <%=P_CON_SYOKUZAI_POP_MODE_TANITU_SEARCH%>
		    , hidLogName					: "<%=apstrLogName%>"
		  	, hidHyojiKbn 					: <%=P_CON_SYOKUZAI_POP_HYOJIKBN_RECIPE%>
		  	, hidSelGyotaiCd 				: $("#hidSelGyotaiCd" ).val()
		  	, hidSelTenpoCd 				: $("#hidSelTenpoCd" ).val()
		  	, hidNewOldKbn 					: xNewOldKbn
		  	, hidFirstSecondKbn 			: xFirstSecondKbn
		  	, hidMenuSiyoFlg 				: $("#hidMenuSiyoFlg" ).val()
		  	, hidTaisyobi 					: $("#hidTaisyobi" ).val()
			, hidEditSyokuzaiCd 			: xSyokuzaiCd
			, hidMenuPhase 					: $("#hidMenuPhase" ).val()
		  	, hidHanseihinRecipeTani 		: $("#hidHanseihinRecipeTani" ).val()
		    , hidGyotaiTenpoTransitionFlg 	: $("#hidGyotaiTenpoTransitionFlg").val()
			}
	
	//asDebugShowMap(xDataMap);
	$("#divTanituSyokuzaiSearch").load
		(  "../tmf310/syokuzai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asTanituSearchSyokuzai_CallBack(text, status);}
		);
	
}

function asTanituSearchSyokuzai_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				
				asRecipeSetteiLayer_ShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				alert("入力した食材は存在しません。");
				break;
			default:	// 正常終了
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTanituSyokuzaiSearch").html(text);
		$("#divTanituSyokuzaiSearch").show();
		<%End If%>
	}
	$("#hidEditSearchSyokuzaiCtrlFlg").val(0);
		
}

<%
'************************************************************************
'*	JS関数名    : asCommonRecipeCopy
'*	機能概要    : 共通レシピをコピーして新レシピに反映
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*          　　: Rev 14.10.17 共通ﾚｼﾋﾟを複写する場合、削除済み食材は省く by 西野
'************************************************************************
%>
function asCommonRecipeCopy(){

	var xFirstSecondKbn = $("#hidActiveFirstSecondKbn").val()
	var xFirstSecondNm
	
	if(xFirstSecondKbn == 1){
		xFirstSecondNm = "First";
	}else{
		xFirstSecondNm = "Second";
	}
	
	var xKaisu = $("#hidCommon" + xFirstSecondNm + "RecipeAddKaisu").val() -0;	
	var xHtml = "";
	
	$("#divNew" + xFirstSecondNm + "RecipeMeisai").html(xHtml);

	var xParamNm = "New" + xFirstSecondNm;
	var xAddHtml = "";
	var xCount = 0;

	for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
	  if(($("#hidCommon" + xFirstSecondNm + "RecipeDelFlg" + xIdx).val() == 0)&&($("#hidCommon" + xFirstSecondNm + "RecipeSyokuzaiDelFlg" + xIdx).val() != 1)){
			//選択食材行追加
			xAddHtml = xAddHtml + asAddSyokuzaiRow(1,1,2,xFirstSecondKbn,xIdx,xParamNm,xIdx);
		}
		xCount = xCount + 1;
	}
	
	$("#hidNew" + xFirstSecondNm + "RecipeAddKaisu").val(xCount);
	
	$("#div" + xParamNm + "RecipeMeisai").html(xAddHtml);
	
	if($("#hidMenuPhase").val() -0 == <%=P_CON_SHORI_MODE_HANSEIHIN%>){
	//半製品レシピの場合、レシピ登録量も複写
		$("#hidNewRecipeTorokuryo").val($("#hidCommonRecipeTorokuryo").val());
	}
	
	$('#hidInputMeisaiModify').val('true');
	
	asMathTotalKingaku(2,xFirstSecondKbn);
}
<%
'************************************************************************
'*	JS関数名    : asEditSyokuzaiKeyPress
'*	機能概要    : 単一食材検索入力部Enter押下時処理
'*	引数        : code,xNewOldKbn,xFirstSecondKbn,xSyokuzaiCd
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asEditSyokuzaiKeyPress(code,xNewOldKbn,xFirstSecondKbn){

	if(13 == code){
		if (afChkEditSyokuzaiCd(xNewOldKbn,xFirstSecondKbn) == false) {return false;};
		asTanituSearchSyokuzai(xNewOldKbn,xFirstSecondKbn)
	}
}	

<%
'************************************************************************
'*	JS関数名    : afGetYoubiRecipeSetteiDisp
'*	機能概要    : 対象日曜日名表示
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function afGetYoubiRecipeSetteiDisp(){

	<% csGetDayname "document.frmRecipeSettei.selNewStartYear", _
					"document.frmRecipeSettei.selNewStartMonth", _
					"document.frmRecipeSettei.selNewStartDay","YoubiRecipeSettei" %>
}
<%
'************************************************************************
'*	JS関数名    : afChkEditSyokuzaiCd
'*	機能概要    : 食材コード入力チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function afChkEditSyokuzaiCd(xNewOldKbn,xFirstSecondKbn){
	
	var xNewOldDisp
	var xParamNm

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
	

	//食材コード入力部空文字の場合処理終了
	if($("#hid" + xParamNm + "SearchSyokuzaiCd").val() == ''){
		return false;
	}
	
	//食材コード文字チェック
	cfValidateSQL_ById("hid" + xParamNm + "SearchSyokuzaiCd");
	cfConvertToHankaku_ById("hid" + xParamNm + "SearchSyokuzaiCd");
	if (!cfValidateHankakuLength_ById("hid" + xParamNm + "SearchSyokuzaiCd", 14)) {
		return false;
	}
	
	//食材コード入力済みチェック
	
	var xKaisu = ($("#hid" + xParamNm + "RecipeAddKaisu").val() -0);
	var xSelZumiSyokuzaiCdComma = "";
	
	for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
		if($("#hid" + xParamNm + "SearchSyokuzaiCd").val() == $("#hid" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()){
			alert("すでに設定されています。");
			return false;
		}
	}
	
	//検索中再実行防止
	if($("#hidEditSearchSyokuzaiCtrlFlg").val() -0 == 1){
		return false;
	}
	$("#hidEditSearchSyokuzaiCtrlFlg").val(1);
	
	return true;
}
//=======================================================================
//  機能概要      : メッセージ表示
//=======================================================================
function asRecipeSetteiLayer_ShowMessage(message){
	$("#divMenuRecipeMeisai").html('');
	$("#cellRacipeSetteiLayer_Message").html(message);
	$("#divRacipeSetteiLayer_Message").show();
}

<%
'************************************************************************
'*	JS関数名    : afChkNewKaisibi
'*	機能概要    : 新開始日チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function afChkNewKaisibi(){
	var xNewKaisibiYear;
	var xNewKaisibi;
	//新開始日 年入力チェック
	xNewKaisibiYear = $("#selNewStartYear").val();
	if(xNewKaisibiYear == ''){
		alert("新開始日を入力して下さい。");
		$("#selNewStartYear").get()[0].focus();
		return false;
	}
	//全角→半角へ
	csFuncToHankaku($("#selNewStartYear").get()[0]);
	//数値ﾁｪｯｸ
	if (csFuncIsNumeric2($("#selNewStartYear").get()[0] , 4 , 0)==false){
		$("#selNewStartYear").get()[0].focus();
		return false;
	}
	
	
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		//新開始日 年セット
		xNewKaisibi = $("#selNewStartYear").val();
		//新開始日 月のフォーマット
		if ($("#selNewStartMonth").val().length == 1){
			xNewKaisibi = xNewKaisibi + "0" + $("#selNewStartMonth").val();
		}else{
			xNewKaisibi = "" + xNewKaisibi + $("#selNewStartMonth").val();
		}
		//新開始日 日のフォーマット
		if ($("#selNewStartDay").val().length == 1){
			xNewKaisibi = xNewKaisibi + "0" + $("#selNewStartDay").val();
		}else{
			xNewKaisibi = "" + xNewKaisibi + $("#selNewStartDay").val();
		}
	
		//システム日付より180日間チェック
		if (eval(xNewKaisibi) > eval($("#hidYoyakubiEndDay").val())){
			alert("新開始日はシステム日付から１８０日の間で設定して下さい");
			$("#selNewStartYear").get()[0].focus();
			return false;
		}
		//予約日チェック
		if (eval(xNewKaisibi) <= eval($("#hidKaisibi").val())){
			alert("新開始日にメニューの予約日以前の日付が設定されています");
			$("#selNewStartYear").get()[0].focus();
			return false;
		}
		//終了日チェック
		if (eval(xNewKaisibi) > eval($("#hidSyuryobi").val())){
			alert("新開始日にメニューの終了日以降の日付が設定されています");
			$("#selNewStartYear").get()[0].focus();
			return false;
		}
	<%end if%>
}
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_AjaxRecipeCommon()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_AjaxRecipeCommon() 
'*  機能概要    : ﾚｼﾋﾟ画面の共通Javascriptを出力する
'*  引数        : 無し
'*  備考        : 他のプログラムからも使用される(tgf410)
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
	//丸め共通関数(金額計算用)
	call csRoundNumber
	call cfChgStrToNum
	call cfChgNumToStr
%>

<script type="text/javascript">
<!--

	<% Call csFuncIsNumeric2 %>
	<% Call csFuncToHankaku %>
	
$(function(){

	//メニュー情報部最大小画像押下
	$("#idMenuHeader").live("click", function(){
		asChangeMenuHedderDisplay();
	})
	//共通レシピ情報部最大小画像押下
	$("#idCommonRecipeHeader").live("click", function(){
		asChangeCommonRecipeHedderDisplay();
	})
	//新レシピ情報部最大小画像押下
	$("#idNewRecipeHeader").live("click", function(){
		asChangeNewRecipeHedderDisplay();
	})
})

<%
'************************************************************************
'*	JS関数名    : asMathKingaku
'*	機能概要    : 金額を計算（ｶﾛﾘｰ計算も）
'*	引数        : xIdx 行
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asMathKingaku(xIdx,xNewOldKbn,xFirstSecondKbn){

	var xNewOldDisp
	var xParamNm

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
	if (afNumCheck(document.frmRecipeSettei.elements["txt" + xParamNm + "RecipeSuryo" + xIdx], 6, 3)==false){
		var xSuryo  = 0;
		var xTanka  = 0;
		var xCalory = 0;
	}else{	
		var xSuryo  = $("#txt" + xParamNm + "RecipeSuryo" + xIdx).val() -0;
		var xTanka  = $("#hid" + xParamNm + "RecipeTanka" + xIdx).val() -0;
		var xCalory = $("#hid" + xParamNm + "RecipeCalory" + xIdx).val() -0;
	}
	var xKingaku   = xSuryo * xTanka;
	var xSumCalory = xSuryo * xCalory;
	
	var xKingakuMarume   = csRoundNumber(xKingaku * 100, 1, 1)/100;
	var xSumCaloryMarume = csRoundNumber(xSumCalory * 100, 1, 1)/100;
	
	$("#span" + xParamNm + "RecipeKingaku" + xIdx).html(cfChgNumToStr(xKingakuMarume.toFixed(2)));
	$("#span" + xParamNm + "RecipeSumCalory" + xIdx).html(cfChgNumToStr(xSumCaloryMarume.toFixed(2)));
	if(xSuryo==''){
		$("#hid" + xParamNm + "RecipeKingaku" + xIdx).val('');
		$("#hid" + xParamNm + "RecipeSumCalory" + xIdx).val('');
	}else{
		$("#hid" + xParamNm + "RecipeKingaku" + xIdx).val(xKingaku);
		$("#hid" + xParamNm + "RecipeSumCalory" + xIdx).val(xSumCalory);
	}
	asMathTotalKingaku(xNewOldKbn,xFirstSecondKbn);
}
<%
'************************************************************************
'*	JS関数名    : asMathTotalKingaku
'*	機能概要    : 合計金額を計算（ｶﾛﾘｰ計算も）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
function asMathTotalKingaku(xNewOldKbn,xFirstSecondKbn){

	var xNewOldDisp
	var xParamNm
	var xTorokuryoGenka

    //共通レシピ情報
	xNewOldDisp = "Common";
	
	if(xFirstSecondKbn == 1){
		xParamNm = xNewOldDisp + "First";
	}else{
		xParamNm = xNewOldDisp + "Second";
	}
	
	var xSu = $("#hid" + xParamNm + "RecipeAddKaisu").val() -0;
	var xIdx
	var xTotalKingaku = 0
	var xTotalCalory  = 0;
	var xTempKingaku  = 0;
	var xTempCalory   = 0;
	for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
		if($("#hid" + xParamNm + "RecipeDelFlg" + xIdx).val() -0 == 0){
			xTempKingaku = $("#hid" + xParamNm + "RecipeKingaku" + xIdx).val() -0;
			xTempCalory  = $("#hid" + xParamNm + "RecipeSumCalory" + xIdx).val() -0;
			xTotalKingaku = xTotalKingaku + xTempKingaku;
			xTotalCalory = xTotalCalory + xTempCalory;
		}
	}
	
	xTotalKingaku = (csRoundNumber(xTotalKingaku * 100, 1, 1)/100);
	xTotalCalory  = (csRoundNumber(xTotalCalory * 100, 1, 1)/100);
	
	$("#span" + xParamNm + "RecipeTotalKingaku").html(cfChgNumToStr(xTotalKingaku.toFixed(2)));
	$("#id" + xParamNm + "RecipeTotalKingaku").val(xTotalKingaku);
	$("#span" + xParamNm + "RecipeTotalCalory").html(cfChgNumToStr(xTotalCalory.toFixed(2)));
	$("#id" + xParamNm + "RecipeTotalCalory").val(xTotalCalory);

	if(xFirstSecondKbn == 1){
		if($("#hidMenuPhase").val() -0 == 1){
		//半製品レシピの場合、登録量部計算
			var xTorokuryo = 1;
			xTorokuryoGenka = '';
			
			if($("#hid" + xNewOldDisp + "RecipeTorokuryo").val()!=''){
				$("#hid" + xNewOldDisp + "RecipeTorokuryo").val() == 0;
			}
			if (afNumCheck(document.frmRecipeSettei.elements["hid" + xNewOldDisp + "RecipeTorokuryo"], 6, 3)==false){
				xTorokuryo = 0;
			}else{
				xTorokuryo = $("#hid" + xNewOldDisp + "RecipeTorokuryo").val() -0;
			}
			if(xTorokuryo == 0){
				xTorokuryoGenka = 0;
			}else{
				xTorokuryoGenka = csRoundNumber(((xTotalKingaku -0) / (xTorokuryo -0)) * 100, 1, 1)/100;
			}

			$("#span" + xNewOldDisp + "RecipeTorokuryoGenka").html(cfChgNumToStr(xTorokuryoGenka.toFixed(2)));
		}
	}
    
    //新レシピ情報
	xNewOldDisp = "New";
	
	if(xFirstSecondKbn == 1){
	    xParamNm = xNewOldDisp + "First";
	}else{
	    xParamNm = xNewOldDisp + "Second";
	}

	xSu = $("#hid" + xParamNm + "RecipeAddKaisu").val() -0;
	xTotalKingaku = 0
	xTotalCalory  = 0;
	xTempKingaku  = 0;
	xTempCalory   = 0;
	for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
	    if($("#hid" + xParamNm + "RecipeDelFlg" + xIdx).val() -0 == 0){
	        xTempKingaku = $("#hid" + xParamNm + "RecipeKingaku" + xIdx).val() -0;
	        xTempCalory  = $("#hid" + xParamNm + "RecipeSumCalory" + xIdx).val() -0;
	        xTotalKingaku = xTotalKingaku + xTempKingaku;
	        xTotalCalory = xTotalCalory + xTempCalory;
	    }
	}
	
	xTotalKingaku = (csRoundNumber(xTotalKingaku * 100, 1, 1)/100);
	xTotalCalory  = (csRoundNumber(xTotalCalory * 100, 1, 1)/100);
	
	$("#span" + xParamNm + "RecipeTotalKingaku").html(cfChgNumToStr(xTotalKingaku.toFixed(2)));
	$("#id" + xParamNm + "RecipeTotalKingaku").val(xTotalKingaku);
	$("#span" + xParamNm + "RecipeTotalCalory").html(cfChgNumToStr(xTotalCalory.toFixed(2)));
	$("#id" + xParamNm + "RecipeTotalCalory").val(xTotalCalory);

	if(xFirstSecondKbn == 1){
	    if($("#hidMenuPhase").val() -0 == 1){
	        //半製品レシピの場合、登録量部計算
	        xTorokuryo = 1;
	        xTorokuryoGenka = '';
			
	        if($("#hid" + xNewOldDisp + "RecipeTorokuryo").val()!=''){
	            $("#hid" + xNewOldDisp + "RecipeTorokuryo").val() == 0;
	        }
	        if (afNumCheck(document.frmRecipeSettei.elements["hid" + xNewOldDisp + "RecipeTorokuryo"], 6, 3)==false){
	            xTorokuryo = 0;
	        }else{
	            xTorokuryo = $("#hid" + xNewOldDisp + "RecipeTorokuryo").val() -0;
	        }
	        if(xTorokuryo == 0){
	            xTorokuryoGenka = 0;
	        }else{
	            xTorokuryoGenka = csRoundNumber(((xTotalKingaku -0) / (xTorokuryo -0)) * 100, 1, 1)/100;
	        }

	        $("#span" + xNewOldDisp + "RecipeTorokuryoGenka").html(cfChgNumToStr(xTorokuryoGenka.toFixed(2)));
	    }
	}
}

//数値ﾁｪｯｸ
function afNumCheck(vObject , vKeta, vSyosuKeta){
	
	//入力が無い場合、0をｾｯﾄ
	if (vObject.value == ''){vObject.value = 0;}
	//全角→半角へ
	csFuncToHankaku(vObject);
	//ｶﾝﾏ編集からｶﾝﾏをはずす
	if (cfChgStrToNum(vObject.value)==null){
		alert("正しい数値を入力してください");
		vObject.value = 0;
		if(vObject.disabled == false){
			vObject.focus();
		}
		return false;
	}
	vObject.value = cfChgStrToNum(vObject.value);
	//数値ﾁｪｯｸ
	if (csFuncIsNumeric2(vObject , vKeta , vSyosuKeta)==false){
		vObject.value = 0;
		return false;
	}
	//正数ﾁｪｯｸ
	if (afPluschk(vObject)==false){
		vObject.value = 0;
		return false;
	}
	
	return true;
}
//ﾏｲﾅｽﾁｪｯｸ
function afPluschk(vObject){

	if(vObject.value < 0){
		alert("0以上を入力して下さい");
		vObject.value = 0;
		if(vObject.disabled == false){
			vObject.focus();
		}
		return false;
	}
	return true;
}

//=======================================================================
//  機能概要      : ﾒﾆｭｰﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeMenuHedderDisplay(){
	if (document.getElementById('divMenuInfo').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(1);
	}else{
		//非表示にする
		asSetHedderDisplay(0);
	}
}
//=======================================================================
//  機能概要      : 共通ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeCommonRecipeHedderDisplay(){
	if (document.getElementById('divCommonRecipe').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(3);
	}else{
		//非表示にする
		asSetHedderDisplay(2);
	}
}
//=======================================================================
//  機能概要      : 新ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeNewRecipeHedderDisplay(){
	if (document.getElementById('divNewRecipe').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(5);
	}else{
		//非表示にする
		asSetHedderDisplay(4);
	}
}
//=======================================================================
//  機能概要      : 明細部ﾒｯﾀﾞｰ表示･非表示切替
//=======================================================================
function asSetHedderDisplay(vFlg){
	switch(vFlg){
		case 0:
			$("#divMenuInfo").hide();
			//画像はOPENの画像に
			$("#idMenuHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
			break;
		case 1:
			$("#divMenuInfo").show();
			//画像はOPENの画像に
			$("#idMenuHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
			break;
		case 2:
			$("#divCommonRecipe").hide();
			//画像はOPENの画像に
			$("#idCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
			break;
		case 3:
			$("#divCommonRecipe").show();
			//画像はOPENの画像に
			$("#idCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
			break;
		case 4:
			$("#divNewRecipe").hide();
			//画像はOPENの画像に
			$("#idNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
			break;
		case 5:
			$("#divNewRecipe").show();
			//画像はOPENの画像に
			$("#idNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
			break;
	}
}

// -->
</script>
<%
end sub
%>