<!-- meisai_ajax_search_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_AjaxMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_AjaxMeisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'*              : Rev 17.1.11  No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
Dim xIdx
%>
<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asjMovePrevPage2
'*	機能概要    : 先頭のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjMovePrevPage2(){
	var xRcdNumber = $("#hidRecNum").val();
	var xSelPage = $("#hidSelPage").val() -0;
	$("#hidSelPage").val(0);
	asjSearch(0, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjMovePrevPage
'*	機能概要    : 前のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjMovePrevPage(){
	var xRcdNumber = $("#hidRecNum").val();
	var xSelPage = $("#hidSelPage").val() -0;
	$("#hidSelPage").val((xSelPage - 1));
	asjSearch(2, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjMoveNextPage
'*	機能概要    : 次のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjMoveNextPage(){
	var xRcdNumber = $("#hidRecNum").val();
	var xSelPage = $("#hidSelPage").val() -0;
	$("#hidSelPage").val((xSelPage + 1));
	asjSearch(1, xRcdNumber);
}
<%
'************************************************************************
'*	JS関数名    : asjMoveNextPage2
'*	機能概要    : 最終のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjMoveNextPage2(){
	var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
	asjSearch(1, xDispMaxCnt * ($("#hidPageMax").val() - 2) );
}

<%
'************************************************************************
'*	JS関数名    : asjMovePage
'*	機能概要    : 指定のページへ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
	asjSearch(1, xDispMaxCnt * (xPage - 2) );
}
<%
'************************************************************************
'*	JS関数名    : asjSearch
'*	機能概要    : ページ移行処理
'*	引数        : xHoukou 検索方向 xRcdNumber レコードナンバー
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asjSearch(xHoukou, xRcdNumber) {
	//--- 検索方向、開始位置ﾚｺｰﾄﾞ位置のｾｯﾄ
	// Wait画像表示
	$("#divMeisai").hide();

	// Wait画像表示
	$("#Ajax_divWait").show();	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	
	$("#hidPageHoukou").val(xHoukou);
	$("#hidRecNum").val(xRcdNumber);
	
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		<%select case apintPhase%>
			<%case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>
				afMeisaiProcess(<%= P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO %>);
			<%case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>
				afMeisaiProcess(<%= P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU %>);
			<%case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>
				afMeisaiProcess(<%= P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI %>);
		<%end select%>
	<%else%>
		afMeisaiHanseihinProcess(<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
	<%end if%>
}
<%
'************************************************************************
'*	JS関数名    : asChange_MenuMeisai_DisplayCount
'*	機能概要    : 表示件数変更処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asChange_MenuMeisai_DisplayCount(){
	$("select[name='selKensu']").val($("#selMenuMeisai_DisplayCount").val());
	asjMovePage(1);
}
<%
'************************************************************************
'*	JS関数名    : afMeisaiProcess
'*	機能概要    : ページ遷移処理
'*	引数        : vPhase フェーズ
'*	備考        : 行数が可変のため meisai_ajax_searchにインクルード
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function afMeisaiProcess(vPhase) {
	var xLoop
	var xMaxLoop
	var xId
	var xZenPhase
	var xZeiHyojiKbn
	
	<%select case apintPhase%>
		<%case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>
			xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO %>;
		<%case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>
			xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_TANITU %>;
		<%case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>
			xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_MULTI %>;
		<%case else%>
			xZenPhase=$("#hidMeisaiPhase").val();
	<%end select%>
	
	var xWkUpdMenuCd	
	if ($("#hidWkUpdMenuCd").val() == undefined){
		xWkUpdMenuCd = "";
	}else{
		xWkUpdMenuCd = $("#hidWkUpdMenuCd").val();
	}

	if ($("#hidZeiHyojiKbn").val() == undefined){
        xZeiHyojiKbn = 0;
    }else{
        xZeiHyojiKbn = $("#hidZeiHyojiKbn").val();
    }
	
	// Wait画像表示
	$("#Ajax_divWait").show();	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	$("#divMeisai").hide();	
	
	
	var xDataMap =
			{ hidPhase						: vPhase
		    , hidLogName					: "<%=apstrLogName%>"
		    , hidPageHoukou					: $("#hidPageHoukou").val()
			, hidRecNum						: $("#hidRecNum").val()
		    , selKensu						: $("#selMenuMeisai_DisplayCount").val()
		    , hidSelPage					: $("#hidSelPage").val()
		    , hidMeisaiTani					: $("#hidMeisaiTani").val()
		  	, hidTaisyobi					: $("#hidTaisyobi" ).val()
			, hidKitenbi					: $("#hidKitenbi").val()
			, hidGetsudoTo					: $("#hidGetsudoTo").val()
		    , hidStrSyoriTime				: $("#hidStrSyoriTime").val()
		    , hidSelGyotaiList				: $("#idGyotaiSelector").val().join()
		    , hidSelTenpoList				: $("#idTenpoSelector").val().join()
		    , hidSelGyotaiCd 				: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd 				: $("#hidSelTenpoCd").val()
		    , hidKoushinCnt					: $("#hidKoushinCnt").val()
		    <%for xIdx = 0 to ubound(xListTbl,2)%>
		    ,updTaisyo<%=xIdx%> 			: $("#updTaisyo<%=xIdx%>").attr("checked")
		    ,hidCode<%=xIdx%> 				: afAjaxSearch_EscapeSJIS($("#hidCode<%=xIdx%>").val())
		    <%next%>
			, hidMeisaiPhase				: xZenPhase
		    , hidMenuSiyoFlg				: $("#hidMenuSiyoFlg").val()
		    , hidGyotaiTenpoTransitionFlg   : $("#hidGyotaiTenpoTransitionFlg").val()
		    
		    , hidWkUpdAfterUpdFlg		    : $("#hidWkUpdAfterUpdFlg").val()
		    , hidWkUpdMenuCd				: xWkUpdMenuCd
			, hidZeiHyojiKbn			    : xZeiHyojiKbn
           }

	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "afMeisaiProcess"
        ,url        : "../tmf310/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afMeisaiProcess_success   // 正常系処理
        ,error      : afMeisaiProcess_error     // Ajaxエラー時処理
        ,complete   : afMeisaiProcess_complete  // 共通後処理
	});

}

function afMeisaiProcess_success(responseText, textStatus, jqXHR){	    
        switch (responseText) {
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
}
function afMeisaiProcess_error(responseText, textStatus, jqXHR){
    // ajaxエラー
    afShowMessage("<%= MSG_ERR001%>");
    <%If apblnConst_DebugMode Then%>
    // エラー内容をHTML表示
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function afMeisaiProcess_complete(responseText, textStatus, jqXHR){
    // 検索条件入力部非表示化
    asSetKensakuDisplay(0);
    // ajaxWait画面非表示化
    afAjaxWaitHide();
    // コマンドボタンの表示制御	
    asCmdBtnDisplayChange(2);
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiHanseihinProcess
'*	機能概要    : ページ遷移処理
'*	引数        : vPhase フェーズ
'*	備考        : 行数が可変のため meisai_ajax_searchにインクルード
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function afMeisaiHanseihinProcess(xPhase) {
    var xLoop
    var xMaxLoop
    var xId
    var xZenPhase
    var xZeiHyojiKbn

    if(xPhase != ""){
        //原価更新・食材変更で選択なしになった時用
        <%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
			switch($("#hidMeisaiPhase").val()){
				case '<%=P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO%>':
					xPhase = '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>';
					break;
				case '<%=P_CON_SHORI_MODE_MEISAIPHASE_TANITU%>':
					xPhase = '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>';
					break;
				case '<%=P_CON_SHORI_MODE_MEISAIPHASE_MULTI%>':
					xPhase = '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>';
					break;
    }
    <%else%>
        xPhase = '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>';
    <%end if%>
    }
	
    var xWkUpdMenuCd	
    if ($("#hidWkUpdMenuCd").val() == undefined){
        xWkUpdMenuCd = "";
    }else{
        xWkUpdMenuCd = $("#hidWkUpdMenuCd").val();
    }

    if ($("#hidZeiHyojiKbn").val() == undefined){
        xZeiHyojiKbn = 0;
    }else{
        xZeiHyojiKbn = $("#hidZeiHyojiKbn").val();
    }
	
    // Wait画像表示
    $("#Ajax_divWait").show();	
    // 一番上にScrollTopさせる
    $(window).scrollTop(0);
    $("#divMeisai").hide();	

    // Ajax処理実施
    var xDataMap =
            { hidPhase                  : xPhase
            , hidLogName                : "<%=apstrLogName%>"
            , hidMenuPhase              : $("#hidMenuPhase").val()
            , hidPageHoukou             : $("#hidPageHoukou").val()
            , hidRecNum                 : $("#hidRecNum").val()
            , selKensu                  : $("#selMenuMeisai_DisplayCount").val()
            , hidSelPage                : $("#hidSelPage").val()
            , hidHanseihinRecipeTani    : $("#hidHanseihinRecipeTani").val()
            , hidTaisyobi               : $("#hidTaisyobi" ).val()
            , hidKitenbi                : $("#hidKitenbi").val()
            , hidGetsudoTo              : $("#hidGetsudoTo").val()
            , hidStrSyoriTime           : $("#hidStrSyoriTime").val()
            , hidSelTenpoCd             : $("#hidSelTenpoCd").val()
            , hidKoushinCnt             : $("#hidKoushinCnt").val()
            <%for xIdx = 0 to ubound(xListTbl,2)%>
            ,updTaisyo<%=xIdx%>         : $("#updTaisyo<%=xIdx%>").attr("checked")
            ,hidCode<%=xIdx%> 	        : afAjaxSearch_EscapeSJIS($("#hidCode<%=xIdx%>").val())
            <%next%>
            , hidWkUpdAfterUpdFlg       : $("#hidWkUpdAfterUpdFlg").val()
            , hidWkUpdMenuCd            : xWkUpdMenuCd
            , hidZeiHyojiKbn            : xZeiHyojiKbn
            }



    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "afMeisaiHanseihinProcess"
        ,url        : "../tmf310/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afMeisaiProcess_success   // 正常系処理
        ,error      : afMeisaiProcess_error     // Ajaxエラー時処理
        ,complete   : afMeisaiProcess_complete  // 共通後処理
    });
}

<%
'************************************************************************
'*	JS関数名    : asClickRecipeMenuSu
'*	機能概要    : 業態/店舗 ﾒﾆｭｰ数ﾘﾝｸ押下時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asClickRecipeMenuSu(xCode1,xCode2,xMenuSiyoFlg){
	//業態 or 店舗 か取得
    $("#hidSelGyotaiCd").val(xCode1);
    $("#hidSelTenpoCd").val(xCode2);   
    $("#hidGyotaiTenpoTransitionFlg").val(1);
    $("#hidMenuSiyoFlg").val(xMenuSiyoFlg);
    $("#hidPageHoukou").val(0);
    $("#hidRecNum").val(0);
	asMeisaiSearchAjax(<%=P_CON_SHORI_MODE_MEISAI_TANITU%>,1);
}

<%
'************************************************************************
'*	JS関数名    : asSyokuzaiChangeSearch
'*	機能概要    : 食材変更画面用食材検索(ajax)
'*	引数        : xPhase
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSyokuzaiChangeSearch(xPhase){

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	$("#divSyokuzaiChangeSearch").load
		(  "../tmf310/syokuzai_ajax_search.asp"
		  , { hidPhase    : xPhase		  
		    , hidLogName  : "<%=apstrLogName%>"
			}
		  , function(text, status) {asSyokuzaiChangeSearch_CallBack(text, status);}
		);
	
}

function asSyokuzaiChangeSearch_CallBack(text, status) {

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
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divSyokuzaiChangeSearch").html(text);
		$("#divSyokuzaiChangeSearch").show();
		<%End If%>
	}
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asSyokuzaiChange
'*	機能概要    : 食材変更画面表示処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asSyokuzaiChange() {
	var xZenPhase
	// ajaxWait画像を表示
	afAjaxWaitShow()
	$("#divSyokuzaiSearchLayer").html('');
	$("#idMeisaiSyokuzaiSetteiLayer").html('');
	$("#idMeisaiTestLayer").html('');	
	
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		<%select case apintPhase%>
			<%case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO %>;
			<%case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_TANITU %>;
			<%case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_MULTI %>;
		<%end select%>
	<%else%>
		xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_TANITU %>;
	<%end if%>
	$("#hidPhase").val(<%=P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE%>);	
	$("#hidMeisaiPhase").val(xZenPhase);
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap =
			{ hidPhase    				: <%=P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE%>
		    , hidLogName				: "<%=apstrLogName%>"
		    , hidPageHoukou				: $("#hidPageHoukou").val()
			, hidRecNum					: $("#hidRecNum").val()
		    , selKensu					: $("#selMenuMeisai_DisplayCount").val()
		    , hidSelPage				: $("#hidSelPage").val()
		    , hidMeisaiTani				: $("#hidMeisaiTani").val()
		  	, hidTaisyobi				: $("#hidTaisyobi" ).val()
			, hidKitenbi				: $("#hidKitenbi").val()
			, hidGetsudoTo				: $("#hidGetsudoTo").val()
		    , hidStrSyoriTime			: $("#hidStrSyoriTime").val()
		    , hidSelGyotaiList			: $("#hidSelGyotaiList").val()
		    , hidSelTenpoList			: $("#hidSelTenpoList").val()
		    , hidSelGyotaiCd 			: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd 			: $("#hidSelTenpoCd").val()
		    , hidKoushinCnt				: $("#hidKoushinCnt").val()
		    <%for xIdx = 0 to ubound(xListTbl,2)%>
		    ,updTaisyo<%=xIdx%> 		: $("#updTaisyo<%=xIdx%>").attr("checked")
		    ,hidCode<%=xIdx%> 	: afAjaxSearch_EscapeSJIS($("#hidCode<%=xIdx%>").val())
		    <%next%>		  
			, hidSyokuzaiShiteiCd		: $("#hidSyokuzaiShiteiCd").val()
			, hidMeisaiPhase			: xZenPhase
			, hidMenuSiyoFlg			: $("#hidMenuSiyoFlg").val()
		    , hidMenuPhase				: $("#hidMenuPhase").val()
    		, hidHanseihinRecipeTani	: $("#hidHanseihinRecipeTani").val()
			<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
			, hidZeiHyojiKbn            : $("input[name=rdoZeiHyojiKbn]:checked").val()
			<%else%>
			, hidZeiHyojiKbn            : $("input[name=rdoZeiHyojiKbnHanseihin]:checked").val()
			<%end if%>
		   }
	//asDebugShowMap(xDataMap);
	$("#idRecipeChangeLayer").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , xDataMap
         , function(text, status) {asSyokuzaiChange_CallBack(text, status);}
        );
}
function asSyokuzaiChange_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowLayer("divRecipeChangeFrame");
				// 検索条件入力部非表示化
				asSetKensakuDisplay(0);
				// ajaxWait画面非表示化
				afAjaxWaitHide();
				// コマンドボタンの表示制御	
				break;
			case 'data_none':	// 検索データ無し
				// ajaxWait画面非表示化
				afAjaxWaitHide();
				// 検索条件入力部非表示化
				asSetKensakuDisplay(0);
				$("#divMeisai").show();
				$("#idRecipeChangeLayer").hide();
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(2);
				if($("#hidMenuSiyoFlg").val() == <%=P_CON_TENPOMENU%>){
					alert("変更対象が選択されていません。\n(店舗ﾒﾆｭｰの場合、設定単位が店舗のみ対象となります。)");
				}else{
					alert("変更対象が選択されていません。");
				}
				break;
			default:	// 正常終了
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 明細Divを表示化
				$("#idRecipeChangeLayer").show();
				afShowLayer("divRecipeChangeFrame");

				if ($("#hidSyokuzaiShiteiCd").val() != ""){
					asSyokuzaiChangeSearchSecondInitial();
				}else{
					// 検索条件入力部非表示化
					asSetKensakuDisplay(0);
					// ajaxWait画面非表示化
					afAjaxWaitHide();
					// コマンドボタンの表示制御	
					asCmdBtnDisplayChange(2);
				}
				break;
		}
	} else {
		// ajaxエラー
		afShowLayer("divRecipeChangeFrame");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idRecipeChangeLayer").html(text);
		$("#idRecipeChangeLayer").show();
		<%End If%>
	}
	
}

<%
'************************************************************************
'*	JS関数名    : asSyokuzaiChangeSearchSecondInitial
'*	機能概要    : 食材変更画面初期変更前食材表示用(ajax)
'*	引数        : xPhase
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSyokuzaiChangeSearchSecondInitial(){

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xSyokuzaiShiteiCd
	if ($("#hidSyokuzaiShiteiCd").val() === undefined){
		xSyokuzaiShiteiCd = "";
	}else{
		xSyokuzaiShiteiCd = $("#hidSyokuzaiShiteiCd").val();
	}
	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	$("#idMeisaiSyokuzaiSetteiLayer").load
		(  "../tmf310/syokuzai_ajax_search.asp"
		  , { hidPhase    		: <%=P_CON_SYOKUZAI_POP_MODE_SYOKUZAICHANGE_INITIAL%>
		    , hidLogName		: "<%=apstrLogName%>"
		    , hidHyojiKbn 		: <%=P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE%>
		    , hidTaisyobi 		: $("#hidTaisyobi").val()
		    , hidStrSyoriTime	: $("#hidStrSyoriTime").val()
		    , hidMeisaiPhase 	: $("#hidMeisaiPhase").val()
		    , hidMenuSiyoFlg	: $("#hidMenuSiyoFlg").val()
		    , hidSelGyotaiCd	: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd		: $("#hidSelTenpoCd").val()
		    , hidSelGyotaiList	: $("#hidSelGyotaiList").val()
		    , hidSelTenpoList	: $("#hidSelTenpoList").val()
		    , hidEditSyokuzaiCd : xSyokuzaiShiteiCd
			}
		  , function(text, status) {asSyokuzaiChangeSearchSecondInitial_CallBack(text, status);}
		);
	
}

function asSyokuzaiChangeSearchSecondInitial_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				//afShowMessage("<%= MSG_ERR001%>");
				//break;
			case 'data_none':	// 検索データ無し
				//afShowMessage("<%= MSG_INF007%>");
				//break;
			default:	// 正常終了
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idMeisaiSyokuzaiSetteiLayer").html(text);
		$("#idMeisaiSyokuzaiSetteiLayer").show();
		<%End If%>
	}
	$("#idMeisaiSyokuzaiSetteiLayer").html('');
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*	JS関数名    : asSyokuzaiChangeSearchSecond
'*	機能概要    : 食材変更画面用食材検索(ajax)
'*	引数        : xPhase
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asSyokuzaiChangeSearchSecond(xPhase,xHyojiKbn){
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// 食材変更画面を非表示
	$("#divRecipeChangeFrame").hide();
	$("#search_syokuzai_detail").html('');
	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	
	var xDataMap =
			{ hidPhase    							: xPhase
		    , hidLogName							: "<%=apstrLogName%>"
		    , hidHyojiKbn 							: xHyojiKbn
		    , hidMeisaiTani_SyokuzaiChange			: $("#hidMeisaiTani_SyokuzaiChange").val()
		  	, hidTaisyobi_SyokuzaiChange			: $("#hidTaisyobi_SyokuzaiChange" ).val()
			, hidKitenbi_SyokuzaiChange				: $("#hidKitenbi_SyokuzaiChange").val()
			, hidGetsudoTo_SyokuzaiChange			: $("#hidGetsudoTo_SyokuzaiChange").val()
		    , hidSelGyotaiCd_SyokuzaiChange 		: $("#hidSelGyotaiCd_SyokuzaiChange").val()
		    , hidSelTenpoCd_SyokuzaiChange 			: $("#hidSelTenpoCd_SyokuzaiChange").val()
			, hidMenuSiyoFlg_SyokuzaiChange			: $("#hidMenuSiyoFlg_SyokuzaiChange").val()
		    , hidMenuPhase_SyokuzaiChange			: $("#hidMenuPhase_SyokuzaiChange").val()
    		, hidHanseihinRecipeTani_SyokuzaiChange	: $("#hidHanseihinRecipeTani_SyokuzaiChange").val()
			, hidZeiHyojiKbn	                    : $("#hidZeiHyojiKbn").val()
			}
	//asDebugShowMap(xDataMap);
	
	$("#divSyokuzaiSearchLayer_SyokuzaiChange").load
		(  "../tmf310/syokuzai_layer_vbs.asp"
		  , xDataMap
		  , function(text, status) {asSyokuzaiChangeSearchSecond_CallBack(text, status);}
		);
	
}

function asSyokuzaiChangeSearchSecond_CallBack(text, status) {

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
				afShowLayer("divSyokuzaiSearchFrame_SyokuzaiChange");
				$("#idPopupBackgroundWrapper").removeClass("PopupBackgroundWrapper").addClass("PopupBackgroundWrapper_SyokuzaiChange");
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idMeisaiSyokuzaiSetteiLayer").html(text);
		$("#idMeisaiSyokuzaiSetteiLayer").show();
		<%End If%>
	}
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiGenkaKoshin
'*	機能概要    : 原価更新処理(ﾒﾆｭｰ)
'*	引数        : vPhase フェーズ
'*	備考        : 行数が可変のため meisai_ajax_searchにインクルード
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*				: Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'************************************************************************
%>
function afMeisaiGenkaKoshin(vPhase) {
	var xLoop
	var xMaxLoop
	var xId
	var xZenPhase

	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		<%select case apintPhase%>
			<%case P_CON_SHORI_MODE_MEISAI_GYOTAITENPO,P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO %>;
			<%case P_CON_SHORI_MODE_MEISAI_TANITU,P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_TANITU %>;
			<%case P_CON_SHORI_MODE_MEISAI_MULTI,P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>
				xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_MULTI %>;
		<%end select%>
	<%else%>
		xZenPhase=<%= P_CON_SHORI_MODE_MEISAIPHASE_TANITU %>;
	<%end if%>
	
	$("#hidMeisaiPhase").val(xZenPhase);
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	$("#divMeisai").hide();	
	
	var xDataMap =
			{ hidPhase					: vPhase
		    , hidLogName				: "<%=apstrLogName%>"
		    , hidPageHoukou				: $("#hidPageHoukou").val()
			, hidRecNum					: $("#hidRecNum").val()
		    , selKensu					: $("#selMenuMeisai_DisplayCount").val()
		    , hidSelPage				: $("#hidSelPage").val()
		    , hidMeisaiTani				: $("#hidMeisaiTani").val()
		  	, hidTaisyobi				: $("#hidTaisyobi" ).val()
			, hidKitenbi				: $("#hidKitenbi").val()
			, hidGetsudoTo				: $("#hidGetsudoTo").val()
		    , hidStrSyoriTime			: $("#hidStrSyoriTime").val()
		    , hidSelGyotaiList			: $("#idGyotaiSelector").val().join()
		    , hidSelTenpoList			: $("#idTenpoSelector").val().join()
		    , hidSelGyotaiCd 			: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd 			: $("#hidSelTenpoCd").val()
		    , hidKoushinCnt				: $("#hidKoushinCnt").val()
		    <%for xIdx = 0 to ubound(xListTbl,2)%>
		    ,updTaisyo<%=xIdx%> 		: $("#updTaisyo<%=xIdx%>").attr("checked")
		    ,hidCode<%=xIdx%> 			: afAjaxSearch_EscapeSJIS($("#hidCode<%=xIdx%>").val())
		    <%next%>
			, hidMeisaiPhase			: xZenPhase
		    , hidMenuSiyoFlg			: $("#hidMenuSiyoFlg").val()
           }
	//asDebugShowMap(xDataMap);
	$("#divGenkaUpdate").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , xDataMap
         , function(text, status) {afMeisaiGenkaKoshin_CallBack(text, status);}
        );
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiHanseihinGenkaKoshin
'*	機能概要    : 原価更新処理(半製品)
'*	引数        : vPhase フェーズ
'*	備考        : 行数が可変のため meisai_ajax_searchにインクルード
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*				: Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'************************************************************************
%>
function afMeisaiHanseihinGenkaKoshin(xPhase) {
	var xLoop
	var xMaxLoop
	var xId
	var xZenPhase

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	$("#divMeisai").hide();	
	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"POST"});
	var xDataMap =
			{ hidPhase					: xPhase
		    , hidLogName				: "<%=apstrLogName%>"
		    , hidMenuPhase				: $("#hidMenuPhase").val()
		    , hidPageHoukou				: $("#hidPageHoukou").val()
			, hidRecNum					: $("#hidRecNum").val()
		    , selKensu					: $("#selMenuMeisai_DisplayCount").val()
		    , hidSelPage				: $("#hidSelPage").val()
		    , hidHanseihinRecipeTani	: $("#hidHanseihinRecipeTani").val()
		  	, hidTaisyobi				: $("#hidTaisyobi" ).val()
			, hidKitenbi				: $("#hidKitenbi").val()
			, hidGetsudoTo				: $("#hidGetsudoTo").val()
		    , hidStrSyoriTime			: $("#hidStrSyoriTime").val()
		    , hidSelTenpoCd 			: $("#hidSelTenpoCd").val()
		    , hidKoushinCnt				: $("#hidKoushinCnt").val()
		    <%for xIdx = 0 to ubound(xListTbl,2)%>
		    ,updTaisyo<%=xIdx%> 		: $("#updTaisyo<%=xIdx%>").attr("checked")
		    ,hidCode<%=xIdx%> 	: afAjaxSearch_EscapeSJIS($("#hidCode<%=xIdx%>").val())
		    <%next%>
           }
	//asDebugShowMap(xDataMap);
	$("#divGenkaUpdate").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , xDataMap
         , function(text, status) {afMeisaiGenkaKoshin_CallBack(text, status);}
        );
}
function afMeisaiGenkaKoshin_CallBack(text, status) {
	// セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				//$("#divGenkaUpdate").show();
				$("#divGenkaUpdate").hide();
				afShowMessage("<%= MSG_ERR001%>");
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(1);
				// 検索条件入力部非表示化
				asSetKensakuDisplay(0);
				// ajaxWait画面非表示化
				afAjaxWaitHide();
				break;
		    case 'data_none':	// 検索データ無し
		        // ajaxWait画面非表示化
		        afAjaxWaitHide();
		        // 検索条件入力部非表示化
		        asSetKensakuDisplay(0);
		        $("#divMeisai").show();
		        $("#divGenkaUpdate").hide();
		        // コマンドボタンの表示制御	
		        asCmdBtnDisplayChange(2);
		        alert("更新対象が選択されていません。");
		        break;
		    case 'err_log':     // 原価更新ﾛｸﾞF更新失敗
		        $("#divGenkaUpdate").hide();
		        afShowMessage("処理がタイムアウトになりました。<br><br>メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
		        // コマンドボタンの表示制御	
		        asCmdBtnDisplayChange(1);
		        // 検索条件入力部非表示化
		        asSetKensakuDisplay(0);
		        // ajaxWait画面非表示化
		        afAjaxWaitHide();
		        break;
		    case 'err_bat':     // バッチ起動失敗
		        $("#divGenkaUpdate").hide();
		        afShowMessage("処理が失敗しました。<br><br>メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
		        // コマンドボタンの表示制御	
		        asCmdBtnDisplayChange(1);
		        // 検索条件入力部非表示化
		        asSetKensakuDisplay(0);
		        // ajaxWait画面非表示化
		        afAjaxWaitHide();
		        break;
		    default:	// 正常終了
		        // 明細Divを非表示化
		        $("#divGenkaUpdate").hide();
		        // コマンドボタンの表示制御	
		        asCmdBtnDisplayChange(1);
				// 検索条件入力部非表示化
				asSetKensakuDisplay(0);
				//メッセージ表示
		        afShowMessage("原価更新中です。<br>更新対象のメニュー数によっては時間を要す場合があります。<br>※画面を閉じても原価更新処理は続行されます。");
		        break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divGenkaUpdate").hide();
		<%End If%>
	}
}

function asChangeLayerSyokuzaiChange(){
//食材変更画面の食材設定レイヤ閉じる画像押下時処理
	$("#divSyokuzaiSearchFrame_SyokuzaiChange").hide();
	$("#idPopupBackgroundWrapper").removeClass("PopupBackgroundWrapper_SyokuzaiChange").addClass("PopupBackgroundWrapper");
	$("#divRecipeChangeFrame").show();
}

<%
'************************************************************************
'*	JS関数名    : asRecipeSyokuzaiChange
'*	機能概要    : レシピ食材変更 更新 (食材変更画面)（ajax）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asRecipeSyokuzaiChange(){
	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xSelTenpoCd
	if($("#hidSelTenpoCd").val()===undefined){
		xSelTenpoCd = "";
	}else{
    	xSelTenpoCd = $("#hidSelTenpoCd").val();
    }
		
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divFoodChangeLayer_Settei").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , {  hidPhase    					: <%=P_CON_SHORI_MODE_MEISAI_SYOKUZAICHANGE_UPDATE%>
		    , hidLogName					: "<%=apstrLogName%>"
		    , hidMeisaiPhase				: $("#hidMeisaiPhase").val()
		    , hidMenuSiyoFlg				: $("#hidMenuSiyoFlg").val()
		  	, hidTaisyobi					: $("#hidTaisyobi" ).val()
		    , hidStrSyoriTime				: $("#hidStrSyoriTime").val()	
		    , hidBeforeSyokuzaiCd			: $("#hidBeforeSyokuzaiCd").val()	
		    , hidAfterSyokuzaiCd			: $("#hidAfterSyokuzaiCd").val()
		    , hidSelGyotaiList				: $("#hidSelGyotaiList").val()
		    , hidSelTenpoList				: $("#hidSelTenpoList").val()
		    , hidMeisaiTani					: $("#hidMeisaiTani").val()
		    , hidMenuPhase					: $("#hidMenuPhase").val()
    		, hidHanseihinRecipeTani		: $("#hidHanseihinRecipeTani").val()
		    , hidSelTenpoCd					: xSelTenpoCd
		   }
         , function(text, status) {asRecipeSyokuzaiChange_CallBack(text, status);}
        );
}
function asRecipeSyokuzaiChange_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	    // エラー
				asFoodChangeLayer_ShowMessage("<%= MSG_ERR001%>");
				break;
		    case 'err_log':	// 原価更新ﾛｸﾞF更新失敗
		        asFoodChangeLayer_ShowMessage("処理がタイムアウトになりました。<br><br>レシピデータは登録されましたが、メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
		        break;
		    case 'err_bat':	// バッチ起動失敗
		        asFoodChangeLayer_ShowMessage("処理が失敗しました。<br><br>レシピデータは登録されましたが、メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
		        break;
			case 'data_none':	// 検索データ無し
				asFoodChangeLayer_ShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
			    asFoodChangeLayer_ShowMessage("レシピデータの更新が完了しました。<br><br>原価更新中です。<br>更新対象のメニュー数によっては時間を要す場合があります。<br>※画面を閉じても原価更新処理は続行されます。");
				
				if($("#hidMeisaiPhase").val() == '<%=P_CON_SHORI_MODE_MEISAIPHASE_TANITU%>'){
					var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
					var xPage = $("#selMenuMeisai_Page").val();
					$("#hidPageHoukou").val(1);
					$("#hidRecNum").val(xDispMaxCnt * (xPage - 2));
				
					//WK更新フラグ
					$("#hidWkUpdAfterUpdFlg").val(2);
					<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
						afMeisaiProcess(<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
					<%else%>
						afMeisaiHanseihinProcess(<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
					<%end if%>
				}
				break;
		}
	} else {
		// ajaxエラー
		asFoodChangeLayer_ShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idRecipeChangeLayer").html(text);
		$("#idRecipeChangeLayer").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(2);	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
}

//=======================================================================
//  機能概要      : 食材変更レイヤーメッセージ表示
//=======================================================================
function asFoodChangeLayer_ShowMessage(message){
	$("#divFoodChangeLayer_Settei").html('');
	$("#cellFoodChangeLayer_Message").html(message);
	$("#divFoodChangeLayer_Message").show();
}

<%
'************************************************************************
'*	JS関数名    : asRecipeLayerOpen
'*	機能概要    : レシピ設定レイヤ表示
'*	引数        : vMenuCd                   :ﾒﾆｭｰCD
'*	            : vRecipeSetteiTani         :初期表示レシピ設定単位
'*	            : vMenuSiyoFlg              :ﾒﾆｭｰ使用ﾌﾗｸﾞ 0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮)
'*	            : vPhase                    :処理モード (「tmf310RecipeLayer_write_const.asp」の「P_CON_TMF310_LAYER_SHORI_MODE_*」参照
'*	            : vLogName                  :画面ログ名称
'*	            : vSyoriTime                :システム時間
'*	            : vSelGyotaiCd              :選択業態CD
'*	            : vSelTenpo                 :選択店舗INDEX
'*	            : vMenuPhase                :ﾚｼﾋﾟﾌｪｰｽﾞ(0:ﾒﾆｭｰﾚｼﾋﾟ 1:半製品ﾚｼﾋﾟ)
'*	            : vHanseihinRecipeTani      :半製品レシピ単位(0:企業 1:店舗)
'*	            : vKitenbi                  :基点日
'*	            : vGetsudoTo                :月度
'*	            : vTaisyobi                 :対象日
'*	            : vGyotaiTenpoTransitionFlg :業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
'*	            : vMenuMeisai_DisplayCount  :表示件数
'*	            : vZeiHyojiKbn              :税表示区分
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asRecipeLayerOpen(vMenuCd,vRecipeSetteiTani,vMenuSiyoFlg
    , vPhase, vLogName, vSyoriTime, vSelGyotaiCd, vSelTenpo, vMenuPhase
    , vHanseihinRecipeTani, vKitenbi, vGetsudoTo, vTaisyobi, vGyotaiTenpoTransitionFlg, vMenuMeisai_DisplayCount, vZeiHyojiKbn){

    var xParameter = {
        MenuCd                    : vMenuCd
        ,RecipeSetteiTani         : vRecipeSetteiTani
        ,MenuSiyoFlg              : vMenuSiyoFlg
        ,Phase                    : vPhase
        ,LogName                  : vLogName
        ,SyoriTime                : vSyoriTime
        ,SelGyotaiCd              : vSelGyotaiCd
        ,SelTenpo                 : vSelTenpo
        ,MenuPhase                : vMenuPhase
        ,HanseihinRecipeTani      : vHanseihinRecipeTani
        ,Kitenbi                  : vKitenbi
        ,GetsudoTo                : vGetsudoTo
        ,Taisyobi                 : vTaisyobi
        ,GyotaiTenpoTransitionFlg : vGyotaiTenpoTransitionFlg
        ,MenuMeisai_DisplayCount  : vMenuMeisai_DisplayCount
        ,ZeiHyojiKbn              : vZeiHyojiKbn
    }

    asTMF310LayerMeisaiRecipeSearch_PreProcess(xParameter)

} 
// -->
</script>
<%
End Sub
%>