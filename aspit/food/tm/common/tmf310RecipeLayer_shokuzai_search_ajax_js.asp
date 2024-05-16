<!-- tmf310RecipeLayer_shokuzai_search_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: tmf310RecipeLayer_shokuzai_search_ajax_js.asp
'*  機能概要	: 食材検索javascript
'*  備考		: ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************

Sub asTMF310LayerCreateJavascriptHtml_MeisaiSyokuzai()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_MeisaiSyokuzai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'
'************************************************************************
'*  JS関数名    : afTMF310LayerSelSyokuzai
'*  機能概要    : 食材追加
'*  引数        : vIdx : 食材明細のインデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'************************************************************************
%>
function afTMF310LayerSelSyokuzai(vIdx){
	//0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	switch ($("#hidTMF310LayerHyojiKbn").val()) {
		case '<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_SYOKUZAISITEI%>':
		//食材指定変更
		    asTMF310LayerSetSyokuzaiShitei(vIdx);
			break;
		case '<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_RECIPE%>':
		//ﾚｼﾋﾟ食材指定
            asTMF310LayerUpdateTankaAndAddSyokuzai(vIdx);
			break;
		case '<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE%>':
		//食材変更変更前
		    asTMF310LayerSetSyokuzaiChange(0,vIdx);
			break;
		case '<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER%>':
		//食材変更変更後
		    asTMF310LayerSetSyokuzaiChange(1,vIdx);
			break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerUpdateTankaAndAddSyokuzai
'*  機能概要    : 食材の単価を更新後食材追加
'*  引数        : vIdx : 食材明細のインデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・新規作成 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerUpdateTankaAndAddSyokuzai(vIdx) {
    var xDataMap = {
         strLogName     : "<%=agstrLogName%>"
        ,strSyokuzaiCd  : $("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val()
        ,strTanka       : $("#hidTMF310LayerSyokuzaiSearchTanka" + vIdx).val()
        ,lngHanseihinKbn: $("#hidTMF310LayerSyokuzaiSearchHanseihinKbn" + vIdx).val()
        ,intZeiHyojiKbn : $("#hidTMF310LayerSyokuzaiSearchZeiHyojiKbn").val()
        ,strNewReserveDay : $("#hidTMF310LayerSyokuzaiSearchNewStartDate").val()
        ,lngNewOldKbn   : $("#hidTMF310LayerNewOldKbn").val()
    };
	console.log($("#hidTMF310LayerSyokuzaiSearchNewStartDate").val());
    if ($("#hidTMF310LayerWindowKbn").val() == "0") {
        xDataMap["lngKigyoCd"] = window.opener.$("#hidTMF310LayerSelKigyoCd").val();
        xDataMap["lngGyotaiCd"] = window.opener.$("#hidTMF310LayerSelGyotaiCd").val();
        xDataMap["lngTenpo"] = window.opener.$("#hidTMF310LayerSelTenpoCd").val();
        xDataMap["strTargetDate"] = window.opener.$("#hidTMF310LayerTaisyobi").val();
        xDataMap["lngGyoTenFlg"] = window.opener.$("#hidTMF310LayerGyotaiTenpoTransitionFlg").val();
        xDataMap["blnDebugMode"] = window.opener.$("#hidTMF310LayerDebugMode").val();
    } else {
        xDataMap["lngKigyoCd"] = $("#hidTMF310LayerSelKigyoCd").val();
        xDataMap["lngGyotaiCd"] = $("#hidTMF310LayerSelGyotaiCd").val();
        xDataMap["lngTenpo"] = $("#hidTMF310LayerSelTenpoCd").val();
        xDataMap["strTargetDate"] = $("#hidTMF310LayerTaisyobi").val();
        xDataMap["lngGyoTenFlg"] = $("#hidTMF310LayerGyotaiTenpoTransitionFlg").val();
        xDataMap["blnDebugMode"] = $("#hidTMF310LayerDebugMode").val();
    }
    csConsoleLog(xDataMap, "asTMF310LayerUpdateTankaAndAddSyokuzai");
    csAspitAjax({
         name       : "asTMF310LayerUpdateTankaAndAddSyokuzai"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_shokuzai_updateTanka_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(data, textStatus, jqXHR) { // 正常系処理
            $("#hidTMF310LayerSyokuzaiSearchTanka" + vIdx).val(data);
            asTMF310LayerAddSyokuzai(vIdx);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            <%If agblnDebugMode Then%>
            asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
            <%End If%>
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerAddSyokuzai
'*  機能概要    : 食材追加
'*  引数        : vIdx : 食材明細のインデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerAddSyokuzai(vIdx) {
	var xKaisu;
	var xHtml
	var xAddHtml = "";
	var xParentFlg = $("#hidTMF310LayerWindowKbn").val() -0;

	var xNewOldKbn = $("#hidTMF310LayerNewOldKbn").val();
	var xFirstSecondKbn = $("#hidTMF310LayerFirstSecondKbn").val();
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
	

	if(xParentFlg == 0){
		//チェックした部分を選択済に変更
	    $("#checkSyokuzai" + vIdx).css("display", "none");
		//追加する行数
		xKaisu = (window.opener.$("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val() -0);
		xHtml = window.opener.$("#divTMF310Layer" + xParamNm + "RecipeMeisai").html();
	}else{
		//追加する行数
		xKaisu = ($("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val() -0);
		xHtml = $("#divTMF310Layer" + xParamNm + "RecipeMeisai").html();	
	}
	
	xAddHtml = asTMF310LayerAddSyokuzaiRow(0,xParentFlg,xNewOldKbn,xFirstSecondKbn,vIdx,xParamNm,xKaisu);

	if(xParentFlg == 0){
		window.opener.$("#divTMF310Layer" + xParamNm + "RecipeMeisai").html(xHtml + xAddHtml);
		window.opener.$("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val(xKaisu +1);
		
		//レシピ設定画面 入力判断
		window.opener.$('#hidTMF310LayerInputMeisaiModify').val('true');
		
		window.opener.csSetPopupSize();
	}else{
		$("#hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd").val('');
		$("#divTMF310Layer" + xParamNm + "RecipeMeisai").html(xHtml + xAddHtml);
		$("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val(xKaisu +1);
		
		//レシピ設定画面 入力判断
		$('#hidTMF310LayerInputMeisaiModify').val('true');
	}
	
}
<%
'************************************************************************
'*  関数名      : function asTMF310LayerSetSyokuzaiShitei() 
'*  機能概要    : 初期検索画面へ選択内容を出力する
'*  引数        : vIdx 食材明細のインデックス
'*  備考        : なし
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerSetSyokuzaiShitei(vIdx) {

    var xSyokuzaiCd = $("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val();
    var xSyokuzaiNm = $("#hidTMF310LayerSyokuzaiSearchSyokuzaiNm" + vIdx).val();
	
	$("#hidTMF310LayerSyokuzaiShiteiCd").val(xSyokuzaiCd);
	$("#spanTMF310LayerSyokuzaiShitei").html(xSyokuzaiCd + "：" + xSyokuzaiNm);
	cfClosePopup();
}
<%
'************************************************************************
'*  関数名      : function asTMF310LayerSetSyokuzaiChange() 
'*  機能概要    : 食材変更画面へ選択内容を出力する
'*  引数        : vBeforeAfterFlg 0:変更前 or 1:変更後 に反映
'*              : vIdx 食材明細のインデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerSetSyokuzaiChange(vBeforeAfterFlg,vIdx) {
	var xDispNm
	var xOtherDispNm
	
	if(vBeforeAfterFlg == 0){
		xDispNm 		= "Before";
		xOtherDispNm 	= "After"
	}else{
		xDispNm 		= "After";
		xOtherDispNm 	= "Before"
	}
	
	if($("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val() -0 == $("#hidTMF310Layer" + xOtherDispNm + "SyokuzaiCd").val() -0){
		alert("同一食材です。");
		return false;
		
	}

	$("#spanTMF310Layer" + xDispNm + "SyokuzaiCd").html($("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val());
	$("#hidTMF310Layer" + xDispNm + "SyokuzaiCd").val($("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val());
	$("#spanTMF310Layer" + xDispNm + "SyokuzaiNm").html($("#hidTMF310LayerSyokuzaiSearchSyokuzaiNm" + vIdx).val());
	$("#spanTMF310Layer" + xDispNm + "ShiiresakiNm").html($("#hidTMF310LayerSyokuzaiSearchShiiresakiNm" + vIdx).val());
	$("#spanTMF310Layer" + xDispNm + "Tyoritani").html($("#hidTMF310LayerSyokuzaiSearchTyoritani" + vIdx).val());
	$("#hidTMF310Layer" + xDispNm + "TyoritaniCd").val($("#hidTMF310LayerSyokuzaiSearchTyoritaniCd" + vIdx).val());
	$("#spanTMF310Layer" + xDispNm + "Tanka").html($("#hidTMF310LayerSyokuzaiSearchTanka" + vIdx).val());
	$("#spanTMF310Layer" + xDispNm + "ShiiresakiNm").html($("#hidTMF310LayerSyokuzaiSearchShiiresakiNm" + vIdx).val());
	
	//調理単位 背景色変更処理
	if($("#hidTMF310Layer" + xOtherDispNm + "TyoritaniCd").val() != ""){
	    if($("#hidTMF310LayerSyokuzaiSearchTyoritaniCd" + vIdx).val() -0 != $("#hidTMF310Layer" + xOtherDispNm + "TyoritaniCd").val() -0){
			$("#henkogosyokuzaiTyoritaniTd1").removeClass("cell_field_odd").addClass("cell_field_tyoritanihenko");
		}else{
			$("#henkogosyokuzaiTyoritaniTd1").removeClass("cell_field_tyoritanihenko").addClass("cell_field_odd");
		}
	}else{
		$("#henkogosyokuzaiTyoritaniTd1").removeClass("cell_field_tyoritanihenko").addClass("cell_field_odd");
	}
	
	asChangeLayerSyokuzaiChange();
}
// -->
</script>
<%
End Sub
%>
