<!-- syokuzai_ajax_search_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiSyokuzai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiSyokuzai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考		: ★★★「Rev 17.1.11」よりメニューレシピ設定レイヤでは『tmf310RecipeLayer_shokuzai_search_ajax_js.asp』を使用しています★★★
'*      		: ★★★レシピ設定レイヤ以外での食材検索ではこのファイルが使用されています★★★
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'************************************************************************
%>

<script type="text/javascript">
<!--
function afSelSyokuzai(xIdx){
	//0:食材指定変更 1:ﾚｼﾋﾟ食材指定 2:初期検索食材指定
	switch ($("#hidHyojiKbn").val()) {
		case '<%=P_CON_SYOKUZAI_POP_HYOJIKBN_SYOKUZAISITEI%>':
		//食材指定変更
			asSetSyokuzaiShitei(xIdx);
			break;
		case '<%=P_CON_SYOKUZAI_POP_HYOJIKBN_RECIPE%>':
		//ﾚｼﾋﾟ食材指定
			asAddSyokuzai(xIdx);
			break;
		case '<%=P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE%>':
		//食材変更変更前
			asSetSyokuzaiChange(0,xIdx);
			break;
		case '<%=P_CON_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER%>':
		//食材変更変更後
			asSetSyokuzaiChange(1,xIdx);
			break;
	}
}
function asAddSyokuzai(xIdx) {
	var xKaisu;
	var xHtml
	var xAddHtml = "";
	var xParentFlg = $("#hidWindowKbn").val() -0;

	var xNewOldKbn = $("#hidNewOldKbn").val();
	var xFirstSecondKbn = $("#hidFirstSecondKbn").val();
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
		$("#checkSyokuzai" + xIdx).css("display", "none");
		//追加する行数
		xKaisu = (window.opener.$("#hid" + xParamNm + "RecipeAddKaisu").val() -0);
		xHtml = window.opener.$("#div" + xParamNm + "RecipeMeisai").html();
	}else{
		//追加する行数
		xKaisu = ($("#hid" + xParamNm + "RecipeAddKaisu").val() -0);
		xHtml = $("#div" + xParamNm + "RecipeMeisai").html();	
	}
	
	xAddHtml = asAddSyokuzaiRow(0,xParentFlg,xNewOldKbn,xFirstSecondKbn,xIdx,xParamNm,xKaisu);

	if(xParentFlg == 0){
		window.opener.$("#div" + xParamNm + "RecipeMeisai").html(xHtml + xAddHtml);
		window.opener.$("#hid" + xParamNm + "RecipeAddKaisu").val(xKaisu +1);
		
		//レシピ設定画面 入力判断
		window.opener.$('#hidInputMeisaiModify').val('true');
		
		window.opener.csSetPopupSize();
	}else{
		$("#hid" + xParamNm + "SearchSyokuzaiCd").val('');
		$("#div" + xParamNm + "RecipeMeisai").html(xHtml + xAddHtml);
		$("#hid" + xParamNm + "RecipeAddKaisu").val(xKaisu +1);
		
		//レシピ設定画面 入力判断
		$('#hidInputMeisaiModify').val('true');
	}
	
}
<%
'************************************************************************
'*  関数名      : function asSetSyokuzaiShitei() 
'*  機能概要    : 初期検索画面へ選択内容を出力する
'*  引数        : xIdx 食材明細のインデックス
'*  備考        : なし
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSetSyokuzaiShitei(xIdx) {

var xSyokuzaiCd = $("#hidSyokuzaiSearchSyokuzaiCd" + xIdx).val();
var xSyokuzaiNm = $("#hidSyokuzaiSearchSyokuzaiNm" + xIdx).val();
	
	$("#hidSyokuzaiShiteiCd").val(xSyokuzaiCd);
	$("#spanSyokuzaiShitei").html(xSyokuzaiCd + "：" + xSyokuzaiNm);
	cfClosePopup();
}
<%
'************************************************************************
'*  関数名      : function asSetSyokuzaiChange() 
'*  機能概要    : 食材変更画面へ選択内容を出力する
'*  引数        : xBeforeAfterFlg 0:変更前 or 1:変更後 に反映
'*  備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSetSyokuzaiChange(xBeforeAfterFlg,xIdx) {
	var xDispNm
	var xOtherDispNm
	
	if(xBeforeAfterFlg == 0){
		xDispNm 		= "Before";
		xOtherDispNm 	= "After"
	}else{
		xDispNm 		= "After";
		xOtherDispNm 	= "Before"
	}
	
	if($("#hidSyokuzaiSearchSyokuzaiCd" + xIdx).val() -0 == $("#hid" + xOtherDispNm + "SyokuzaiCd").val() -0){
		alert("同一食材です。");
		return false;
		
	}

	$("#span" + xDispNm + "SyokuzaiCd").html($("#hidSyokuzaiSearchSyokuzaiCd" + xIdx).val());
	$("#hid" + xDispNm + "SyokuzaiCd").val($("#hidSyokuzaiSearchSyokuzaiCd" + xIdx).val());
	$("#span" + xDispNm + "SyokuzaiNm").html($("#hidSyokuzaiSearchSyokuzaiNm" + xIdx).val());
	$("#span" + xDispNm + "ShiiresakiNm").html($("#hidSyokuzaiSearchShiiresakiNm" + xIdx).val());
	$("#span" + xDispNm + "Tyoritani").html($("#hidSyokuzaiSearchTyoritani" + xIdx).val());
	$("#hid" + xDispNm + "TyoritaniCd").val($("#hidSyokuzaiSearchTyoritaniCd" + xIdx).val());
	$("#span" + xDispNm + "Tanka").html($("#hidSyokuzaiSearchTanka" + xIdx).val());
	$("#span" + xDispNm + "ShiiresakiNm").html($("#hidSyokuzaiSearchShiiresakiNm" + xIdx).val());
	
	//調理単位 背景色変更処理
	if($("#hid" + xOtherDispNm + "TyoritaniCd").val() != ""){
		if($("#hidSyokuzaiSearchTyoritaniCd" + xIdx).val() -0 != $("#hid" + xOtherDispNm + "TyoritaniCd").val() -0){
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
