<!-- syokuzai_common_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_SyokuzaiSearchCommon()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_SyokuzaiSearchCommon()
'*  機能概要    : 食材検索で必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************

	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(True, apblnConst_DebugMode)
	
%>
<script type="text/javascript">
<!--
history.forward();

<%
'************************************************************************
'*	JS関数名    : asRdoChangeSearch
'*	機能概要    : コード・検索指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asRdoChangeSearch(xPhase) {
	var xTaisyo
	var xSearchCodeMethod 
	switch (xPhase) {
		case 0:
			xTaisyo = "Menu";
			break;
		case 1:
			xTaisyo = "Syokuzai";
			break;
		case 2:
			xTaisyo = "SyokuzaiSearch";
			break;
	}
	xSearchCodeMethod = $("input[name=rdo" + xTaisyo + "Code]:checked").val();

	switch (xSearchCodeMethod) {
	case "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>":
	case "<%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>":
		//値指定 or 前方一致
		$("#txt" + xTaisyo + "CodeFrom").removeAttr("disabled");
		$("#txt" + xTaisyo + "CodeTo").attr("disabled", "disabled");
		$("#txt" + xTaisyo + "Code").attr("disabled", "disabled");
		$("#txt" + xTaisyo + "CodeFrom").removeClass("txtDisabled");
		$("#txt" + xTaisyo + "CodeTo").addClass("txtDisabled");
		$("#txt" + xTaisyo + "Code").addClass("txtDisabled");
		$("#id" + xTaisyo + "CodeTextArea").hide();
		$("#id" + xTaisyo + "CodeTextFrom").show();
		asCodeChange(0,"txt" + xTaisyo + "Code_To");
		break;
	case "<%=P_CON_SEARCH_KUBUN_CODE_MULTI%>":
		//複数指定
		$("#txt" + xTaisyo + "CodeFrom").attr("disabled", "disabled");
		$("#txt" + xTaisyo + "CodeTo").attr("disabled", "disabled");
		$("#txt" + xTaisyo + "Code").removeAttr("disabled");
		$("#txt" + xTaisyo + "CodeFrom").addClass("txtDisabled");
		$("#txt" + xTaisyo + "CodeTo").addClass("txtDisabled");
		$("#txt" + xTaisyo + "Code").removeClass("txtDisabled");
		$("#id" + xTaisyo + "CodeTextFrom").hide();
		$("#id" + xTaisyo + "CodeTextArea").show();
		asCodeChange(0,"txt" + xTaisyo + "Code_To");
		break;
	case "<%=P_CON_SEARCH_KUBUN_CODE_RANGE%>":
		//範囲指定
		$("#txt" + xTaisyo + "CodeFrom").removeAttr("disabled");
		$("#txt" + xTaisyo + "CodeTo").removeAttr("disabled");
		$("#txt" + xTaisyo + "Code").attr("disabled", "disabled");
		$("#txt" + xTaisyo + "CodeFrom").removeClass("txtDisabled");
		$("#txt" + xTaisyo + "CodeTo").removeClass("txtDisabled");
		$("#txt" + xTaisyo + "Code").addClass("txtDisabled");
		$("#id" + xTaisyo + "CodeTextArea").hide();
		$("#id" + xTaisyo + "CodeTextFrom").show();
		asCodeChange(1,"txt" + xTaisyo + "Code_To");
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asCodeChange
'*	機能概要    : ﾒﾆｭｰCD/食材CDのdisabled制御解除
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asCodeChange(jFlg, jtxtNm){

	if (jFlg == 0) {
	//値選択
		$("#" + jtxtNm).attr("disabled","disabled");
		$("#" + jtxtNm).addClass("txtDisabled");
		$("#" + jtxtNm).val('');
	} else {
	//
	//範囲選択
		$("#" + jtxtNm).removeAttr("disabled");
		$("#" + jtxtNm).removeClass("txtDisabled");
	}	
		
}

<%
'************************************************************************
'*	JS関数名    : asAddSyokuzaiRow
'*	機能概要    : 選択食材行追加
'*	引数        : xPhase 			0:食材設定より追加 1:共通ﾚｼﾋﾟ情報より追加
'*	            : xParentFlg 		0:ポップアップ 1:レイヤ
'*	            : xNewOldKbn 		0:共通 2:新
'*	            : xFirstSecondKbn 	1:第一ﾚｼﾋﾟ 2:第二ﾚｼﾋﾟ
'*	            : xIdx 				追加元行
'*	            : xParamNm 			追加行名称(CommonFirst など)
'*	            : xKaisu 			追加行
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'************************************************************************
%>
function asAddSyokuzaiRow(xPhase,xParentFlg,xNewOldKbn,xFirstSecondKbn,xIdx,xParamNm,xKaisu){
	
	var xSyokuzaiCd = "";
	var xSyokuzaiNm = "";
	var xKikaku 	= "";
	var xTyoriTani  = "";
	var xTanka 		= "";
	var xCalory 	= "";
	var xCount 		= 0 ;
	var xSuryo 		= "";
	var xKingaku 	= "";
	var xSumCalory  = "";
	var xHattyuCtrl = "";
	var xAddHtml;
	var xTankaDisp  = "";
	var xCaloryDisp = "";
	
	
	
	if(xPhase == 0){
		xSyokuzaiCd = $("#hidSyokuzaiSearchSyokuzaiCd" + xIdx).val();
		xSyokuzaiNm = $("#hidSyokuzaiSearchSyokuzaiNm" + xIdx).val();
		xKikaku = $("#hidSyokuzaiSearchKikaku" + xIdx).val();
		xTyoriTani = $("#hidSyokuzaiSearchTyoritani" + xIdx).val();
		xTanka = $("#hidSyokuzaiSearchTanka" + xIdx).val();
		xCalory = $("#hidSyokuzaiSearchCalory" + xIdx).val();
		
	}else{
		var xFirstSecondNm
		
		if(xFirstSecondKbn == 1){
			xFirstSecondNm = "First";
		}else{
			xFirstSecondNm = "Second";
		}
		xSyokuzaiCd = $("#hidCommon" + xFirstSecondNm + "RecipeSyokuzaiCd" + xIdx).val();
		xSyokuzaiNm = $("#hidCommon" + xFirstSecondNm + "RecipeSyokuzaiNm" + xIdx).val();
		xKikaku 	= $("#hidCommon" + xFirstSecondNm + "RecipeKikaku" + xIdx).val();
		xTyoriTani  = $("#hidCommon" + xFirstSecondNm + "RecipeTyoritani" + xIdx).val();
		xTanka 		= $("#hidCommon" + xFirstSecondNm + "RecipeTanka" + xIdx).val();
		xCalory 	= $("#hidCommon" + xFirstSecondNm + "RecipeCalory" + xIdx).val();
		xSuryo 		= $("#txtCommon" + xFirstSecondNm + "RecipeSuryo" + xIdx).val();
		xKingaku 	= csRoundNumber(xSuryo * xTanka * 100, 1, 1)/100;
		xSumCalory  = csRoundNumber(xSuryo * xCalory * 100, 1, 1)/100;
		if ($("#chkCommon" + xFirstSecondNm + "RecipeHattyuCtrl" + xIdx).attr("checked")){
			xHattyuCtrl = "checked='checked'"
		}
	}
	
	xTankaDisp  = cfChgNumToStr((csRoundNumber(xTanka * 100, 1, 1)/100).toFixed(2));

	
	xAddHtml = "<div id=div" + xParamNm + "RecipeData" + xKaisu + " style='display:block;'><table width=100% align=center class= cell_noborder>"
	xAddHtml = xAddHtml + "<tr><td style='width:110px;' class='cell_field_odd cell_right'>" + xSyokuzaiCd + "</td><td style='width:200px;' class=cell_field_odd>" + xSyokuzaiNm
	if(xKikaku != ''){
	    xAddHtml = xAddHtml + "【" + xKikaku + "】"
	}
	xAddHtml = xAddHtml + "</td>"
	xAddHtml = xAddHtml + "<td style='width:75px;' class='cell_field_odd'><input type=text style=width:100%;text-align:right;word-break:break-all; name=txt" + xParamNm + "RecipeSuryo" + xKaisu + " id=txt" + xParamNm + "RecipeSuryo" + xKaisu + " onBlur=asMathKingaku(" + xKaisu + "," + xNewOldKbn + "," + xFirstSecondKbn + ") value=" + xSuryo +"></td>"
	xAddHtml = xAddHtml + "<td style='width:40px;' class='cell_field_odd cell_center' style='word-break:break-all;'>" + xTyoriTani + "</td>"
	xAddHtml = xAddHtml + "<td style='width:60px;' class='cell_field_odd cell_right' style='word-break:break-all;'>"  + xTankaDisp + "</td>"
	xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_right' style='word-break:break-all;'><span id=span" + xParamNm + "RecipeKingaku" + xKaisu + ">" + xKingaku + "</span></td>"
	xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_right' style='word-break:break-all;'><span id=span" + xParamNm + "RecipeSumCalory" + xKaisu + ">" + xSumCalory + "</span></td>"
	xAddHtml = xAddHtml + "<td style='width:30px;' class='cell_field_odd cell_center'><input type=checkbox id=chk" + xParamNm + "RecipeHattyuCtrl" + xKaisu + " " + xHattyuCtrl + "></td>"
	xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_center'><img src=<% = G_CON_IMG_BTN_SUB_DELETE2 %> id=imgSubSearch alt=削除 class='img_center img_button' onclick=asDelSyokuzai(" + xKaisu + "," + xNewOldKbn + "," + xFirstSecondKbn + "); /></td>"
	xAddHtml = xAddHtml + "</tr></table>"
	xAddHtml = xAddHtml + "<div id=div" + xParamNm + "RecipeDataHidden" + xKaisu + " style='display:none;'>"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeSyokuzaiCd" + xKaisu + " name=hid" + xParamNm + "RecipeSyokuzaiCd value=" + xSyokuzaiCd + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeSyokuzaiNm" + xKaisu + " name=hid" + xParamNm + "RecipeSyokuzaiNm value=" + xSyokuzaiNm + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeKikaku" + xKaisu + " name=hid" + xParamNm + "RecipeKikaku value=" + xKikaku + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeTyoritani" + xKaisu + " name=hid" + xParamNm + "RecipeTyoritani value=" + xTyoriTani + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeTanka" + xKaisu + " name=hid" + xParamNm + "RecipeTanka value=" + xTanka + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeKingaku" + xKaisu + " name=hid" + xParamNm + "RecipeKingaku value=" + xKingaku + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeCalory" + xKaisu + " name=hid" + xParamNm + "RecipeCalory value=" + xCalory + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeSumCalory" + xKaisu + " name=hid" + xParamNm + "RecipeSumCalory value=" + xSumCalory + ">"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeHattyuKbn" + xKaisu + " name=hid" + xParamNm + "RecipeHattyuKbn value=0>"
	xAddHtml = xAddHtml + "</div></div>"
	xAddHtml = xAddHtml + "<input type=hidden id=hid" + xParamNm + "RecipeDelFlg" + xKaisu + " name=hid" + xParamNm + "RecipeDelFlg value=0>"
	
	return xAddHtml;
}
// -->
</script>
<%
End Sub
%>
