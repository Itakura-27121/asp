<!-- tmf310RecipeLayer_write_common_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_write_common_js.asp
'*  機能概要    : 食材検索で必要なJavascriptの読込制御
'*  備考        : ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'*              : Rev 22.1.21  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

Sub asTMF310LayerCreateJavascriptHtml_SyokuzaiSearchCommon()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_SyokuzaiSearchCommon()
'*  機能概要    : 食材検索で必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 Enter検索が効かないバグの対応 by 吉村
'************************************************************************

	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(True, agblnDebugMode)
	
%>
<script type="text/javascript">
<!--
history.forward();

<%
'************************************************************************
'*	JS関数名    : asTMF310LayerRdoChangeSearch
'*	機能概要    : コード・検索指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerRdoChangeSearch(xPhase) {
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
	case "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE%>":
	case "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_FORWARD%>":
		//値指定 or 前方一致
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").removeAttr("disabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").prop("disabled", true);
	    $("#txtTMF310Layer" + xTaisyo + "Code").prop("disabled", true);
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").removeClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").addClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "Code").addClass("txtDisabled");
	    $("#idTMF310Layer" + xTaisyo + "CodeTextArea").hide();
	    $("#idTMF310Layer" + xTaisyo + "CodeTextFrom").show();
	    asTMF310LayerCodeChange(0,"txtTMF310Layer" + xTaisyo + "Code_To");
		break;
	case "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_MULTI%>":
		//複数指定
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").prop("disabled", true);
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").prop("disabled", true);
	    $("#txtTMF310Layer" + xTaisyo + "Code").removeAttr("disabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").addClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").addClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "Code").removeClass("txtDisabled");
	    $("#idTMF310Layer" + xTaisyo + "CodeTextFrom").hide();
	    $("#idTMF310Layer" + xTaisyo + "CodeTextArea").show();
	    asTMF310LayerCodeChange(0,"txtTMF310Layer" + xTaisyo + "Code_To");
		break;
	case "<%=P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_RANGE%>":
		//範囲指定
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").removeAttr("disabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").removeAttr("disabled");
	    $("#txtTMF310Layer" + xTaisyo + "Code").prop("disabled", true);
	    $("#txtTMF310Layer" + xTaisyo + "CodeFrom").removeClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "CodeTo").removeClass("txtDisabled");
	    $("#txtTMF310Layer" + xTaisyo + "Code").addClass("txtDisabled");
	    $("#idTMF310Layer" + xTaisyo + "CodeTextArea").hide();
	    $("#idTMF310Layer" + xTaisyo + "CodeTextFrom").show();
	    asTMF310LayerCodeChange(1,"txtTMF310Layer" + xTaisyo + "Code_To");
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asTMF310LayerCodeChange
'*	機能概要    : ﾒﾆｭｰCD/食材CDのdisabled制御解除
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerCodeChange(jFlg, jtxtNm){

	if (jFlg == 0) {
	//値選択
		$("#" + jtxtNm).prop("disabled", true);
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
'*	JS関数名    : asTMF310LayerChangeMenuHedderDisplay
'*	機能概要    : ﾒﾆｭｰﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerChangeMenuHedderDisplay(){
    if (document.getElementById('divTMF310LayerMenuInfo').style.display == 'none'){
        //表示させる
        asSetHedderDisplay(1);
    }else{
        //非表示にする
        asSetHedderDisplay(0);
    }
}

<%
'************************************************************************
'*	JS関数名    : asTMF310LayerSetHedderDisplay
'*	機能概要    : 明細部ﾒｯﾀﾞｰ表示･非表示切替
'*	引数        : vFlg : 表示ﾌﾗｸﾞ
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerSetHedderDisplay(vFlg){
    switch(vFlg){
        case 0:
            $("#divTMF310LayerMenuInfo").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerMenuHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 1:
            $("#divTMF310LayerMenuInfo").show();
            //画像はOPENの画像に
            $("#idTMF310LayerMenuHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
        case 2:
            $("#divTMF310LayerCommonRecipe").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 3:
            $("#divTMF310LayerCommonRecipe").show();
            //画像はOPENの画像に
            $("#idTMF310LayerCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
        case 4:
            $("#divTMF310LayerNewRecipe").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 5:
            $("#divTMF310LayerNewRecipe").show();
            //画像はOPENの画像に
            $("#idTMF310LayerNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
    }
}
// -->
</script>
<%
End Sub

Sub asTMF310LayerCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_SyokuzaiSearchCommon()
'*  機能概要    : 食材検索で必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************

%>
<script type="text/javascript">
<!--

history.forward();

// Ajaxエンコーディング用Javascriptの読み込み

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowLayer(xLayerId) {
    cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
<%
'************************************************************************
'*  JS関数名    : afTMF310LayerShowLayerSecond
'*  機能概要    : Secondレイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowLayerSecond(xLayerId) {
    cfOpenPopupSecond(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
    
<%
'************************************************************************
'*  JS関数名    : afTMF310LayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : xMsg : メッセージ内容
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowMessage(xMsg) {
    $("#spanTMF310LayerJyokenMessage").html(xMsg);
    $("#idTMF310LayerCommonMessageBlock").show();
    // ajaxWait画像を非表示に
    afAjaxWaitHide();
}
    
<%
'************************************************************************
'*  JS関数名    : afTMF310LayerSubLayerShowMessage
'*  機能概要    : サブレイヤーに指定メッセージを表示する
'*  引数        : xMsg : メッセージ内容
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerSubLayerShowMessage(xMsg) {
    $("#spanSubLayerMessage").html(xMsg);
    $("#idSubLayerMessageBlock").show();
    $("#idSubLayerMessageFrame").show();
}
    
<%
'************************************************************************
'*  JS関数名    : aTMF310LayerfCommonLayerShowMessage
'*  機能概要    : 各サブレイヤーに指定メッセージを表示する
'*  引数        : xMsg : メッセージ内容
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function aTMF310LayerfCommonLayerShowMessage(xLayer,xTitle,xMsg) {
    $("#Sub" + xLayer + "LayerMessageTitle").html(xTitle);
    $("#spanSub" + xLayer + "LayerMessage").html(xMsg);
    $("#idSub" + xLayer + "LayerMessageBlock").show();
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerSyokuzaiSearchLayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
// サブレイヤーに指定メッセージを表示する
function afTMF310LayerSyokuzaiLayerShowMessage(xMsg) {
    $("#spanSyokuzaiSearchLayerMessage").html(xMsg);
    $("#idSyokuzaiSearchLayerMessageBlock").show();
}
<%
'************************************************************************
'*	JS関数名    : asTMF310LayerDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(agblnDebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*	備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerDebugShowMap(vMap) {
    <% If agblnDebugMode Then %>
        try{
            var xKey;
    var xMsg = "{\n  ";
    var xFlg = true;
    for (xKey in vMap) {
        if (xFlg) {
            xMsg += xKey + " : " + vMap[xKey]
            xFlg = false;
        } else {
            xMsg += "\n, " + xKey + " : " + vMap[xKey]
        }
    }
    xMsg += "\n}"
    alert(xMsg);
} catch(e) {
}
<% End If %>
}

<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerGetCookieWithDefault
'*  機能概要    : クッキー取得処理
'*  引数        : vKey     : クッキー取得項目名
'*              : vDefault : ﾃﾞﾌｫﾙﾄ値
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerGetCookieWithDefault(vKey, vDefault) {
    var xValue = csGetCookie(vKey);
    return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}


// -->
</script>
<%
    Call asTMF310LayerCreateJavascriptHtml_asAddSyokuzaiRow()
End Sub



Sub asTMF310LayerCreateJavascriptHtml_asAddSyokuzaiRow()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_asAddSyokuzaiRow()
'*  機能概要    : 選択食材行追加関数の読み込み
'*  引数        : 無し
'*  備考        : ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成・Enter検索が効かないバグの対応 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerAddSyokuzaiRow
'*  機能概要    : 選択食材行追加
'*  引数        : vPhase            0:食材設定より追加 1:共通ﾚｼﾋﾟ情報より追加
'*              : vParentFlg        0:ポップアップ 1:レイヤ
'*              : vNewOldKbn        0:共通 2:新
'*              : vFirstSecondKbn   1:第一ﾚｼﾋﾟ 2:第二ﾚｼﾋﾟ
'*              : vIdx              追加元行
'*              : vParamNm          追加行名称(CommonFirst など)
'*              : vKaisu            追加行
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 22.1.21  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function asTMF310LayerAddSyokuzaiRow(vPhase,vParentFlg,vNewOldKbn,vFirstSecondKbn,vIdx,vParamNm,vKaisu){
	
    var xSyokuzaiCd = "";
    var xSyokuzaiNm = "";
    var xKikaku 	= "";
    var xTyoriTani  = "";
    var xTanka 		= "";
    var xHaikiRate 	= "";
    var xCalory 	= "";
    var xCount 		= 0 ;
    var xSuryo 		= "";
    var xKingaku 	= "";
    var xSumCalory  = "";
    var xHattyuCtrl = "";
    var xAddHtml;
    var xTankaDisp  = "";
    var xCaloryDisp = "";
	
	
	
    if(vPhase == 0){
        xSyokuzaiCd = $("#hidTMF310LayerSyokuzaiSearchSyokuzaiCd" + vIdx).val();
        xSyokuzaiNm = $("#hidTMF310LayerSyokuzaiSearchSyokuzaiNm" + vIdx).val();
        xKikaku = $("#hidTMF310LayerSyokuzaiSearchKikaku" + vIdx).val();
        xTyoriTani = $("#hidTMF310LayerSyokuzaiSearchTyoritani" + vIdx).val();
        xTanka = $("#hidTMF310LayerSyokuzaiSearchTanka" + vIdx).val();
        xHaikiRate = $("#hidTMF310LayerSyokuzaiSearchHaikiRate" + vIdx).val();
        xCalory = $("#hidTMF310LayerSyokuzaiSearchCalory" + vIdx).val();
		
    }else{
        var xFirstSecondNm
		
        if(vFirstSecondKbn == 1){
            xFirstSecondNm = "First";
        }else{
            xFirstSecondNm = "Second";
        }
        xSyokuzaiCd = $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeSyokuzaiCd" + vIdx).val();
        xSyokuzaiNm = $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeSyokuzaiNm" + vIdx).val();
        xKikaku 	= $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeKikaku" + vIdx).val();
        xTyoriTani  = $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeTyoritani" + vIdx).val();
        xTanka 		= $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeTanka" + vIdx).val();
        xHaikiRate	= $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeHaikiRate" + vIdx).val();
        xCalory 	= $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeCalory" + vIdx).val();
        xSuryo 		= $("#txtTMF310LayerCommon" + xFirstSecondNm + "RecipeSuryo" + vIdx).val();
        xKingaku 	= csRoundNumber(xSuryo * xTanka * (100 - xHaikiRate), 1, 1)/100;
        xSumCalory  = csRoundNumber(xSuryo * xCalory * 100, 1, 1)/100;
        if ($("#chkTMF310LayerCommon" + xFirstSecondNm + "RecipeHattyuCtrl" + vIdx).prop("checked")){
            xHattyuCtrl = "checked='checked'"
        }
    }
	
    xTankaDisp  = cfChgNumToStr((csRoundNumber(xTanka * 100, 1, 1)/100).toFixed(2));

	
    xAddHtml = "<div id=divTMF310Layer" + vParamNm + "RecipeData" + vKaisu + " style='display:block;'>"
    xAddHtml = xAddHtml + "<table width=100% align=center class= cell_noborder>"
    xAddHtml = xAddHtml + "<tr>"
    xAddHtml = xAddHtml + "<td style='width:120px;' class='cell_field_odd cell_right'>" + xSyokuzaiCd + "</td>"
    xAddHtml = xAddHtml + "<td style='width:200px;' class=cell_field_odd>" + xSyokuzaiNm
    if(xKikaku != ''){
        xAddHtml = xAddHtml + "【" + xKikaku + "】"
    }
    xAddHtml = xAddHtml + "</td>"
    xAddHtml = xAddHtml + "<td style='width:75px;' class='cell_field_odd'><input type=text style=width:100%;text-align:right;word-break:break-all; name=txtTMF310Layer" + vParamNm + "RecipeSuryo" + vKaisu + " id=txtTMF310Layer" + vParamNm + "RecipeSuryo" + vKaisu + " onBlur=asTMF310LayerMathKingaku(" + vKaisu + "," + vNewOldKbn + "," + vFirstSecondKbn + ") value=" + xSuryo +"></td>"
    xAddHtml = xAddHtml + "<td style='width:40px;' class='cell_field_odd cell_center' style='word-break:break-all;'>" + xTyoriTani + "</td>"
    xAddHtml = xAddHtml + "<td style='width:60px;' class='cell_field_odd cell_right' style='word-break:break-all;'>"  + xTankaDisp + "</td>"
    xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_right' style='word-break:break-all;'><span id=spanTMF310Layer" + vParamNm + "RecipeKingaku" + vKaisu + ">" + xKingaku + "</span></td>"
    xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_right' style='word-break:break-all;'><span id=spanTMF310Layer" + vParamNm + "RecipeSumCalory" + vKaisu + ">" + xSumCalory + "</span></td>"
    xAddHtml = xAddHtml + "<td style='width:30px;' class='cell_field_odd cell_center'><input type=checkbox id=chkTMF310Layer" + vParamNm + "RecipeHattyuCtrl" + vKaisu + " " + xHattyuCtrl + "></td>"
    xAddHtml = xAddHtml + "<td style='width:70px;' class='cell_field_odd cell_center'><img src=<% = G_CON_IMG_BTN_SUB_DELETE2 %> id=imgTMF310LayerSubSearch alt=削除 class='img_center img_button' onclick=asTMF310LayerDelSyokuzai(" + vKaisu + "," + vNewOldKbn + "," + vFirstSecondKbn + "); /></td>"
    xAddHtml = xAddHtml + "</tr>"
    xAddHtml = xAddHtml + "</table>"
    xAddHtml = xAddHtml + "<div id=divTMF310Layer" + vParamNm + "RecipeDataHidden" + vKaisu + " style='display:none;'>"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeSyokuzaiCd" + vKaisu + " name=hid" + vParamNm + "RecipeSyokuzaiCd value=" + xSyokuzaiCd + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeSyokuzaiNm" + vKaisu + " name=hid" + vParamNm + "RecipeSyokuzaiNm value=" + xSyokuzaiNm + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeKikaku" + vKaisu + " name=hid" + vParamNm + "RecipeKikaku value=" + xKikaku + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeTyoritani" + vKaisu + " name=hid" + vParamNm + "RecipeTyoritani value=" + xTyoriTani + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeTanka" + vKaisu + " name=hid" + vParamNm + "RecipeTanka value=" + xTanka + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeHaikiRate" + vKaisu + " name=hid" + vParamNm + "RecipeHaikiRate value=" + xHaikiRate + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeKingaku" + vKaisu + " name=hid" + vParamNm + "RecipeKingaku value=" + xKingaku + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeCalory" + vKaisu + " name=hid" + vParamNm + "RecipeCalory value=" + xCalory + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeSumCalory" + vKaisu + " name=hid" + vParamNm + "RecipeSumCalory value=" + xSumCalory + ">"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeHattyuKbn" + vKaisu + " name=hid" + vParamNm + "RecipeHattyuKbn value=0>"
    xAddHtml = xAddHtml + "</div></div>"
    xAddHtml = xAddHtml + "<input type=hidden id=hidTMF310Layer" + vParamNm + "RecipeDelFlg" + vKaisu + " name=hid" + vParamNm + "RecipeDelFlg value=0>"
	
    return xAddHtml;
}

// -->
</script>
<%
End Sub
%>
