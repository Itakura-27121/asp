<!-- meisai_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiAjax()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiAjax() 
'*  機能概要    : 明細結果画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	'発注元仕入先セレクトボックスを利用
	Call csIncludeHacchuMotoShiiresakiSelectHeader_TN("idHacchuMotoShiiresakiSelector", apblnConst_DebugMode)
	'発注元仕入先検索レイヤーを利用
	Call csIncludeHacchuMotoShiiresakiSearchHeader_TN(False, apblnConst_DebugMode)
	'発注元仕入先営業所セレクトボックスを利用
	Call csIncludeHacchuMotoShiiresakiEigyoshoSelectHeader_TN("idHacchuMotoShiiresakiEigyoshoSelector", apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	//反映締設定パターンリスト作成
	//asCreateReflectShimePatternList()
	//asChangeHachuMotoKbnMethod();
	<%if clng(aplngNakaChoaiSettei) <> 0 then%>
		$('#rdoHachuMotoKbn_1').prop("checked",true);
		asChangeHachuMotoKbnMethod();
	<%else%>
		$('#rdoHachuMotoKbn_0').prop("checked",true);
	<%end if%>
	window.onresize=function(){
		asScrollHeightControl();
	};
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asPageMove_Meisai
'*	機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asPageMove_Meisai(vObj) {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xSyoriMode
	var xGyoNoFrom
	var xGyoNoTo
	var xSelPage = $("#selMeisai_Page").val() - 0;
	
	xSyoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
	
	switch (vObj.id) {
	case "imgMeisai_PagePrev2":
		xGyoNoFrom = 1;
		xGyoNoTo   = $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = 1;
		break;
	case "imgMeisai_PagePrev":
		xGyoNoFrom = (xSelPage - 2) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage - 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage - 1;
		break;
	case "selMeisai_Page":
		xGyoNoFrom = (vObj.value - 1) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = vObj.value * $("#selMeisai_MaxCount_Meisai").val();
		break;
	case "imgMeisai_PageNext":
		xGyoNoFrom = xSelPage * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = (xSelPage + 1) * $("#selMeisai_MaxCount_Meisai").val();
		xSelPage   = xSelPage + 1;
		break;
	case "imgMeisai_PageNext2":
		xGyoNoFrom = ($("#hidMeisai_PageMax").val() - 1) * ($("#selMeisai_MaxCount_Meisai").val() - 0) + 1;
		xGyoNoTo   = $("#intMeisai_RcdCount").val();
		xSelPage   = $("#hidMeisai_PageMax").val();
		break;
	}
	
	var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();	
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      		 	     : "<% = apstrLogName %>"
		, intShoriMode				 	 : xSyoriMode
	    , hidstrWkCreateDateTime	 	 : $("#hidstrWkCreateDateTime").val()
		, intGyoNoFrom				 	 : xGyoNoFrom
		, intGyoNoTo			 	 	 : xGyoNoTo
		, intSelPage				 	 : xSelPage
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount	     	 : $("#intMeisai_RcdCount").val()
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intHachusakiSentakuCsv         : xObjCsv.HachusakiSentakuCsv
		, intShiiresakiKaijoCsv          : xObjCsv.ShiiresakiKaijoCsv
	}
	//asDebugShowMap(xDataMap, "asPageMove_Meisai")
	$("#divMeisaiResult").load
		(  "../tmf710/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*	JS関数名    : afCreateCsvForUpdateWork
'*	機能概要    : ワーク更新情報をCSV形式で生成
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function afCreateCsvForUpdateWork() {

	var xMeisaiDataCount = Number($('#hidMeisaiDataCount').val());  //明細行数
    var xShiiresakiCDCsv           = '';     //仕入先CD
    var xEigyosyoCDCsv             = '';     //営業所CD
    var xHachusakiSentakuCsv       = '';     //発注先選択(0:チェック無、1:チェック有)
    var xShiiresakiKaijoCsv        = '';     //仕入先毎に会場を行うかどうかの判断(0:解除なし、1:解除あり)
	
    for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
    	if ($('#idhidMeisaiChangeFlag_' + jIdx).val() == 1){
			if (xShiiresakiCDCsv != ""){
				xShiiresakiCDCsv      += ',';
				xEigyosyoCDCsv        += ',';
				xHachusakiSentakuCsv  += ',';
				xShiiresakiKaijoCsv   += ',';
			}
			xShiiresakiCDCsv     += $('#idhidShiiresakiCD_' + jIdx).val();
			xEigyosyoCDCsv       += $('#idhidEigyosyoCD_' + jIdx).val();
			xHachusakiSentakuCsv += $('#idhidHachusakiSentaku_' + jIdx).val();
			xShiiresakiKaijoCsv  += $('input:hidden[name="nShiiresakiKaijo_' + $('#idhidShiiresakiCD_' + jIdx).val() + '"]').val();
    	}
    }
    return{ShiiresakiCDCsv:xShiiresakiCDCsv
          ,EigyosyoCDCsv:xEigyosyoCDCsv
          ,HachusakiSentakuCsv:xHachusakiSentakuCsv
          ,ShiiresakiKaijoCsv:xShiiresakiKaijoCsv
          };
}
<%
'************************************************************************
'*	JS関数名    : asChangeHyojiKensu
'*	機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asChangeHyojiKensu(vintMaxCount) {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xGyoNoFrom = 1;
	var xGyoNoTo   = $("#selMeisai_MaxCount_Meisai").val();
	var xSelPage   = 1;
	
    //クッキー保存 表示件数
    csSetCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount_Meisai").val());
    
	var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();	
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_PAGE_MOVE%>
	    , hidstrWkCreateDateTime	     : $("#hidstrWkCreateDateTime").val()
		, intGyoNoFrom				     : xGyoNoFrom
		, intGyoNoTo				     : xGyoNoTo
		, intSelPage				     : xSelPage
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount		     : $("#intMeisai_RcdCount").val()
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intHachusakiSentakuCsv         : xObjCsv.HachusakiSentakuCsv
		, intShiiresakiKaijoCsv          : xObjCsv.ShiiresakiKaijoCsv
	}
	//asDebugShowMap(xDataMap, "asPageMove_Meisai")
	$("#divMeisaiResult").load
		(  "../tmf710/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*  JS関数名    : afValidateInputUpdate
'*  機能概要    : 入力検索条件を検証する(明細画面)
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function afValidateInputMeisai(){
	
	if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 1){
		//中帳合
		if($("#idHacchuMotoShiiresakiSelector").val() == 0){
			alert("中帳合が未選択です");
			$("#idHacchuMotoShiiresakiSelector").focus();
			return false;
		}
		//中帳合営業所
		if($("#idHacchuMotoShiiresakiEigyoshoSelector").val() == 0){
			alert("中帳合営業所が未選択です");
			$("#idHacchuMotoShiiresakiEigyoshoSelector").focus();
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新ボタン押下処理（ajax画面更新）
'*	引数        : vSyoriMode 処理モード  
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asMeisaiUpdate() {
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	//更新画像非表示
	$("#imgUpdate").hide();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xObjCsv
    //ワーク更新情報をCSV形式で生成
    xObjCsv = afCreateCsvForUpdateWork();	
	
	//中帳合営業所変更判断
	var xHachuMotoEigyosyoChange;	
	if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 1){
		if($("#idHacchuMotoShiiresakiEigyoshoSelector").val() == $("#hidHachuMotoEigyosyoCode").val()){
			xHachuMotoEigyosyoChange = 0;
		}else{
			xHachuMotoEigyosyoChange = 1;
		}
	}else{
		xHachuMotoEigyosyoChange = 0;
	}
			
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
		, intShoriMode				     : <%=P_CON_SHORI_MODE_UPDATE%>
		, hidHachuMotoKbn				 : $("input[name=rdoHachuMotoKbn]:checked").val()
	    , hidstrWkCreateDateTime	     : $("#hidstrWkCreateDateTime").val()
		, selMeisai_MaxCount_Meisai      : $("#selMeisai_MaxCount_Meisai").val()
		, intMeisai_RcdCount		     : $("#intMeisai_RcdCount").val()
		, selKigyoCode					 : $("#selKigyoCode").val()
		, selTenpoCode					 : $("#selTenpoCode").val()
		, selNakaCyoaiCode				 : $("#idHacchuMotoShiiresakiSelector").val()
		, selHachuMotoEigyosyo			 : $("#idHacchuMotoShiiresakiEigyoshoSelector").val()
		, hidHachuMotoChangeFlag		 : xHachuMotoEigyosyoChange
		, lngShiiresakiCDCsv             : xObjCsv.ShiiresakiCDCsv
		, intEigyosyoCDCsv               : xObjCsv.EigyosyoCDCsv
		, intHachusakiSentakuCsv         : xObjCsv.HachusakiSentakuCsv
		, intShiiresakiKaijoCsv          : xObjCsv.ShiiresakiKaijoCsv
	}
	//asDebugShowMap(xDataMap, "asMeisaiUpdate")
	$("#divMeisaiUpdate").load
		(  "../tmf710/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}

function asMeisaiUpdate_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し 
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'other_update':	// 他ユーザ更新
			afShowMessage("他ユーザにより更新が行われています。検索からやり直してください。");
			break;
		case 'update_data_none':	// 更新対象データ無し 
			alert("更新対象がありません。");
			$("#divMeisaiUpdate").hide();
			$("#divMeisai").show();
			$("#imgUpdate").show();
			break;
		default:	// 正常終了
			$("#divHachuRouteArea").hide();
			$("#divMeisaiResult").hide();
			$("#divMeisaiUpdate").show();
			$("#divMeisai").show();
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
	}
	// 検索条件入力部非表示化
	
	//明細編集中クリア処理
	$("#hidMeisaiChangeFlag").val(0)
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*	JS関数名    : asCreateReflectShimePatternList
'*	機能概要    : 初期反映締設定パターンセレクト作成処理
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asCreateReflectShimePatternList() {
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			     : "<% = apstrLogName %>"
	}
	//asDebugShowMap(xDataMap, "asClickKihonHachusaki")
	$("#divReflectShimePatternList").load
		(  "../tmf710/shime_pattern_select_vbs.asp"
		  , xDataMap
		  , function(text, status) {asCreateReflectShimePatternList_CallBack(text, status);}
		);

}

function asCreateReflectShimePatternList_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			$("#divReflectShimePatternList").html('');
			$("#divMeisai").html('');
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し 
			$("#divReflectShimePatternList").html('');
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divReflectShimePatternList").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		$("#divReflectShimePatternList").html('');
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
}

<%
'************************************************************************
'*	JS関数名    : asScrollHeightControl
'*	機能概要    : スクロール高さ調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asScrollHeightControl(){
	var xHeight;
	var xMinusHeight;
	if($("#divHachuRoute").css("display") !== "block"){
		xMinusHeight=284;
	}else{
		if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 1){
			xMinusHeight=474;
		}else{
			xMinusHeight=417;
		}
	}
	xHeight = $(window).height() - xMinusHeight;
	$("#divMeisaiScroll").height(xHeight);
}
<%
'************************************************************************
'*	JS関数名    : asHachuRouteDispChange
'*	機能概要    : 発注ルートDiv表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asHachuRouteDispChange(){
	if($("#divHachuRoute").css("display") !== "block"){
		$("#spanHachuRouteDispChange").text("非表示にする");
		$("#divHachuRoute").toggle(true);
	}else{
		$("#spanHachuRouteDispChange").text("表示する");
		$("#divHachuRoute").toggle(false);
	}
	asScrollHeightControl();
}
<%
'************************************************************************
'*	JS関数名    : asClickHachusakiSentaku
'*	機能概要    : 発注先選択画像クリック時
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asClickHachusakiSentaku(vIdx,vShiiresakiCd){
	//alert($('input:hidden[name="nHachusakiSentaku_' + vShiiresakiCd + '"]').val());

	if($("#idhidHachusakiSentaku_" + vIdx).val() -0 == 0){
		$('.tdName_' + vShiiresakiCd).removeClass("TdSentakuHachuSaki").addClass("TdMeisai");
		$('.imgName_' + vShiiresakiCd).attr("src","<%=P_CON_IMG_BTN_SENTAKU%>");
		$('input:hidden[name="nHachusakiSentaku_' + vShiiresakiCd + '"]').val(0);
		$('input:hidden[name="nShiiresakiKaijo_' + vShiiresakiCd + '"]').val(1);
		$('#tdEigyosyoMei_' + vIdx).removeClass("TdMeisai").addClass("TdSentakuHachuSaki");
		$('#tdKihonHachuSaki_' + vIdx).removeClass("TdMeisai").addClass("TdSentakuHachuSaki");
		$('#tdHachuSakiSentaku_' + vIdx).removeClass("TdMeisai").addClass("TdSentakuHachuSaki");
		$("#idhidHachusakiSentaku_" + vIdx).val(1);
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_KAIJO%>");
	}else{
		if (!confirm("発注先選択を解除すると対象仕入先への発注は不可となりますがよろしいですか？")) {
			return false;
		}
		$('#tdEigyosyoMei_' + vIdx).removeClass("TdSentakuHachuSaki").addClass("TdMeisai");
		$('#tdKihonHachuSaki_' + vIdx).removeClass("TdSentakuHachuSaki").addClass("TdMeisai");
		$('#tdHachuSakiSentaku_' + vIdx).removeClass("TdSentakuHachuSaki").addClass("TdMeisai");
		$("#idhidHachusakiSentaku_" + vIdx).val(0);
		$('input:hidden[name="nShiiresakiKaijo_' + vShiiresakiCd + '"]').val(1);
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SENTAKU%>");
		//imgHachuSakiSentakuGazoOut(vIdx,0);
	}
	$("#idhidMeisaiChangeFlag_" + vIdx).val(1);
	$("#hidMeisaiChangeFlag").val(1);
	$("#idImgHachuSakiSentaku_" + vIdx).trigger("mouseover");
}
<%
'************************************************************************
'*	JS関数名    : imgKihonGazoOver
'*	機能概要    : 発注先選択画像マウスオーバーイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function imgHachuSakiSentakuGazoOver(vIdx){
	if($("#idhidHachusakiSentaku_" + vIdx).val() == 1){
		//解除ボタン時
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_KAIJO_ON%>");
	}else{
		//選択ボタン時
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SENTAKU_ON%>");
	}
}
<%
'************************************************************************
'*	JS関数名    : imgKihonGazoOut
'*	機能概要    : 発注先選択画像マウスアウトイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function imgHachuSakiSentakuGazoOut(vIdx){
	if($("#idhidHachusakiSentaku_" + vIdx).val() == 1){
		//解除ボタン時
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_KAIJO%>");
	}else{
		//選択ボタン時
		$("#idImgHachuSakiSentaku_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SENTAKU%>");
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeHachuMotoKbnMethod
'*	機能概要    : 発注元区分の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asChangeHachuMotoKbnMethod() {
	if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 0){
		$(".clsTrNakaChyoai").css("display", "none");
		$("#tdHacchuMotoShiiresakiSearchArea").removeClass("HacchuMotoShiiresakiSearchAreaOpener_TN");
	}else{
		$("#tdHacchuMotoShiiresakiSearchArea").addClass("HacchuMotoShiiresakiSearchAreaOpener_TN");
		$(".clsTrNakaChyoai").css("display", "block");
	}
	asScrollHeightControl();
}

// -->
</script>
<%
End Sub
%>
