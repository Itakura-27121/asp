<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Denpyo()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Denpyo() 
'*  機能概要    : 伝票画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHINKI Then
	'■セレクトボックス
	    '--企業
	    Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("lngShiiresakiHacchuKigyo", apblnConst_DebugMode)
	    '--店舗
	    Call csIncludeShiiresakiHacchuTenpoSelectHeader_TN("lngShiiresakiHacchuTenpo", apblnConst_DebugMode)
	    '--発注先
	    Call csIncludeHacchuSakiShiiresakiTextHeader_TN("strHacchuSakiShiiresakiText", apblnConst_DebugMode)
	'■検索レイヤー
	    '--企業
	    Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
	    '--店舗
	    Call csIncludeShiiresakiHacchuTenpoSearchHeader_TN(False, apblnConst_DebugMode)
	    '--発注先
	    Call csIncludeHacchuSakiShiiresakiSearchHeader_TN(False, apblnConst_DebugMode)
	End If
	'--食材
	Call asIncludeShiiresakiHacchuShokuzaiSearchHeader_TNF070(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apHeaderParameter;
var apMeisaiParameter;
var apdateHacchubi;
var apdateNouhinbi;


$(function(){
	<%'ParameterObj取得 '%>
	apHeaderParameter = cfCreateParameterObj("frmDenpyoHeader");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apdateHacchubi = cfCreateDateObj("dateHacchubi", "発注日","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	apdateNouhinbi = cfCreateDateObj("dateNouhinbi", "納品日","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdHenpinDenpyo":	<%'『返品伝票登録』（コマンド） '%>
				frmHenpinTeisei.hidShoriMode.value = <%=P_CON_SHORI_MODE_HENPIN %>
				frmHenpinTeisei.submit();
				break;
			case "imgCmdTeiseiDenpyo":	<%'『訂正伝票登録』（コマンド） '%>
				frmHenpinTeisei.hidShoriMode.value = <%=P_CON_SHORI_MODE_TEISEI %>
				frmHenpinTeisei.submit();
				break;
			
			case "imgCmdBack":	<%'『戻る』（コマンド） '%>
				<%If apintDefault_ShoriMode <> P_CON_SHORI_MODE_ETSURAN Then %>
				    if ($("#hidDenpyoUpdateResult").length < 1){
				        if(!confirm(MSG_COMF010)){
				            break;
				        }
				    }
				<%End if %>
				frmBack.submit();
				break;
			
			case "imgCmdNewDenpyo":	<%'『新規伝票登録』（コマンド）＊新規伝票登録完了時のみ表示 '%>
			    frmBack.submit();
				break;
			
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_DenpyoHeader("imgCmdUpdate")) {
					break;
				}
				if (!afValidateInput_DenpyoMeisai()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asEditDenpyoMeisai('imgCmdUpdate');
				break;
			case "imgHacchubi_Calender":	<%' 『発注日』（カレンダー） '%>
				apdateHacchubi.showCalendar();
				break;
			case "imgNouhinbi_Calender":	<%' 『納品日』（カレンダー） '%>
				apdateNouhinbi.showCalendar();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'カレンダーの設定 '%>
	$("#dateHacchubi_Y, #dateHacchubi_M, #dateHacchubi_D").change(apdateHacchubi.setWeekName);
	$("#dateNouhinbi_Y, #dateNouhinbi_M, #dateNouhinbi_D").change(apdateNouhinbi.setWeekName);
	
	<%'表示初期化処理 '%>
	asInitialize();


})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
%>
function asInitialize() {

	
	<%'表示制御 '%>
	apdateHacchubi.setWeekName();
	apdateNouhinbi.setWeekName();

	<%'コマンドボタンの表示制御 '%>
	asShowCommandButton();
	
	<%'ヘッダーParameterObjの追加 '%>
	apHeaderParameter.addFormDefById("strWorkCreateDate");
	apHeaderParameter.addFormDefById("intMeisaiClearFlg");
	<%'明細ParameterObjの初期化 '%>
	asConsoleLog("明細ParameterObjの初期化");
	apMeisaiParameter.initialize();
	
	apMeisaiParameter.addFormDefById("intShoriMode");
	apMeisaiParameter.addFormDefById("strWorkCreateDate");
	apMeisaiParameter.addFormDefById("lngRecordCnt");
	apMeisaiParameter.addFormDefById("lngShiiresakiHacchuKigyo");
	apMeisaiParameter.addFormDefById("lngShiiresakiHacchuTenpo");
	apMeisaiParameter.addFormDefById("lngHacchuSakiShiiresaki");
	apMeisaiParameter.addFormDefById("intEigyoshoCd");
	apMeisaiParameter.addFormDefById("intMeisaiClearFlg");
	apMeisaiParameter.addFormDefById("strSourceId");
	apMeisaiParameter.addFormDefById("intTargetRecord");
	apMeisaiParameter.addFormDefById("intDenpyoKubun");
	
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		apMeisaiParameter.addFormDefById("intIndex_" + xIdx);
		apMeisaiParameter.addFormDefById("intRowNumber_" + xIdx);
		apMeisaiParameter.addFormDefById("intEditableKubun_" + xIdx);
		switch($("#intEditableKubun_" + xIdx).val() - 0){
		case <%=P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE %> :
		    apMeisaiParameter.addFormDefById("strKigyoShokuzaiCd_" + xIdx);
		    apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
		    apMeisaiParameter.addFormDefById("strKikaku_" + xIdx); 
		    apMeisaiParameter.addFormDefById("curIrisu_" + xIdx);
		    apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		    apMeisaiParameter.addFormDefById("intTanniKubun_" + xIdx);
		    break;
		case <%=P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST %>:
		case <%=P_CON_EDITABLE_KUBUN_TEISEI %>:
		    apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		    apMeisaiParameter.addFormDefById("intTanniKubun_" + xIdx);
		    break;
		case <%=P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE %>:
		    apMeisaiParameter.addFormDefById("strKigyoShokuzaiCd_" + xIdx);
		    apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
		    apMeisaiParameter.addFormDefById("strKikaku_" + xIdx); 
		    apMeisaiParameter.addFormDefById("curIrisu_" + xIdx);
		    apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		    break;
		case <%=P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST %>:
		    apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		    break;
		case <%=P_CON_EDITABLE_KUBUN_HENPIN %>: 
		    apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		    apMeisaiParameter.addFormDefById("intTanniKubun_" + xIdx);
		    break;    
		}
	}
	asConsoleLog("明細ParameterObjの初期化完了");
	
	
	<%'コマンド部の横幅調整 '%>
	csSetCommandWidth();
}

<%'
'************************************************************************
'*  JS関数名    : asShowCommandButton
'*  機能概要    : ボタン表示（処理モードによる制御）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asShowCommandButton() {
    <%
	Select case apintDefault_ShoriMode
	case P_CON_SHORI_MODE_SHINKI
	%>
	    $("img[name=imgCmdUpdate]").show();
	<%
	case P_CON_SHORI_MODE_HENPIN
	%>
	    $("img[name=imgCmdBack]").show();
	    $("img[name=imgCmdUpdate]").show();
	<%
	case P_CON_SHORI_MODE_TEISEI
	%>
	    $("img[name=imgCmdBack]").show();
	    $("img[name=imgCmdUpdate]").show();
	<%
	case P_CON_SHORI_MODE_KOUSHIN
	%>
	    $("img[name=imgCmdBack]").show();
	    $("img[name=imgCmdUpdate]").show();
	<%
	case P_CON_SHORI_MODE_ETSURAN
	%>
	    if ($("#intDenpyoKubun").val() == "<%=P_CON_DENPYOU_KUBUN_NORMAL %>"){
	        $("img[name=imgCmdHenpinDenpyo]").show();
	        $("img[name=imgCmdTeiseiDenpyo]").show();
	    }
	    $("img[name=imgCmdBack]").show();
	<%
	End Select
	%>    

}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeHaccumotoDenpyoNumber
'*  機能概要    : 発注元受信伝票番号変更時の処理
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asOnChangeHaccumotoDenpyoNumber() {
    $xObj = $("#strHacchumotoDenpyoNumber");
    if (afCheckIsBlank_jQueryObj($xObj)){
        $("#strHacchuBikou_1").val("");
    }else{
        $("#strHacchuBikou_1").val("<%=P_CON_MSG_HACCHU_BIKOU_1 %>" + $xObj.val());
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeHeaderItem
'*  機能概要    : ヘッダ項目変更時の処理
'*  引数        : vObj_Id : 変更項目
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
%>
function asOnChangeHeaderItem(vObj_Id) {
    
    $(".tr_DenpyoMeisai_Meisai").hide();
    $("#intMeisaiClearFlg").val(1);
    
    
    <%'受注確定書備考の変更 %>
    if (vObj_Id == "lngHacchuSakiShiiresaki"){
		<%' 受注確定書備考１ついては、ﾍｯﾀﾞ情報引き継ぎの際以外または初期表示以外の場合、セットを行う '%>
		if( $("#hidHeaderJohoHojiSenniFlg").val() != "1" || $("#hidHacchuSakiShiiresakiInitializedFlg").val() == "1" ){
	        if ($("#" + vObj_Id).val() == null || $("#" + vObj_Id).val() == 0){
	            $("#strJuchuKakuteiBikou_1").val("");
	        }else{
	            $("#strJuchuKakuteiBikou_1").val($("#" + vObj_Id + " :selected").text() + " 発注分");
	        }
	    }
		$("#hidHacchuSakiShiiresakiInitializedFlg").val("1");
    }
    
    <%'ヘッダ情報を再読み込み %>
    if (vObj_Id != undefined) {
		$("#strSourceId_Header").val(vObj_Id);
    }
    
    asReloadDenpyoHeader();

}

<%'
'************************************************************************
'*  JS関数名    : asReloadDenpyoHeader
'*  機能概要    : 伝票ヘッダ項目変更時の処理
'*  引数        : vButtonId : 起動元ボタンID
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
%>
function asReloadDenpyoHeader() {
    
    <%' コマンドボタンを非表示 '%>
	$("img[name=imgCmdHenpinDenpyo]").hide();
	$("img[name=imgCmdBack]").hide();
	$("img[name=imgCmdUpdate]").hide();
	
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apHeaderParameter.getDataMap();
	asDebugShowMap(xDataMap, "asReloadDenpyoHeader")
	<%' 読み込み用Divをクリア '%>
	$("#divHeaderReload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divHeaderReload").load
		(  "../tnf070/denpyo_ajax_header.asp"
		  , xDataMap
		  , function(text, status) {asReloadDenpyoHeader_CallBack(text, status);}
		);
}
function asReloadDenpyoHeader_CallBack(text, status, vButtonId) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidHeaderSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
	        asShowCommandButton();
			switch ($("#hidSourceId_Header").val()){ 
			case 'lngShiiresakiHacchuTenpo':
				<%' 納品備考については、ﾍｯﾀﾞ情報引き継ぎの際以外または初期表示以外の場合、セットを行う '%>
				if( $("#hidHeaderJohoHojiSenniFlg").val() != "1" || $("#hidShiiresakiHacchuTenpoInitializedFlg").val() == "1" ){
					$("#strNouhinBikou").val($("#hidNouhinBikou").val());
				}
			    $("#intHacchumotoDenpyoNumberRequireFlg").val($("#hidDenpyoNumberRequireFlg").val());
			    $("#lngHacchuMotoShiiresaki").val($("#hidHacchumotoShiiresakiCd").val());
			    $("#intHacchuMotoEigyosho").val($("#hidHacchumotoEigyoshoCd").val());
			    $("#HacchumotoShiiresaki").html($("#hidHacchumotoShiiresakiName").val());
			    $("#HacchusakiEigyosho").html($("#hidHacchusakiEigyoshoName").val());
			    $("#intEigyoshoCd").val($("#hidHacchusakiEigyoshoCd").val());
			    $("#hidShiiresakiHacchuTenpoInitializedFlg").val("1");
			    break;
			case 'lngHacchuSakiShiiresaki':
			    $("#HacchusakiEigyosho").html($("#hidHacchusakiEigyoshoName").val());
			    $("#intEigyoshoCd").val($("#hidHacchusakiEigyoshoCd").val());
			    break;
			}
			break;
	    case <% = P_CON_ERROR_CODE_CANNOT_EDIT %>:
	        asShowCommandButton();
            $("#HacchusakiEigyosho").html("発注先営業所の設定がありません");
            $("#intEigyoshoCd").val(0);
            break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_DenpyoHeader
'*  機能概要    : 伝票ヘッダ入力内容を検証する
'*  引数        : vButtonId : 起動元ボタンID
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afValidateInput_DenpyoHeader(vButtonId){
    var $xObj;
    var $xDateY;
    var $xDateM;
    var $xDateD;
    var xNoRequireFlg = true;
    
    <%'◆明細行追加時のチェック内容◆ %>
    
    <%'納品日妥当性チェック %>
    $xDateY = $("#dateNouhinbi_Y");
    $xDateM = $("#dateNouhinbi_M");
    $xDateD = $("#dateNouhinbi_D");
    if($xDateY.length == 1 || $xDateM.length == 1 || $xDateD.length == 1 ){
	    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
		    return false;
	    }
    }
    
    <%'納品先企業必須チェック %>
    $xObj = $("#lngShiiresakiHacchuKigyo");
    if ($xObj.val() == 0){
        alert("伝票ヘッダ情報の必須項目を入力してください");
        csFocus($xObj);
        return false;
    }
    <%'納品先店舗必須チェック %>
    $xObj = $("#lngShiiresakiHacchuTenpo");
    if ($xObj.val() == 0){
        alert("伝票ヘッダ情報の必須項目を入力してください");
        csFocus($xObj);
        return false;
    }
    <%'発注先仕入先必須チェック %>
    $xObj = $("#lngHacchuSakiShiiresaki");
    if ($xObj.val() == null || $xObj.val() == 0 ){
        alert("伝票ヘッダ情報の必須項目を入力してください");
        csFocus($xObj);
        return false;
    }
    <%'発注先営業所必須チェック %>
    $xObj = $("#intEigyoshoCd");
    if ($xObj.val() == 0 ){
        alert("伝票ヘッダ情報の必須項目を入力してください");
        csFocus($("#lngHacchuSakiShiiresaki"));
        return false;
    }
    
    <%'◆更新ボタン押下時のチェック内容◆ %>
	if (vButtonId == "imgCmdUpdate"){
		<%'発注元伝票番号：禁則チェック・半角文字数チェック(18) %>
		$xObj = $("#strHacchumotoDenpyoNumber");
		if ($xObj.length == 1){
			xNoRequireFlg = ($("#intHacchumotoDenpyoNumberRequireFlg").val() == 0)
			cfValidateSQL_jQueryObj($xObj);
			<%'発注元伝票番号：必須チェック(※発注元伝票番号が必須の納品先の場合のみ)'%>
			if (xNoRequireFlg == false && $xObj.val() == "" ) {
				alert("発注元伝票番号を入力してください");
				$xObj.focus();
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj, 18)) {
				return false;
			}
		}
        
        <%'発注日・妥当性チェック%>
        $xDateY = $("#dateHacchubi_Y");
        $xDateM = $("#dateHacchubi_M");
        $xDateD = $("#dateHacchubi_D");
        if($xDateY.length == 1 || $xDateM.length == 1 || $xDateD.length == 1 ){
            if ($xDateY.val()!="" || $xDateM.val()!="" || $xDateD.val()!="" ){
	            if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
		            return false;
	            }
	        }
	    }
	    
	    <%'納品備考：禁則チェック・全角文字数チェック(50) '%>
		$xObj = $("#strNouhinBikou");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
			    return false;
		    }
		}
		
		<%'受注確定書備考1～3：禁則チェック・全角文字数チェック(100) '%>
		$xObj = $("#strJuchuKakuteiBikou_1");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
		$xObj = $("#strJuchuKakuteiBikou_2");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
		$xObj = $("#strJuchuKakuteiBikou_3");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
		
		<%'発注書備考1～3：禁則チェック・全角文字数チェック(100) '%>
		$xObj = $("#strHacchuBikou_1");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
		$xObj = $("#strHacchuBikou_2");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
		$xObj = $("#strHacchuBikou_3");
		if ($xObj.length == 1){
		    cfValidateSQL_jQueryObj($xObj);
		    if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			    return false;
		    }
		}
    
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asLockDenpyoHeaderDisplay
'*  機能概要    : 伝票ヘッダの固定・固定解除
'*  引数        : vFlg : true:固定 false:固定解除
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asLockDenpyoHeaderDisplay(vFlg) {
    if (vFlg){
        <%'◆固定◆ %>
        //ラベルの設定
        $("#DenpyoHeader_Nouhinbi").html($("#dateNouhinbi_Y").val() +"年" + $("#dateNouhinbi_M").val() + "月" + $("#dateNouhinbi_D").val() + "日" + $("#dateNouhinbi_W").text() );
        $("#DenpyoHeader_Kigyo").html($("#lngShiiresakiHacchuKigyo :selected").text());
        $("#DenpyoHeader_Shiiresaki").html($("#lngHacchuSakiShiiresaki :selected").text());
        $("#DenpyoHeader_Tenpo").html($("#lngShiiresakiHacchuTenpo :selected").text());
        //表示設定
        $(".DenpyoHeader_Active").hide();
        $(".DenpyoHeader_UnActive").show();
    } else {
        <%'◆固定解除◆ %>
        $(".DenpyoHeader_UnActive").hide();
        $(".DenpyoHeader_Active").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asEditDenpyoMeisai
'*  機能概要    : 伝票明細行の追加・変更等
'*  引数        : vButtonId : 起動元ボタンID
'*              : vIdx      : 対象行（明細追加系ボタンの場合は"9999"）
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
%>
function asEditDenpyoMeisai(vButtonId,vIdx) {
    
    <%'ヘッダ部の必須項目チェック %>
    if (!afValidateInput_DenpyoHeader(vButtonId)){
        return;
    }
    
    <%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHINKI Then  %>
        <%'伝票ヘッダ項目を編集不可にする %>
        asLockDenpyoHeaderDisplay(true);
    <%End If%>
    
    <%'起動元ボタン特有の処理 %>
    switch (vButtonId){
        case "imgDeleteMeisai" :
        <%'指定行削除時の確認 %>
            if(!afDeleteCheck(vIdx)){
                return;
            }
            break;
        case "imgAddMeisai_CodeExist" :
        <%'食材検索用納品日の値セット%>
            $("#hidTempNouhinbi").val($("#dateNouhinbi_Y").val() +"/" + $("#dateNouhinbi_M").val() + "/" + $("#dateNouhinbi_D").val());
            break;
    }
    
    if (vButtonId != undefined) {
		$("#strSourceId").val(vButtonId);
    }
    if (vIdx != undefined) {
		$("#intTargetRecord").val($("#intRowNumber_" + vIdx).val());
    }
    
    <%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdHenpinDenpyo]").hide();
	$("img[name=imgCmdBack]").hide();
	$("img[name=imgCmdUpdate]").hide();
	
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	asDebugShowMap(xDataMap, "asEditDenpyoMeisai")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf070/denpyo_ajax_meisai.asp"
		  , xDataMap
		  , function(text, status) {asEditDenpyoMeisai_CallBack(text, status, vButtonId);}
		);
}
function asEditDenpyoMeisai_CallBack(text, status, vButtonId) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
	        asShowCommandButton();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			
			apMeisaiParameter.addFormDefById("intShoriMode");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("lngShiiresakiHacchuKigyo");
			apMeisaiParameter.addFormDefById("lngShiiresakiHacchuTenpo");
	        apMeisaiParameter.addFormDefById("lngHacchuSakiShiiresaki");
	        apMeisaiParameter.addFormDefById("intEigyoshoCd");
			apMeisaiParameter.addFormDefById("intMeisaiClearFlg");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("intTargetRecord");
			apMeisaiParameter.addFormDefById("intDenpyoKubun");
			switch(vButtonId){
			    case "imgAddMeisai_CodeExist":
			    case "ShokuzaiSearchAreaOpener_TN":
			        apMeisaiParameter.addFormDefById("strInputShokuzaiCd");
			        break;
			}
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		        apMeisaiParameter.addFormDefById("intIndex_" + xIdx);
		        apMeisaiParameter.addFormDefById("intRowNumber_" + xIdx);
		        apMeisaiParameter.addFormDefById("intEditableKubun_" + xIdx);
		        switch($("#intEditableKubun_" + xIdx).val() - 0){
		        case <%=P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE %> :
		            apMeisaiParameter.addFormDefById("strKigyoShokuzaiCd_" + xIdx);
		            apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
		            apMeisaiParameter.addFormDefById("strKikaku_" + xIdx); 
		            apMeisaiParameter.addFormDefById("curIrisu_" + xIdx);
		            apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		            apMeisaiParameter.addFormDefById("intTanniKubun_" + xIdx);
		            break;
		        case <%=P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST %>:
		        case <%=P_CON_EDITABLE_KUBUN_TEISEI %>:
		            apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		            apMeisaiParameter.addFormDefById("intTanniKubun_" + xIdx);
		            break;
		        case <%=P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE %>:
		            apMeisaiParameter.addFormDefById("strKigyoShokuzaiCd_" + xIdx);
		            apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
		            apMeisaiParameter.addFormDefById("strKikaku_" + xIdx); 
		            apMeisaiParameter.addFormDefById("curIrisu_" + xIdx);
		            apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		            break;
		        case <%=P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST %>:
		        case <%=P_CON_EDITABLE_KUBUN_HENPIN %>: 
		            apMeisaiParameter.addFormDefById("curAmount_" + xIdx);
		            break;    
		        }
	        }
			asConsoleLog("明細ParameterObjの初期化完了");
			<%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHINKI Then  %>
			    if (xlngRecordCnt ==0){
			    <%'明細が0件の場合はヘッダを編集可能に %>
			        asLockDenpyoHeaderDisplay(false);
			    }
			<%End If%>
			switch (vButtonId){ 
			case 'imgAddMeisai_CodeExist':
			    $("#ShokuzaiSearchAreaOpener_TN").click();
			    break;
			case 'imgCmdUpdate':
			    asUpdate_Meisai();
			    break;
			}
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			if (vButtonId == 'ShokuzaiSearchAreaOpener_TN'){
			    cfClosePopup();
			}
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afDeleteCheck
'*  機能概要    : 指定行削除時の確認処理
'*  引数        : vIdx      : 対象行
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afDeleteCheck(vIdx) {
    var $xObj;
    var alertFlg = false;
    <%'企業食材CD %>
    $xObj = $("#strKigyoShokuzaiCd_" + vIdx);
    if ($xObj.length == 1){
        if (!afCheckIsBlank_jQueryObj($xObj)){
            alertFlg = true;
        }
    }
    <%'食材名 %>
    $xObj = $("#strShokuzaiName_" + vIdx);
    if ($xObj.length == 1){
        if (!afCheckIsBlank_jQueryObj($xObj)){
            alertFlg = true;
        }
    }
    <%'規格 %>
    $xObj = $("#strKikaku_" + vIdx);
    if ($xObj.length == 1){
        if (!afCheckIsBlank_jQueryObj($xObj)){
            alertFlg = true;
        }
    }
    
    <%'入数 %>
    $xObj = $("#curIrisu_" + vIdx);
    if ($xObj.length == 1){
        if (!afCheckIsBlank_jQueryObj($xObj)){
            alertFlg = true;
        }
    }
    
    <%'数量 %>
    $xObj = $("#curAmount_" + vIdx);
    if ($xObj.length == 1){
        if (!afCheckIsBlank_jQueryObj($xObj)){
            alertFlg = true;
        }
    }
    
    if (alertFlg){
        if(!confirm("入力内容が削除されますがよろしいですか？")){
            return false;
        }
    }
    
    return true;
    
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_DenpyoMeisai
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afValidateInput_DenpyoMeisai() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	
	
	if(xlngRecordCnt == 0 || $("#intMeisaiClearFlg").val() == 1){
	    alert('明細を入力してください');
	    return false;
	}
	
	
	   
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
    	
	    <%'企業食材CD：禁則チェック・半角文字数チェック(13) '%>
	    $xObj = $("#strKigyoShokuzaiCd_" + xIdx);
	    if ($xObj.length == 1){
	        cfValidateSQL_jQueryObj($xObj);
	        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
		        return false;
	        }
	        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
		        return false;
	        }
	    }
    	
	    <%'食材名称：禁則チェック・必須チェック・全角文字数チェック(50) '%>
	    $xObj = $("#strShokuzaiName_" + xIdx);
	    if ($xObj.length == 1){
	        cfValidateSQL_jQueryObj($xObj);
	        if (!cfValidateIsBlank_jQueryObj($xObj,'食材名')) {
	            return false;
	        }
	        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		        return false;
	        }
	    }
	    <%'規格：禁則チェック・全角文字数チェック(50) '%>
	    $xObj = $("#strKikaku_" + xIdx);
	    if ($xObj.length == 1){
	        cfValidateSQL_jQueryObj($xObj);
	        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		        return false;
	        }
	    }
	    <%'入数：数値チェック(4,0) '%>
	    $xObj = $("#curIrisu_" + xIdx);
	    if ($xObj.length == 1){
	        if (!afCheckIsBlank_jQueryObj($xObj)){
	            if ($xObj.val() < 1){
	                alert("1以上の数値を入力してください");
		            csFocus($xObj);
		            return false;
	            }
	            if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
		            return false;
	            }
	        }
	    }
	    <%'数量：数値チェック(5,0) '%>
	    $xObj = $("#curAmount_" + xIdx);
	    if ($xObj.length == 1){
	        if (!cfValidateIsBlank_jQueryObj($xObj,'数量')) {
	            return false;
	        }
	        if (!cfValidateMinus_jQueryObj($xObj)) {
		        return false;
	        }
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 5, 0)) {
		        return false;
	        }
	    }
    	
	}
	return true;
}

function afCheckIsBlank_jQueryObj($Obj) {
<%'機能概要　:　オブジェクトが空白かを判定する　空白時:true %>
	cfValidateSQL_jQueryObj($Obj);
	var xValue=$Obj.val();
	
	//両側半角全角スペースを削除
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}
	$Obj.val(xValue)
	
	if (xValue == "") {	
		return true;
	}
	
	return false;
	
}

<%
'************************************************************************
'*	JS関数名    : afOnMouseOverButtonImage
'*	機能概要    : 画像マウスオーバーイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vSoushinKubun : 送信先区分
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afOnMouseOverButtonImage(vbtnType, vSoushinKubun, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idTransmit_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_TRANSMIT_ON%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI %>" :
	    //再送信ボタン時（明細）
		$("#idTransmit_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_RE_TRANSMIT_ON%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER %>" :
	    //送信ボタン時（レイヤー）
	    $("#img_Transmit_Layer").attr("src","<%=P_CON_IMG_BTN_TRANSMIT_ON%>");
	    break;
    case "<%=P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI %>" :
	    //ダウンロードボタン時（明細）
		$("#idDownload_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_DOWNLOAD_ON%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI %>" :
	    //再ダウンロードボタン時（明細）
		$("#idDownload_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_RE_DOWNLOAD_ON%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_MEISAI_UP %>" :
	    //明細上へボタン時
		$("#idMeisaiUp_" + vIdx).attr("src","<%=P_CON_IMG_MEISAI_UP_ON%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_MEISAI_DOWN %>" :
	    //明細下へボタン時
		$("#idMeisaiDown_" + vIdx).attr("src","<%=P_CON_IMG_MEISAI_DOWN_ON%>");
		break;
	}
}
<%
'************************************************************************
'*	JS関数名    : afOnMouseOutButtonImage
'*	機能概要    : 画像マウスアウトイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vSoushinKubun : 送信先区分
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afOnMouseOutButtonImage(vbtnType, vSoushinKubun, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idTransmit_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_TRANSMIT_OFf%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI %>" :
	    //再送信ボタン時（明細）
		$("#idTransmit_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_RE_TRANSMIT_OFF%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER %>" :
	    //送信ボタン時（レイヤー）
	    $("#img_Transmit_Layer").attr("src","<%=P_CON_IMG_BTN_TRANSMIT_OFF%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI %>" :
	    //ダウンロードボタン時（明細）
		$("#idDownload_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_DOWNLOAD_OFF%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI %>" :
	    //再ダウンロードボタン時（明細）
		$("#idDownload_" + vSoushinKubun).attr("src","<%=P_CON_IMG_BTN_RE_DOWNLOAD_OFF%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_MEISAI_UP %>" :
	    //明細上へボタン時
		$("#idMeisaiUp_" + vIdx).attr("src","<%=P_CON_IMG_MEISAI_UP_OFF%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_MEISAI_DOWN %>" :
	    //明細下へボタン時
		$("#idMeisaiDown_" + vIdx).attr("src","<%=P_CON_IMG_MEISAI_DOWN_OFF%>");
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divDenpyo").hide();
	$("img[name=imgCmdHenpinDenpyo]").hide();
	$("img[name=imgCmdBack]").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	apHeaderParameter.addFormDefById("intShoriMode");
	asConsoleLog("パラメータ取得");
	var xDataMap = apHeaderParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divDenpyo").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divDenpyo").load
		(  "../tnf070/update_ajax_vbs.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		$("#divTransmit").show();
		$("#divDenpyo").show();
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divDenpyo").html(text);
		$("#divDenpyo").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
	<%if apintDefault_ShoriMode = P_CON_SHORI_MODE_SHINKI Then %>
	    $("img[name=imgCmdNewDenpyo]").show();
	<%Else %>
	    $("img[name=imgCmdBack]").show();
	<%End if %>
}


// -->
</script>
<%
End Sub
%>
