<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名: common_js.asp
'*  機能概要　: 明細画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'************************************************************************
%>
<script type="text/javascript">
// ==========================================
// 処理中表示
// ==========================================
function asjDisplayProcessing(jHideMeisaiJouken,jHideMeisaimeisai,jHideCommand){
	//ボタン非表示
	if (jHideCommand){
		$("#imgNikkei").hide();
		$("#imgJikantai").hide();
		$("#imgJikan").hide();
		$("#imgBumon").hide();
		$("#imgMenu").hide();
		$("#imgDetail").hide();
	}
	
    //検索条件非表示
    $("#divKensaku").hide();

	$("#divMeisaiForPDF").html('');
	if (jHideMeisaiJouken){
		$("#divMeisai_jouken").html('');
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
		return;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ボタン表示
	$("#imgNikkei").show();
	$("#imgJikantai").show();
	$("#imgJikan").show();
	$("#imgBumon").show();
	$("#imgMenu").show();
	
	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong><%=MSG_ERR001%></strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(jPhase){
	var jKigyoCD
	var jTenpoIdx

	//企業コード設定
	switch ("<%= Session("PROCID") %>") {
	case "<%= P_CON_PROGRAM_ID_HONBU %>":
		jKigyoCD = <%= Session("Wk_ComCD") %>;
		break;
	case "<%= P_CON_PROGRAM_ID_SVR %>":
		jKigyoCD = 0;
		break;
	default:
	    jKigyoCD = $("#idKigyoSelector").val()
	}
	
	//店舗Idx設定
	if ("<%= Cstr(apintTenpoKbn) %>" != "<%= CON_TENPO %>"){
		if ($("#selBunsekiGroup").val()!="NOSELECT" && $("#idTenpoSelector").val() == 0){
			var jArrTenpoIdx = new Array;
			$("#idTenpoSelector :not(:selected)").each(function () {
				jArrTenpoIdx[jArrTenpoIdx.length] = $(this).val();
			})
			jTenpoIdx = jArrTenpoIdx.join(",");
		}else{
			jTenpoIdx = String($("#idTenpoSelector").val())
		}
	}else{
		jTenpoIdx = 0
	}

	var jTenpoCD

//	if ($("#selTenpo_meisai").is(':visible')){
//		jTenpoCD = $("#selTenpo_meisai option:selected").val()
//	}else{
//		jTenpoCD = $("#selTenpo_meisai").val()
//	}


	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value;

    // ---- 対象期間 ----
	kensakudata['selFromYear']  = $("#idFromYear").val();
	kensakudata['selToYear']    = $("#idToYear").val();
	switch ($("input[name=rdoDateJyoken]:checked").val()) {
	case "<%= P_CON_DATEJOUKEN_NENDO %>":
		kensakudata['selFromMonth'] = "";
		kensakudata['selFromDay']   = "";
		kensakudata['selToMonth']   = "";
		kensakudata['selToDay']     = "";
		break;
	case "<%= P_CON_DATEJOUKEN_GETUDO %>":
		kensakudata['selFromMonth'] = $("#idFromMonth").val();
		kensakudata['selFromDay']   = "";
		kensakudata['selToMonth']   = $("#idToMonth").val();
		kensakudata['selToDay']     = "";
		break;
	case "<%= P_CON_DATEJOUKEN_NITI %>":
		kensakudata['selFromMonth'] = $("#idFromMonth").val();
		kensakudata['selFromDay']   = $("#idFromDay").val();
		kensakudata['selToMonth']   = $("#idToMonth").val();
		kensakudata['selToDay']     = $("#idToDay").val();
		break;
	}
    
    kensakudata['rdoDateJyoken'] = $("input[name=rdoDateJyoken]:checked").val();
    kensakudata['rdoDateKikan']  = $("input[name=rdoDateKikan]:checked").val();
    
//    kensakudata['rdoShuturyoku']  = $("input[name=rdoShuturyoku]:checked").val();
	kensakudata['KigyoCd'] = jKigyoCD;
	kensakudata['TenpoCd'] = jTenpoIdx;
//	kensakudata['MeisaiselKigyo']  = ZeroSuppress(jTenpoCD.substring(0,8));
//	kensakudata['MeisaiselTenpo']  = ZeroSuppress(jTenpoCD.substring(8));


    kensakudata['rdoHikakuTaishou']		            = $("input[name=rdoHikakuTaishou]:checked").val();
	kensakudata['chkTaishouYoubi_1']	            = $("#chkTaishouYoubi_1").attr('checked');
	kensakudata['chkTaishouYoubi_2']	            = $("#chkTaishouYoubi_2").attr('checked');
	kensakudata['chkTaishouYoubi_3']	            = $("#chkTaishouYoubi_3").attr('checked');
	kensakudata['chkTaishouYoubi_4']	            = $("#chkTaishouYoubi_4").attr('checked');
	kensakudata['chkTaishouYoubi_5']	            = $("#chkTaishouYoubi_5").attr('checked');
	kensakudata['chkTaishouYoubi_6']	            = $("#chkTaishouYoubi_6").attr('checked');
	kensakudata['chkTaishouYoubi_7']	            = $("#chkTaishouYoubi_7").attr('checked');
	kensakudata['chkTaishouYoubi_Holiday']	        = $("#chkTaishouYoubi_Holiday").attr('checked');
	kensakudata['chkTaishouYoubi_BeforeHoliday']	= $("#chkTaishouYoubi_BeforeHoliday").attr('checked');
	kensakudata['rdoHoliday_HikakuSettei']		    = $("input[name=rdoHoliday_HikakuSettei]:checked").val();
	kensakudata['txtJunuriFrom']		            = asChgStrToNum($("#txtJunuriFrom").val());
	kensakudata['txtJunuriTo']			            = asChgStrToNum($("#txtJunuriTo").val());
	kensakudata['txtYosanFrom']			            = asChgStrToNum($("#txtYosanFrom").val());
	kensakudata['txtYosanTo']			            = asChgStrToNum($("#txtYosanTo").val());
	kensakudata['txtKyakusuFrom']		            = asChgStrToNum($("#txtKyakusuFrom").val());
	kensakudata['txtKyakusuTo']			            = asChgStrToNum($("#txtKyakusuTo").val());
	kensakudata['txtKyakusuYosanFrom']	            = asChgStrToNum($("#txtKyakusuYosanFrom").val());
	kensakudata['txtKyakusuYosanTo']	            = asChgStrToNum($("#txtKyakusuYosanTo").val());
    kensakudata['rdoHikakuKoumoku']		            = $("input[name=rdoHikakuKoumoku]:checked").val();
    kensakudata['rdoHyoujijun']			            = $("input[name=rdoHyoujijun]:checked").val();
    kensakudata['selBunsekiGroup']		            = $("#selBunsekiGroup").val();
	
	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
    // 次画面での検索実行ﾌﾗｸﾞ
    kensakudata['nextSearchExecuteFlg'] = 1;
    kensakudata['ExecuteCommand'] = jPhase;
	
	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}
//function ZeroSuppress(jValue) {
//	return jValue.replace(/^0+([0-9]+.*)/, "$1");
//}
function asChgStrToNum(jStrNumber){

	if (isNaN(cfChgStrToNum(jStrNumber))){
		return "";
	}
	//-- 戻り値null 対応(共通処理：cfChgStrToNumの修正により)
	if (cfChgStrToNum(jStrNumber) == null){
		return "";
	}

	return cfChgStrToNum(jStrNumber);
}
</script>
