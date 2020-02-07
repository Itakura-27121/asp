<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名: common_js.asp
'*  機能概要　: 明細画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.7.7 新規作成 by 田坂
'*  　　　　　: Rev.13.2.27 IN/OUT別時間別売上一覧追加(虎Corp) by 福岡
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script type="text/javascript">
// ==========================================
// 処理中表示
// ==========================================
function asjDisplayProcessing(jHideMeisaiJouken,jHideMeisaimeisai,jHideCommand){
	//ボタン非表示
	if (jHideCommand){
		$("#imgSearch").hide();
		$("#imgPreview").hide();
		$("#imgGraph").hide();
		$("#imgDetail").hide();
		$("#imgPdfBase").hide();
	}

	$("#divMeisaiForPDF").html('');
	if (jHideMeisaiJouken){
		$("#divMeisai_jouken").html('');
	}
	if (jHideMeisaiJouken){
		$("#divMeisai_meisai").html('');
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
	$("#imgSearch").show();
	$("#imgPreview").show();
	$("#imgPdfBase").show();
	$("#imgGraph").show();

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
function asjSetCookieForPageMove(jProcessing){
	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();

	switch (jProcessing) {
	case <%= P_CON_PHASE_SEARCH %>:
		var jKigyoCD
		var jTenpoIdx

 		if ($("input[name=nextSearchExecuteFlg]").val() != "1"){
		//画面遷移でない場合
			//企業コード設定
			switch ("<%= Session("PROCID") %>") {
			case "<%= P_CON_PROGRAM_ID_HONBU %>":
// Add -S- Rev 13.2.27
			case "<%= P_CON_PROGRAM_ID_HONBU_TORA %>":
// Add -E- Rev 13.2.27
				jKigyoCD = <%= Session("Wk_ComCD") %>;
				break;
			case "<%= P_CON_PROGRAM_ID_SVR %>":
// Add -S- Rev 13.2.27
			case "<%= P_CON_PROGRAM_ID_SVR_TORA %>":
// Add -E- Rev 13.2.27
				jKigyoCD = 0;
				break;
			default:
			    jKigyoCD = $("#idKigyoSelector").val()
			}

			//店舗Idx設定
			if ("<%= Cstr(apintTenpoKbn) %>" != "<%= CON_TENPO %>"){
				jTenpoIdx = ""+$("#idTenpoSelector").val()
			}else{
				jTenpoIdx = "<%= afGetHyoujijun%>"
			}

		}else{
		//画面遷移時
			//企業コード設定
			jKigyoCD = $("#idSelect_Kigyo_InitValue").val();

			//店舗Idx設定
			jTenpoIdx = $("#idSelect_Tenpo_InitValue").val();
			
			$("input[name=nextSearchExecuteFlg]").val(0);
		}

// Add -S- Rev 13.2.27
		var jShuturyoku
		if ("<%= Cstr(apintTenpoKbn) %>" != "<%= CON_TENPO %>"){
			jShuturyoku = $("input[name=rdoShuturyoku]:checked").val();
		}else{
			jShuturyoku = "0"
		}
// Add -E- Rev 13.2.27

		// ---- 対象期間 ----
		kensakudata['rdoDateJyoken'] = $("input[name=rdoDateJyoken]:checked").val();
		kensakudata['rdoDateKikan']  = $("input[name=rdoDateKikan]:checked").val();
		kensakudata['selFromYear']  = $("#idFromYear").val();
		kensakudata['selFromMonth'] = $("#idFromMonth").val();
		kensakudata['selFromDay']   = $("#idFromDay").val();
		kensakudata['selToYear']    = $("#idToYear").val();
		kensakudata['selToMonth']   = $("#idToMonth").val();
		kensakudata['selToDay']     = $("#idToDay").val();
// Upd -S- Rev 13.2.27
//		kensakudata['rdoShuturyoku']  = $("input[name=rdoShuturyoku]:checked").val();
		kensakudata['rdoShuturyoku']  = jShuturyoku;
// Upd -E- Rev 13.2.27
		kensakudata['KigyoCd'] = jKigyoCD;
		kensakudata['TenpoCd'] = jTenpoIdx;

// Add -S- Rev 13.2.27
	var jOutputType = 0;
	
	if ($("input[name=rdoOutputType]:checked").val()){
		jOutputType = $("input[name=rdoOutputType]:checked").val();
	}
		kensakudata['rdoOutputType']  = jOutputType;
// Add -E- Rev 13.2.27
	
		// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
		kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
		kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
		kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
		kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
		kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
		// 次画面での検索実行ﾌﾗｸﾞ
		kensakudata['nextSearchExecuteFlg'] = 1;

		break;
	case <%= P_CON_PHASE_CHANGEPAGE %>:
		var jTenpoCD

		if ($("#selTenpo_meisai").is(':visible')){
			if ($("#selTenpo_meisai option:selected").val() == undefined){
				$("#selTenpo_meisai").get(0).selectedIndex = 0;
			}
			jTenpoCD = $("#selTenpo_meisai option:selected").val()
		}else{
			jTenpoCD = $("#selTenpo_meisai").val()
		}
		kensakudata['MeisaiselKigyo']  = ZeroSuppress(jTenpoCD.substring(0,8));
		kensakudata['MeisaiselTenpo']  = ZeroSuppress(jTenpoCD.substring(8));
		break;
	}
	
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value;

	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}

function ZeroSuppress(jValue) {
	return jValue.replace(/^0+([0-9]+.*)/, "$1");
}
</script>
