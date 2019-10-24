<!-- list_js.asp -->
<%
Sub asCreateJavascript_list()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_list()
'*  機能概要    : JavaScript関数
'*  備考        : 
'*  更新履歴    : Rev 11.12.22 新規作成 by 高木
'*              : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'*			    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
<script Language="JavaScript">
<!--

var apintjKbn		 = '';
var aplngjKigyoCd    = '';
var aplngjTenpoCd	 = '';
var apstrjShimeYotei = '';
var apintjKigyoIdx	 = '';
var apintjTenpoIdx   = '';

$(function(){
	
	var jBtnFlg;
	
	/*
	 初期ロード時
	*/
//ｴﾗｰｺｰﾄﾞ<>0のとき明細をｸﾘｱ　divMeisai
//	if (<%= apintErrCd %> == 0){
		jBtnFlg = $("#hidBtnFlg").val();
		asSetShimeDis(jBtnFlg);
//	}else{
//	}


})

/*
 締実行ﾎﾞﾀﾝdisabled制御 及び ﾁｪｯｸﾎﾞｯｸｽ値設定
*/
function asSetShimeDis(jBtnFlg)
{
	/*
		企業単位分ﾁｪｯｸﾎﾞｯｸｽを確認し、一つでもﾁｪｯｸがONであれば
		締実行、締解除ﾎﾞﾀﾝを表示する
	*/
	var jSumCount;
	var jchkSyainCount	= $("input:[name=chkSyain]checked").length;
	var jchkPACount		= $("input:[name=chkPA]checked").length;

	jSumCount = jchkSyainCount + jchkPACount
	
	if (jSumCount > 0){
		if (jBtnFlg == 1){
			asSetShimeKaizyoBtnDis(1);
			asSetShimeBtnDis(0);
		}else{
			asSetShimeBtnDis(1);
			asSetShimeKaizyoBtnDis(0);
		}
	}else{
		asSetShimeBtnDis(0);
		asSetShimeKaizyoBtnDis(0);
	}
	
	if (jBtnFlg == 1){
		$(".kaizyo_Mark").show();
	}else{
		$(".kaizyo_Mark").hide();
	}

}



/***************
  Ajax実行処理
****************/
/*
  解除ﾎﾞﾀﾝ押下処理
*/
function afjKakuninKaizyo(jKbn, jKigyoCd, jTenpoCd, jShimeYotei, jIdx1, jIdx2)
{
// jKbn			:確認区分（0：社員、1：PA、2：社員・PA）
// jKigyoCd		:処理対象企業CD
// jTenpoCd		:処理対象店舗CD
// jShimeYotei	:選択月度
// jIdx1		:処理対象企業ｲﾝﾃﾞｯｸｽ
// jIdx2		:処理対象店舗ｲﾝﾃﾞｯｸｽ

	apintjKbn		 = jKbn;
	aplngjKigyoCd	 = jKigyoCd;
	aplngjTenpoCd	 = jTenpoCd;
	apstrjShimeYotei = jShimeYotei;
	apintjKigyoIdx	 = jIdx1;
	apintjTenpoIdx   = jIdx2;

	var aplngfcKbn = $("#hidFcKbn").val();

    //確認メッセージ
    if (!confirm(MSG_COMF014)){
        return;
    }

	// Wait画像表示
	$("#Ajax_divWait").show();

	var xDataMap = {
	      hidKbn		: apintjKbn
        , hidKigyoCd	: aplngjKigyoCd
        , hidTenpoCd	: aplngjTenpoCd
        , hidShimeM		: apstrjShimeYotei
	}
    
	var jWaitFlg = true;	//Wait画像表示ﾌﾗｸﾞ

	csAspitLoad({
	    selector   : "#divWorkErea"
        ,name       : "afjKakuninKaizyo"
        ,url        : "../tbf080/kakuninkaizyo.asp"
        ,data       : xDataMap
        ,procid     : aplngfcKbn
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	    if (textStatus == "success") {
	        // 通信成功
		
	        var jErrCd = $(responseText).find("#hidErrCd").val();

	        if (jErrCd == "99"){
			
	            $("#divMeisai").html("");
	            var jHtml = '';
	            jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">'
	            jHtml = jHtml + '	<tr valign="center">'
	            jHtml = jHtml + '		<td nowrap class="cell_center forMessage"><%=MSG_ERR057%></td>'
	            jHtml = jHtml + '	</tr>'
	            jHtml = jHtml + '</table>'
	            $("#divMeisai").html(jHtml);
	        }else{

	            var jText = "<span class='font_red'>未確認</span>";

	            // 解除ﾎﾞﾀﾝ非表示、画面表示⇒"未確認"
	            if (apintjKbn == "0"){
	                // 社員
	                //--- 店舗情報の制御
	                $("#idShainKakunin_" + apintjTenpoIdx).html(jText);
	                $("#idBtnShainKaizyo_" + apintjTenpoIdx).hide();
	                //--- 企業設定の締ﾁｪｯｸ制御
	                $("#chkSyain_" + apintjKigyoIdx).prop("checked", false);
	                $("#chkSyain_" + apintjKigyoIdx).prop("disabled", true);
							
	            }else if (apintjKbn == "1"){
	                // PA
	                //--- 店舗情報の制御
	                $("#idPAKakunin_" + apintjTenpoIdx).html(jText);
	                $("#idBtnPAKaizyo_" + apintjTenpoIdx).hide();
	                //--- 企業設定の締ﾁｪｯｸ制御
	                $("#chkPA_" + apintjKigyoIdx).prop("checked", false);
	                $("#chkPA_" + apintjKigyoIdx).prop("disabled", true);

	            }else{
	                // 社員・PA
	                //--- 店舗情報の制御
	                $("#idKakunin_" + apintjTenpoIdx).html(jText);
	                $("#idBtnKaizyo_" + apintjTenpoIdx).hide();
		
	                //--- 企業設定の締ﾁｪｯｸ制御
	                $("#chkSyain_" + apintjKigyoIdx).prop("checked", false);
	                $("#chkSyain_" + apintjKigyoIdx).prop("disabled", true);
	                $("#chkPA_" + apintjKigyoIdx).prop("checked", false);
	                $("#chkPA_" + apintjKigyoIdx).prop("disabled", true);
	            }
	        }

	    }
	}
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    if (status == "timeout") {
	        // ﾀｲﾑｱｳﾄ
	        asSetTimeOutHtml_list();
	    } else {
	        // 通信失敗
	        alert("非同期通信に失敗しました");
	        asConsoleLog(responseText, "asExecute_list_CallBack");
	        if (responseText && responseText.length > 1024) {
	            asConsoleLog(responseText.substr(responseText.length - 1024), "asExecute_list_CallBack");
	        }
	    }
	}
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
	    if (jWaitFlg == true){
	        // Wait画像非表示
	        $("#Ajax_divWait").hide();
	        // ﾎﾞﾀﾝ表示
	        //		asSetSearchDis(1);
	        //		asSetSearchKaizyoDis(1);
	    }
	}
});
}

// 帳票出力後処理(コールバック)
function asExecute_list_CallBack(text, status) {

	var jWaitFlg = true;	//Wait画像表示ﾌﾗｸﾞ

	if (!csSessionCheck_Ajax(text)) {
        return;
    }

	if (status == "success") {
	// 通信成功
		
		var jErrCd	= $(text).find("#hidErrCd").val();

		if (jErrCd == "99"){
			
			$("#divMeisai").html("");
			var jHtml = '';
			jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">'
			jHtml = jHtml + '	<tr valign="center">'
			jHtml = jHtml + '		<td nowrap class="cell_center forMessage"><%=MSG_ERR001%></td>'
			jHtml = jHtml + '	</tr>'
			jHtml = jHtml + '</table>'
			$("#divMeisai").html(jHtml);
		}else{

			var jText = "<span class='font_red'>未確認</span>";

			// 解除ﾎﾞﾀﾝ非表示、画面表示⇒"未確認"
			if (apintjKbn == "0"){
			// 社員
				//--- 店舗情報の制御
				$("#idShainKakunin_" + apintjTenpoIdx).html(jText);
				$("#idBtnShainKaizyo_" + apintjTenpoIdx).hide();
				//--- 企業設定の締ﾁｪｯｸ制御
				$("#chkSyain_" + apintjKigyoIdx).prop("checked", false);
				$("#chkSyain_" + apintjKigyoIdx).prop("disabled", true);
							
			}else if (apintjKbn == "1"){
			// PA
				//--- 店舗情報の制御
				$("#idPAKakunin_" + apintjTenpoIdx).html(jText);
				$("#idBtnPAKaizyo_" + apintjTenpoIdx).hide();
				//--- 企業設定の締ﾁｪｯｸ制御
				$("#chkPA_" + apintjKigyoIdx).prop("checked", false);
				$("#chkPA_" + apintjKigyoIdx).prop("disabled", true);

			}else{
			// 社員・PA
				//--- 店舗情報の制御
				$("#idKakunin_" + apintjTenpoIdx).html(jText);
				$("#idBtnKaizyo_" + apintjTenpoIdx).hide();
		
				//--- 企業設定の締ﾁｪｯｸ制御
				$("#chkSyain_" + apintjKigyoIdx).prop("checked", false);
				$("#chkSyain_" + apintjKigyoIdx).prop("disabled", true);
				$("#chkPA_" + apintjKigyoIdx).prop("checked", false);
				$("#chkPA_" + apintjKigyoIdx).prop("disabled", true);
			}
		}

	} else if (status == "timeout") {
	// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml_list();
	} else {
	// 通信失敗
		alert("非同期通信に失敗しました");
		asConsoleLog(text, "asExecute_list_CallBack");
		if (text && text.length > 1024) {
			asConsoleLog(text.substr(text.length - 1024), "asExecute_list_CallBack");
		}
	}

	if (jWaitFlg == true){
		// Wait画像非表示
		$("#Ajax_divWait").hide();
		// ﾎﾞﾀﾝ表示
//		asSetSearchDis(1);
//		asSetSearchKaizyoDis(1);
	}
}

//timeout時のhtml表示
function asSetTimeOutHtml_list(){
var jHtml = '';
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap class="cell_center forMessage"><%=MSG_ERR001%></td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}


//-->
</script>
<%
End Sub
%>