<!-- config_inputctrl_set_js.asp -->
<%
'************************************************************************
'*  ファイル名		: config_inputctrl_set_js.asp
'*  機能概要　		: 勤怠入力制御設定画面用JavaScript
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

Sub asCreateJavascriptForInputCtrl_Set()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForInputCtrl_Set() 
'*  機能概要　: 勤怠入力制御設定画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.10.12 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
	
	/*
	 *  更新ボタン押下時処理
	 */
	$("#imgSubUpdate").click(function(){
		asjUpdate();
	});

	/*
	 *  削除ボタン押下時処理
	 */
	$("#imgSubDelete").click(function(){
		asjDelete();
	});

	/*
	 *  閉じる(サブウィンドウ)ボタン押下時処理
	 */
	$(".btnSubClose").click(function(){
	    cfClosePopup();
	});


	/*
	 *  入力リセットボタン押下時処理
	 */
	$("#imgSubClear").click(function(){
		asjReset();
	});

	/*
	 *  制御方法選択時処理（社員）
	 */
	$("input[name=rdoCtrlKbn]").click(function(){
		asjChangeCtrlKbn(this.value);
	});

	/*
	 *  制御方法選択時処理（PA）
	 */
	$("input[name=rdoCtrlKbn_PA]").click(function(){
		asjChangeCtrlKbn_PA(this.value);
	});
	
	/*
	 *  初期表示時の制御
	 */
	asjOnload();
		
})

/*
 *  初期表示時処理
 */
function asjOnload(){
	//--- ﾎﾞﾀﾝ制御
	if ($("#hidDataFlg").val() == 0){
		$("#imgSubDelete").toggle(false);	//--- 削除ﾎﾞﾀﾝ
	}
	//--- 詳細設定の表示制御
	asjChangeCtrlKbn($("#hidCtrlKbn").val());
	asjChangeCtrlKbn_PA($("#hidCtrlKbn_PA").val());
}

/*
 *  入力リセット処理
 */
function asjReset(){
	frmSubWin.reset();
	
	//--- 詳細設定の表示制御
	asjChangeCtrlKbn($("#hidCtrlKbn").val());
	asjChangeCtrlKbn_PA($("#hidCtrlKbn_PA").val());
}

/*
 *  詳細設定の表示制御（社員）
 */
function asjChangeCtrlKbn(jCtrlKbn){
	var jIdx;
	
	for (jIdx=0; jIdx<=2; jIdx++){
		if (jIdx == jCtrlKbn){
			$("#idSetting_"+jIdx).toggle(true);
		}else{
			$("#idSetting_"+jIdx).toggle(false);
		}
	}
}

/*
 *  詳細設定の表示制御（PA）
 */
function asjChangeCtrlKbn_PA(jCtrlKbn_PA){
	var jIdx;
	
	for (jIdx=0; jIdx<=2; jIdx++){
		if (jIdx == jCtrlKbn_PA){
			$("#idSettingPA_"+jIdx).toggle(true);
		}else{
			$("#idSettingPA_"+jIdx).toggle(false);
		}
	}
}

//=================================================
// 更新処理（登録）
//=================================================
function asjUpdate() {
	
	// ■入力チェック
	//--- 日付指定時（社員）
	if ($("input[name=rdoCtrlKbn]:checked").val() == 2){
		<% csChkDate "frmSubWin.selYear", "frmSubWin.selMonth", "frmSubWin.selDay" %>
	}
	//--- 日付指定時（PA）
	if ($("input[name=rdoCtrlKbn_PA]:checked").val() == 2){
		<% csChkDate "frmSubWin.selYear_PA", "frmSubWin.selMonth_PA", "frmSubWin.selDay_PA" %>
	}
		
	//確認メッセージ
	if (!confirm(MSG_COMF003)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_inputCtrl_set").show();

	var jTenpoCd	= frmSubWin.hidTenpoCd.value;
	var jRowIndex	= $("#hidRowIndex").val();

    //更新実行
	var xDataMap = {
        hidPhase			: 1	//--- 処理：更新
		 ,hidKigyoCd		: $("#hidKigyoCd").val()
		 ,hidTenpoCd		: jTenpoCd
		 ,hidRowIndex		: jRowIndex
		 ,hidTargetNm		: EscapeSJIS($("#hidTargetNm").val())
		 
		 ,hidKitenbi		: $("#hidKitenbi").val()

		 ,hidPage			: $("#selPage_inputCtrl").val()
		 ,hidHyojiKensu		: $("#hidHyojiKensu").val()
						 						 
		 ,hidrdoCtrlKbn		: $("input[name=rdoCtrlKbn]:checked").val()
		 ,hidselNissu		: $("#selNissu").val()
		 ,hidYear			: $("#idYear").val()
		 ,hidMonth			: EscapeSJIS($("#idMonth").val())
		 ,hidDay			: EscapeSJIS($("#idDay").val())
		 ,hidDate			: EscapeSJIS($("#idYear").val() +"/"+ $("#idMonth").val() +"/"+ $("#idDay").val())

		 ,hidrdoCtrlKbn_PA	: $("input[name=rdoCtrlKbn_PA]:checked").val()
		 ,hidselNissu_PA	: $("#selNissu_PA").val()
		 ,hidYear_PA		: $("#idYear_PA").val()
		 ,hidMonth_PA		: EscapeSJIS($("#idMonth_PA").val())
		 ,hidDay_PA			: EscapeSJIS($("#idDay_PA").val())
		 ,hidDate_PA		: EscapeSJIS($("#idYear_PA").val() +"/"+ $("#idMonth_PA").val() +"/"+ $("#idDay_PA").val())
		 ,hidTenpoShiborikomiFlg : $("#hidTenpoShiborikomiFlg").val()				 
    }
    csAspitLoad({
	    selector    : "#divConfigInputCtrlAfterUpdateArea"
        ,name       : "asjUpdate"
        ,url        : "config_inputctrl_set_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afCallBack_afterUpdate_inputCtrl_success  // 正常系処理
        ,error      : afCallBack_afterUpdate_inputCtrl_error    // Ajaxエラー時処理
        ,complete   : afCallBack_afterUpdate_inputCtrl_complete // 共通後処理
    });
}

//=================================================
// 削除処理
//=================================================
function asjDelete() {

    //確認メッセージ
    if (!confirm(MSG_COMF004)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_inputCtrl_set").show();

	var jTenpoCd	= frmSubWin.hidTenpoCd.value;
	var jRowIndex	= $("#hidRowIndex").val();

    //削除実行
	var xDataMap = {
	    hidPhase			: 2	//--- 処理：削除
		 ,hidKigyoCd		: $("#hidKigyoCd").val()
		 ,hidTenpoCd		: jTenpoCd
		 ,hidRowIndex		: jRowIndex
		 ,hidTargetNm		: EscapeSJIS($("#hidTargetNm").val())
						 						 
		 ,hidKitenbi		: $("#hidKitenbi").val()

		 ,hidPage			: $("#selPage_inputCtrl").val()
		 ,hidHyojiKensu		: $("#hidHyojiKensu").val()
		 ,hidTenpoShiborikomiFlg : $("#hidTenpoShiborikomiFlg").val()
	}
	csAspitLoad({
	    selector    : "#divConfigInputCtrlAfterUpdateArea"
        ,name       : "asjUpdate"
        ,url        : "config_inputctrl_set_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afCallBack_afterUpdate_inputCtrl_success  // 正常系処理
        ,error      : afCallBack_afterUpdate_inputCtrl_error    // Ajaxエラー時処理
        ,complete   : afCallBack_afterUpdate_inputCtrl_complete // 共通後処理
    });
}

//=================================================
// SUCCESS
//=================================================
function afCallBack_afterUpdate_inputCtrl_success(responseText, textStatus, jqXHR) {

    // 通信成功
    var xReturnCode	= $("#hidReturnCode").val()-0;
    var xMsgtext, xMsgtext1, xMsgtext2, xMsgtext3;
		
    xMsgtext1 = "";
    xMsgtext2 = "";
    xMsgtext3 = "";
    xMsgtext1 = xMsgtext1 + "<table width='100%'>";
    xMsgtext1 = xMsgtext1 + "<tr height='200px'>";
    xMsgtext1 = xMsgtext1 + "	<td width='100%' align='center' valign='middle'>";
    xMsgtext3 = xMsgtext3 + "	</td>";
    xMsgtext3 = xMsgtext3 + "</tr>";
    xMsgtext3 = xMsgtext3 + "</table>";


    if (xReturnCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
        // 正常終了

        //--- 表示エリアをｸﾘｱ
        $("#idMeisai_inputCtrl").html('');
        $("#idMeisai_inputCtrl").hide();

        //--- 表示エリアをｸﾘｱ
        $("#idInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_INF003 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- 更新完了メッセージ表示
        $("#idInputCtrlSet").html(xMsgtext);

    } else if (xReturnCode == <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>) {
        // エラー
        //--- 表示エリアをｸﾘｱ
        $("#idInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_ERR001 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- エラーメッセージ表示
        $("#idInputCtrlSet").html(xMsgtext);
    } else {
        // エラー
        //--- 表示エリアをｸﾘｱ
        $("#idInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_ERR057 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- エラーメッセージ表示
        $("#idInputCtrlSet").html(xMsgtext);
    }
		
}

//=================================================
// ERROR
//=================================================
function afCallBack_afterUpdate_inputCtrl_error(responseText, textStatus, jqXHR) {

    // ajaxエラー
    alert(MSG_ERR010);		
		
}
//=================================================
// COMPLETE
//=================================================
function afCallBack_afterUpdate_inputCtrl_complete(responseText, textStatus, jqXHR) {

    // Wait画像表示
    $("#idAjaxWaitGif_inputCtrl_set").hide();
		
}
//=================================================
// 更新処理（登録）
//=================================================
function asjUpdate1() {


	// Wait画像表示
	$("#idAjaxWaitGif_inputCtrl_set").show();
	
	//明細画面をｸﾘｱ
	$("#divConfigInputCtrlSetArea").html('');

	var xDataMap = {
	    hidKigyoCd				: jKigyoCd
		,hidTenpoCd				: jTenpoCd
		,hidRowIndex			: jRowIndex
	}
	csAspitLoad({
	    selector   : "#divConfigInputCtrlSetArea"
        ,name       : "asjUpdate1"
        ,url        : "../tmf590/config_inputctrl_set.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#idAjaxWaitGif_inputCtrl_list").hide();
        }
    });

}

-->
</script>
<%
End Sub
%>

