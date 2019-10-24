<!-- config_timeinputctrl_set_js.asp -->
<%
'************************************************************************
'*  ファイル名		: config_timeinputctrl_set_js.asp
'*  機能概要　		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面用JavaScript
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ削除処理の追加 by 藤本
'************************************************************************

Sub asCreateJavascriptForTimeInputCtrl_Set()
'************************************************************************
'*  関数名　　		: Sub asCreateJavascriptForTimeInputCtrl_Set() 
'*  機能概要　		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面用JavaScript関数
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ削除処理の追加 by 藤本
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%	Call csFuncChkLength %>	//文字数をカウント(全角は2文字)
<%	Call csFuncChkSQL %>	//SQL文チェック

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
}

/*
 *  入力リセット処理
 */
function asjReset(){
	frmSubWin.reset();	
}

//=================================================
// 更新処理（登録）
//=================================================
function asjUpdate() {

	// 入力チェック（入店/退店ﾎﾞﾀﾝ名称）
	//-- Sqlチェック
	csFuncChkSQL(frmSubWin.txtInShopBtnNm)
	csFuncChkSQL(frmSubWin.txtOutShopBtnNm)
	//-- Byteチェック
	if (!csFuncChkLength(frmSubWin.txtInShopBtnNm, 20)) {
		return;
	}
	if (!csFuncChkLength(frmSubWin.txtOutShopBtnNm, 20)) {
		return;
	}
	//-- Sqlチェック
	csFuncChkSQL(frmSubWin.txtInShopBtnNm)
	csFuncChkSQL(frmSubWin.txtOutShopBtnNm)
			
	//確認メッセージ
	if (!confirm(MSG_COMF003)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_timeInputCtrl_set").show();

	var jRowIndex = $("#hidRowIndex").val();
	
    //更新実行
	var xDataMap = {
	    hidPhase			: 1	//--- 処理：更新
		 ,hidKigyoCd		: $("#hidKigyoCd").val()
		 ,hidTenpoCd		: frmSubWin.hidTenpoCd.value
		 ,hidRowIndex		: jRowIndex
		 ,hidTargetNm		: EscapeSJIS($("#hidTargetNm").val())

		 ,hidCount1Nm		: EscapeSJIS($("#hidCount1Nm").val())
		 ,hidCount2Nm		: EscapeSJIS($("#hidCount2Nm").val())
		 ,hidCount3Nm		: EscapeSJIS($("#hidCount3Nm").val())
		 ,hidFCOwnerKigyoCD	: $("#hidFCOwnerKigyoCD").val()
							 						 
		 ,hidrdoStaffKbn		: $("input[name=rdoStaffKbn]:checked").val()
		 ,hidrdoStaffNinsyoKbn	: $("input[name=rdoNinsyoKbn]:checked").val()
		 ,hidtxtInShopBtnNm		: EscapeSJIS($("#txtInShopBtnNm").val())
		 ,hidrdoInShopBtnKbn	: $("input[name=rdoInShopBtnKbn]:checked").val()
		 ,hidtxtOutShopBtnNm	: EscapeSJIS($("#txtOutShopBtnNm").val())
		 ,hidrdoOutShopBtnKbn	: $("input[name=rdoOutShopBtnKbn]:checked").val()
		 ,hidrdoCount1ViewKbn	: $("input[name=rdoCount1ViewKbn]:checked").val()
		 ,hidrdoCount2ViewKbn	: $("input[name=rdoCount2ViewKbn]:checked").val()
		 ,hidrdoCount3ViewKbn	: $("input[name=rdoCount3ViewKbn]:checked").val()
		 ,hidrdoWebScreenSizeKbn: $("input[name=rdoWebScreenSizeKbn]:checked").val()
		 ,hidJyomonPass			: $("#hidJyomonPassword").val()
		 ,hidJyomonPassDelVisible : $("#hidJyomonPasswordVisible").val()
	}
	csAspitLoad({
	    selector    : "#divConfigTimeInputCtrlAfterUpdateArea"
        ,name       : "asjUpdate"
        ,url        : "config_timeinputctrl_set_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            afCallBack_afterUpdate_TimeinputCtrl_success(responseText, textStatus, jRowIndex);
    	}
        ,error      : afCallBack_afterUpdate_TimeinputCtrl_error    // Ajaxエラー時処理
        ,complete   : afCallBack_afterUpdate_TimeinputCtrl_complete // 共通後処理
    });
}

//=================================================
// 削除処理
//=================================================
function asjDelete() {

    //確認メッセージ
    if (!confirm(MSG_COMF004)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_timeInputCtrl_set").show();

	var jRowIndex = $("#hidRowIndex").val();

    //更新実行
	var xDataMap = {
	    hidPhase			: 2	//--- 処理：削除
		 ,hidKigyoCd		: $("#hidKigyoCd").val()
		 ,hidTenpoCd		: frmSubWin.hidTenpoCd.value
		 ,hidRowIndex		: jRowIndex
		 ,hidTargetNm		: EscapeSJIS($("#hidTargetNm").val())

		 ,hidCount1Nm		: EscapeSJIS($("#hidCount1Nm").val())
		 ,hidCount2Nm		: EscapeSJIS($("#hidCount2Nm").val())
		 ,hidCount3Nm		: EscapeSJIS($("#hidCount3Nm").val())
		 ,hidFCOwnerKigyoCD	: $("#hidFCOwnerKigyoCD").val()
		 ,hidJyomonPass			: $("#hidJyomonPassword").val()
		 ,hidJyomonPassDelVisible : $("#hidJyomonPasswordVisible").val()
	}
	csAspitLoad({
	    selector    : "#divConfigTimeInputCtrlAfterUpdateArea"
        ,name       : "asjDelete"
        ,url        : "config_timeinputctrl_set_save.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	        afCallBack_afterUpdate_TimeinputCtrl_success(responseText, textStatus, jRowIndex);
	    }
        ,error      : afCallBack_afterUpdate_TimeinputCtrl_error    // Ajaxエラー時処理
        ,complete   : afCallBack_afterUpdate_TimeinputCtrl_complete // 共通後処理
    });
}
//=================================================
// SUCCESS
//=================================================
function afCallBack_afterUpdate_TimeinputCtrl_success(responseText, textStatus, jRowIndex) {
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

        //--- 画面表示入換え
        $("#divTimeInputCtrlListRow_" + jRowIndex).html(responseText);

        //--- 表示エリアをｸﾘｱ
        $("#idTimeInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_INF003 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- 更新完了メッセージ表示
        $("#idTimeInputCtrlSet").html(xMsgtext);

    } else if (xReturnCode == <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>) {
        // エラー
        //--- 表示エリアをｸﾘｱ
        $("#idTimeInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_ERR001 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- エラーメッセージ表示
        $("#idTimeInputCtrlSet").html(xMsgtext);
    } else {
        // エラー
        //--- 表示エリアをｸﾘｱ
        $("#idTimeInputCtrlSet").html('');

        xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_ERR057 %></span>";
        xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

        //--- エラーメッセージ表示
        $("#idTimeInputCtrlSet").html(xMsgtext);
    }
		
}
//=================================================
// ERROR
//=================================================
function afCallBack_afterUpdate_TimeinputCtrl_error(responseText, textStatus, jqXHR) {
    // ajaxエラー
    alert(MSG_ERR010);				
}
//=================================================
// COMPLETE
//=================================================
function afCallBack_afterUpdate_TimeinputCtrl_complete(responseText, textStatus, jqXHR) {
    // Wait画像表示
    $("#idAjaxWaitGif_timeInputCtrl_set").hide();
}


-->
</script>
<%
End Sub
%>

