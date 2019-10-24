<%
'************************************************************************
'*  ファイル名: copy_js.asp
'*  機能概要　: 複写登録のjavaScript
'*  備考　　　:
'*  更新履歴　: Rev12.11.7 新規作成 by 井上
'************************************************************************

Sub asCreateJavascriptForCopy()
'************************************************************************
'*	関数名	  : asCreateJavascriptForCopy
'*	機能概要  : JavaScript関数生成
'*  引数　　　: 無し
'*	備考	  :
'*	更新履歴  : Rev12.11.7 新規作成 by 井上
'************************************************************************

%>
<script Language="JavaScript">

//=================================================
// 画面ロード時
//=================================================
$(function() {

    //検索結果画面非表示
    $("#divKensakuKekka").hide()
//------------------------------------------------
// 登録ボタン押下時処理
//------------------------------------------------
	$("#imgRegistration_Copy").click(function(){
	    asjInsert();
	});
	
//------------------------------------------------
// 検索ボタン押下時処理
//------------------------------------------------
	$("#imgSearch_Copy").click(function(){
	    //検索処理
	    asjSearch(0, $("#selDisplayCount_Copy").val() * (-1));
	});

//------------------------------------------------
// 再検索ボタン押下時処理
//------------------------------------------------
	$("#imgSearchAgain_Copy").live("click", function(){
		$("#imgRegistration_Copy").hide();
		$("#divKensakuKekka").html("");
		$("#divCopyMessage").html("");
		$("#divAll").hide();
		$("#divCopyMotoInfo").show();
		$("#divKensakuJouken").show();
		$("#divKensakuReset").show();
	});

//------------------------------------------------
// 閉じる(サブウィンドウ)ボタン押下時処理
//------------------------------------------------
	$(".btnSubClose").click(function(){
	    cfClosePopup();
	});

//------------------------------------------------
// 初期表示設定
//------------------------------------------------
	$("#idCopyMotoGyotaiSelector").html($("#idGyotaiSelector").html());
	$("#idCopyMotoTenpoSelector").html($("#idTenpoSelector").html());

	asjIntialize();
})

/**
 * 初期処理。リセット時にも使用
 */
function asjIntialize() {
	asjLoadCookieData();
	var jCopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	asjCopyMotoTaniChange(jCopyMotoSettingMode);
	$("#idCopyMotoGyotaiSelector").val($("#idCopyMotoGyotaiSelector>option:first").val());
	$("#idCopyMotoTenpoSelector").val($("#idCopyMotoTenpoSelector>option:first").val());
	asjCopySakiTaniChange(2);
	
	cfLoadGyotaiCopySakiSelect();
	cfLoadTenpoCopySakiSelect();
}

// ==========================================
// 機能概要: 設定単位(複写元)による検索条件切替
// ==========================================
function asjCopyMotoTaniChange(vFlg){
	//設定単位：企業単位
	if (vFlg == 1){
		// 表示ブロック切替
		$("#idCopyMotoGyotaiSelector").hide();
		$("#areaCopyMotoGyotai").hide();
		$("#idCopyMotoTenpoSelector").hide();
		$("#areaCopyMotoTenpo").hide();
	}
	//設定単位：業態単位
	if (vFlg == 2){
		// 表示ブロック切替
		$("#idCopyMotoGyotaiSelector").show();
		$("#areaCopyMotoGyotai").show();
		$("#idCopyMotoTenpoSelector").hide();
		$("#areaCopyMotoTenpo").hide();

	}
	//設定単位：店舗単位
	if (vFlg == 3){
		// 表示ブロック切替
		$("#idCopyMotoGyotaiSelector").hide();
		$("#areaCopyMotoGyotai").hide();
		$("#idCopyMotoTenpoSelector").show();
		$("#areaCopyMotoTenpo").show();
	}
}

// ==========================================
// 機能概要: 設定単位(複写先)による検索条件切替
// ==========================================
function asjCopySakiTaniChange(vFlg){
	//設定単位：業態単位
	if (vFlg == 2){
		// 表示ブロック切替
		$("#idCopySakiGyotaiSelector").show();
		$("#areaCopySakiGyotai").show();
		$("#idCopySakiTenpoSelector").hide();
		$("#areaCopySakiTenpo").hide();
	}
	//設定単位：店舗単位
	if (vFlg == 3){
		// 表示ブロック切替
		$("#idCopySakiGyotaiSelector").hide();
		$("#areaCopySakiGyotai").hide();
		$("#idCopySakiTenpoSelector").show();
		$("#areaCopySakiTenpo").show();
	}
}

//=================================================
// ページ遷移関連
//=================================================
/**
 * 前のページ
 */
function asjMovePrevPage_Copy(){
	var jRcdNumber = $("#hidSearchCopy_RcdNumber").val();
	asjSearch(2, jRcdNumber);
}
/**
 * 次のページ
 */
function asjMoveNextPage_Copy(){
	var jRcdNumber = $("#hidSearchCopy_RcdNumber").val();
	asjSearch(1, jRcdNumber);
}
/**
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage_Copy(vPage) {
	var jDispMaxCnt = $("#hidSearchCopy_DisplayCount").val();
	asjSearch(1,  jDispMaxCnt * (vPage - 2));
}
//=================================================
// 検索処理
//=================================================
/**
 * 検索押下処理
 *
 * @param vHoukou 検索方向
 * @param vRcdNumber レコードナンバー
 */
function asjSearch(vHoukou, vRcdNumber) {
	var jCopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	var jCopyMotoGyotai      = $("#idCopyMotoGyotaiSelector").val();
	var jCopyMotoTenpo       = $("#idCopyMotoTenpoSelector").val();
	var jDisplayCount        = $("#selDisplayCount_Copy").val();
	var jCopySakiFukusyaHoho = $("input[name=rdoCopySakiFukusyaHoho]:checked").val();
	var jCopySakiSettingMode = $("input[name=rdoCopySakiSettingMode]:checked").val();
	var jCopySakiGyotai      = String($("#idCopySakiGyotaiSelector").val());
	var jCopySakiTenpo       = String($("#idCopySakiTenpoSelector").val());
	var jCopySettei          = $("input[name=rdoCopySakiSettei]:checked").val();
	var jstrCode;
	
	//入力チェック
	if (jCopySakiSettingMode == 2){
		jstrCode = String(jCopySakiGyotai);
		if (jstrCode.length >= 2){
			if (jstrCode.substring(0,2) == "0,"){
				jstrCode = "0"
				jCopySakiGyotai = "0"
			}
		}
	}
	if (jCopySakiSettingMode == 3){
		jstrCode = String(jCopySakiTenpo);
		if (jstrCode.length >= 2){
			if (jstrCode.substring(0,2) == "0,"){
				jstrCode = "0"
				jCopySakiTenpo = "0"
			}
		}
	}
	//選択無しを選択時
	if (jstrCode == "0"){
		if (jCopySakiFukusyaHoho == 0) {
			alert("内容確認後複写選択時は複写先は1件のみ指定してください。");
			return;
		}
	}
	//複数選択時
	if (jstrCode.indexOf(",")!=-1){
		if (jCopySakiFukusyaHoho == 0) {
			alert("内容確認後複写選択時は複写先は1件のみ指定してください。");
			return;
		}
	}
	//未選択時
	if (jstrCode == 'null'){
		alert("複写先を指定してください。");
		return;
	}	
	// Wait画像表示
	$("#Ajax_divWait").show();
	$("#Ajax_divWait").css("z-index", "999");

	//選択状態保持
	asjSaveCopyTarget();
	var jCopyTarget          = $("#hidCopyTarget").val();

	//明細クリア
	$("#divKensakuKekka").html("");
	
	//検索実行
	$("#divKensakuKekka").load("copy_meisai.asp",
								{
								 CopyMotoSetteiTani  : jCopyMotoSettingMode       //複写元設定単位
								,CopyMotoGyotai      : jCopyMotoGyotai            //複写元業態名
								,CopyMotoTenpo       : jCopyMotoTenpo             //複写元店舗名
								,DisplayCount        : jDisplayCount              //表示件数
								,Houkou              : vHoukou                    //検索方向
								,RcdNumber           : vRcdNumber                 //レコードナンバー
								,CopyHouhou          : jCopySakiFukusyaHoho       //複写方法
								,CopySakiSetteiTani  : jCopySakiSettingMode       //複写先設定単位
								,CopySakiGyotai      : jCopySakiGyotai            //複写先業態名
								,CopySakiTenpo       : jCopySakiTenpo             //複写先店舗名
								,CopySettei          : jCopySettei                //設定
								,CopyTarget          : jCopyTarget                //選択状態
								}
								,function(responseText, status, XMLHttpRequest) {
									// Wait画像非表示
									$("#Ajax_divWait").hide();
									if (!csjCallBack_CopyPopup(responseText,status)){
										return;
									}									
									//検索条件を表示切替
									$("#divCopyMotoInfo").hide();
									$("#divKensakuJouken").hide();
									$("#divKensakuReset").hide();
									if (jCopyMotoSettingMode == 1){
										$("#trLabelMoto").hide();
									}
									//結果表示
									$("#divKensakuKekka").show();
									if (responseText.indexOf("<% = MSG_ERR001 %>") == -1
									 && responseText.indexOf("<% = MSG_ERR002 %>") == -1
									 && responseText.indexOf("<% = MSG_INF007 %>") == -1) {
										$("#imgRegistration_Copy").show();
										$("#divAll").show();
									} else { 
										if ($("#imgRegistration_Copy").size() != 0) {
											$("#imgRegistration_Copy").hide();
										}
										if ($("#divAll").size() != 0) {
											$("#divAll").hide();
										}
									}
								}
							);

	//クッキー保存
	asjSaveCookieData();
	
}

//=================================================
// 選択関連
//=================================================
/**
 * 全選択
 */
function asjSelectAll_Copy() {
	$(".chkCopyTarget:not(:disabled)").attr("checked", "checked");
}

/**
 * 全選択解除
 */
function asjSelectAllCancel_Copy() {
	$(".chkCopyTarget:not(:disabled)").attr("checked", "");
}

/**
 * 選択状態退避
 */
function asjSaveCopyTarget() {
	var jArray = new Array();
	if ($("#hidCopyTarget").val() != "") {
		jArray = $("#hidCopyTarget").val().split(",");
	}
	$(".chkCopyTarget").each(function() {
		var xValue = "" + $(this).val();
		var xIdx = jQuery.inArray(xValue, jArray);
		if ($(this).attr("checked")) {
			if (xIdx == -1) {
				jArray.push(xValue);
			}
		} else {
			if (xIdx > -1) {
				jArray.splice(xIdx,1);
			}
		}
	});
	jArray.sort(function(a, b) {return(a - b);});
	$("#hidCopyTarget").val(jArray.join(","));
}

//=================================================
// 登録処理
//=================================================
/**
 * 登録押下処理
 */
function asjInsert() {
	var jCopySakiFukusyaHoho = $("input[name=rdoCopySakiFukusyaHoho]:checked").val();
	var jDispCnt             = $("#hidSearchCopy_DispCnt").val();
	var jCheckFlg            = 0;

	//選択状態保持
	asjSaveCopyTarget();
	var jCopyTarget          = $("#hidCopyTarget").val();

	//入力チェック
	if (jCopySakiFukusyaHoho == 1){
		if (jCopyTarget == ""){
			alert("複写先を1件以上選択してください。");
			return;
		}
	}

	//内容確認後複写の場合、明細画面を表示
	if (jCopySakiFukusyaHoho == 0){
		// ポップアップ画面を閉じる
		cfClosePopup();
	
		// Ajax処理実行  timeoutの設定は3分
		$.ajaxSetup({timeout:180000, type:"GET"});

		//検索条件非表示
		$("#divKensaku").hide();
	
		//出力条件ボタン制御
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
		
		$("#idhidHyojiKensu").val($("#selKensu").val());
		var jCnt                 = $("#idhidHyojiKensu").val();
		var jCopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
		var jCopyMotoGyotai      = $("#idCopyMotoGyotaiSelector").val();
		var jCopyMotoTenpo       = $("#idCopyMotoTenpoSelector").val();
		var jCopySakiSetteiTani  = $("input[name=rdoCopySakiSettingMode]:checked").val();

		//検索条件をセット
		frmKensaku.hidPageIndex.value         = $("#idhidPageIndex").val();
		frmKensaku.hidKensakuSearchTime.value = $("#hidSearchTime").val();
		frmKensaku.hidHyojiKensu.value        = jCnt;
		frmKensaku.hidSetteiTani.value        = jCopyMotoSettingMode;
		frmKensaku.hidSelGyotai.value         = jCopyMotoGyotai;
		frmKensaku.hidSelTenpo.value          = jCopyMotoTenpo;
		frmKensaku.hidSelShiire.value         = "";
		frmKensaku.hidSelDaiBunrui.value      = "";
		frmKensaku.hidSyokuzaiCd_From.value   = "";
		frmKensaku.hidSyokuzaiCd_To.value     = "";
		frmKensaku.hidSyokuzaiCodeType.value  = 0;
		frmKensaku.hidSyokuzaiName.value      = "";
        frmKensaku.hidSettei.value            = 3;

		//パラメータ作成
		var jdataMap = {
			 hidSearchTable        : 1
			,hidPageIndex		   : 0
			,hidSearchTime         : ""
			,hidHyojiKensu		   : jCnt
			,hidSetteiTani		   : jCopyMotoSettingMode
			,hidSelGyotai          : jCopyMotoGyotai
			,hidSelTenpo		   : jCopyMotoTenpo
			,hidSelShiire		   : ""
			,hidSelDaiBunrui	   : ""
			,hidSyokuzaiCd_From	   : ""
			,hidSyokuzaiCd_To	   : ""
			,hidSyokuzaiCodeType   : 0
			,hidSyokuzaiName	   : ""
            ,hidSettei             : 3
            ,hidPhase              : 1
            ,hidCopySakiSetteiTani : jCopySakiSetteiTani
            ,hidCopySakiCd         : jCopyTarget
		}
		
		//明細画面をｸﾘｱ
		$("#divMeisai").html('');
		
		$("#divMeisai").load("../tmfi50/meisai.asp", jdataMap
								, function(text, status) {
									// Wait画像非表示
									$("#Ajax_divWait").hide();
									if (!csjCallBack_CopyMeisai(text, status)){
										return;
									}
									//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
									$("#imgSearch").show();   // 検索実行ﾎﾞﾀﾝ
									$("#imgCopy").show();	  // 複写登録ﾎﾞﾀﾝ
									$("#imgUpdate").show();   // 更新ﾎﾞﾀﾝ
								}
							);
	//一括複写の場合、複写処理を実行
	} else {
		if (!confirm(MSG_COMF002)) {
			return;
		}

		var jCopyMotoSetteiTani = $("input[name=rdoCopyMotoSettingMode]:checked").val();
		var jCopyMotoGyotai = $("#idCopyMotoGyotaiSelector").val();
		var jCopyMotoTenpo = $("#idCopyMotoTenpoSelector").val();
		var jCopySakiSetteiTani = $("input[name=rdoCopySakiSettingMode]:checked").val();
	
		//パラメータ作成
		var jdataMap = {
			 CopyMotoSetteiTani  : jCopyMotoSetteiTani
			,CopyMotoGyotai      : jCopyMotoGyotai
			,CopyMotoTenpo       : jCopyMotoTenpo
			,CopySakiSetteiTani  : jCopySakiSetteiTani
			,CopyTarget          : jCopyTarget
		}

		// Wait画像表示
		$("#Ajax_divWait").show();

		//複写登録実行
		$("#divCopyMessage").load("copy_execute.asp", jdataMap
									,function(responseText, status, XMLHttpRequest) {
										// Wait画像非表示
										$("#Ajax_divWait").hide();
										if (!csjCallBack_CopyPopup(responseText,status)){
											return;
										}
										$("#divCopyMotoInfo").hide();
										$("#divKensakuJouken").hide();
										$("#divKensakuReset").hide();
										$("#divKensakuKekka").hide();
										$("#imgRegistration_Copy").hide();
										$("#divAll").hide();
										$("#divCopyMessage").show();
										if (responseText.indexOf("<% = MSG_INF001 %>") != -1) {
											//明細画面をｸﾘｱ
											$("#divMeisai").html('');
										}
										csSetPopupSize();	
									}
								);
	}
}

//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
var jValue;
	// 設定単位
	jValue = csGetCookie("CopyMotoSettingMode");
	if (jValue == "") {
		jValue = 1;
	}
	$("#rdoCopyMotoSettingMode_" + jValue).attr("checked", "checked");
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
var jValue;
	// 設定単位
	jValue = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	csSetCookie("CopyMotoSettingMode", jValue);
}

//=================================================
// コールバック(明細画面表示時)
//=================================================
function csjCallBack_CopyMeisai(text, status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　}

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjCopySetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		$("#divMeisai").html('');
		alert(MSG_ERR010);
		return false;
	}
}

//==========================================
// Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
//==========================================
function asjCopySetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="200px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}

//=================================================
// コールバック(ポップアップ編集時)
//=================================================
function csjCallBack_CopyPopup(text,status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}

	if (status == "success") {
		// 通信成功
		return true;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}
-->
</script>
<%
End Sub
%>