<!-- common_js.asp -->
<%
Response.Buffer = True
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名		: common_js.asp
'*  機能概要		: 共通JavaScript関数
'*  備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂 
'************************************************************************
%>

<script Language="JavaScript">
<!--

//-- ブラウザの戻るボタンを無効化
history.forward();

//-- フェイズ（apstrPhase）
var P_CON_PHASE_SEARCH	     = "0"	//検索開始
var P_CON_PHASE_SELECT	     = "1"	//検索結果表示
var P_CON_PHASE_NEW		     = "2"	//新規登録
var P_CON_PHASE_COPY	     = "4"	//複写登録
var P_CON_PHASE_RETRY	     = "5"	//更新失敗リトライ
var P_CON_PHASE_DELETE    	 = "7"	//削除
var P_CON_PHASE_INSERT	     = "8"	//登録
var P_CON_PHASE_UPDATE	     = "9"	//更新
var P_CON_PHASE_ABORT		 = "10"	//FatalError
var P_CON_PHASE_SEARCH_NOHIN = "11"	//納品先検索

//-- 入力チェック
<%	Call csFuncIsBlank %>		//-- ブランクチェック
<%	Call csFuncChkLength %>		//-- 文字数をカウント(全角は2文字)
<%	Call csFuncChkSQL %>		//-- SQL文チェック
<%	Call csFuncToHankaku %>		//-- 全角文字から半角文字へ変換
<%	Call csFuncIsCode %>		//-- コードチェック(数字のみ許可)
<%	Call csFuncNumcompare %>	//-- 数値大小比較チェック
<%	Call csFuncChkSyokuzaiCd %>	//-- 全角文字から半角文字へ変換
/**
 *機能概要：コマンドボタン定義
 */
$(function() {
    
	// ○コマンド左側
	// 再検索ボタン押下時処理
	$("#imgSearchAgain").click(function(){
		asjSearch();
	});

	// 検索ボタン押下時処理
	$("#imgSearch").click(function(){
		asjSearchNohin();
	});

	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
		
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
	});
	
	// リセットボタン押下時処理
	$("#imgReset").click(function(){
		asjReset();
	});

	// 表示変更時処理
	$("#rdoSearchMaster_DispType_0").click(function(){
		asjOnChangeDispType(true);
	});
	$("#rdoSearchMaster_DispType_1").click(function(){
		asjOnChangeDispType(true);
	});
	$("#rdoSearchMaster_DispType_2").click(function(){
		asjOnChangeDispType(false);
	});
	/*
		初期ロード処理
	*/
	//-- コマンドボタン表示制御
	if (<%= apstrPhase %> != P_CON_PHASE_ABORT ){
		$("#imgDelete").toggle(<% = cfBoolToJs(apblnImgDeleteVisible) %>);
		$("#imgUpdate").toggle(<% = cfBoolToJs(apblnImgUpdateVisible) %>);
	}else{
		$("#imgNew").toggle(false);
		$("#imgSearchAgain").toggle(false);
		$("#imgDelete").toggle(false);
		$("#imgUpdate").toggle(false);
	}

	if (<%= apstrPhase %> == P_CON_PHASE_SEARCH ){
		asjLoadCookieData();
		//納品先検索部レイヤ表示
		setTimeout('cfOpenPopup("divSearchMasterArea")',300);
	}
	
	//-- 店舗・部門セレクト表示制御
	if ($("input[name=rdoSearchMaster_DispType]:checked").val() == "2"){
		asjOnChangeDispType(false);
	}else{
		asjOnChangeDispType(true);
	}
})


//------ ○コマンド左側
/**
 *機能概要：再検索処理呼び出し
 */
function asjSearch() {

	frmMain.hidPhase.value = P_CON_PHASE_SEARCH;
	
	// 再検索実行時、ﾌﾗｸﾞを設定
	frmMain.hidSearchClickFlg.value = "1";
	frmMain.submit();
	return true;
}

//------ ○メイン画面のボタン
/**
 *機能概要：入力リセット
 */
function asjReset() {
	
	frmMain.reset();
	
	// 納品先検索結果のクリア
	if (frmMain.selMasterCd) {
		frmMain.selMasterCd.value = "";
		frmMain.selMasterNm.value = "";
		frmMain.selAddressNm.value = "";
		frmMain.rdoCenterFee[1].checked = true;
		frmMain.selMasterCd.disabled = false;
		frmMain.selMasterNm.disabled = false;
		frmMain.selAddressNm.disabled = false;
		frmMain.rdoCenterFee[0].disabled = false;
		frmMain.rdoCenterFee[1].disabled = false;
		frmMain.hidSearchResult.value = "";
	}

	$("#idMessage").html("");
}

/**
 *機能概要：更新処理呼び出し
 */
function asjSearchNohin() {
    
    // 納品先登録画面の入力内容チェック
	if (!asjCheckSearch()) {
		return;
	}

	//検索処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_SEARCH_NOHIN;
	frmMain.submit();
	return true;
}

//------ ○コマンド右側
/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
    
    // 納品先登録画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}
	
	//確認メッセージ
	if (!confirm(MSG_COMF003)) {
		return;
	}
	
	//更新処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_UPDATE;
	frmMain.submit();
	return true;
}
/**
 *機能概要：削除処理呼び出し
 */
function asjDelete() {

	//確認メッセージ
	if (!confirm(MSG_COMF004)) {
		return;
	}
	
	//削除処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_DELETE;
	frmMain.submit();
	return true;
}


/**
 *機能概要：納品先登録画面の入力内容チェック処理
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckInput() {
 
	//-- 納品先CD
	if (frmMain.selMasterCd != undefined) {
	
		//ブランクチェック
		if (!csFuncIsBlank(frmMain.selMasterCd,"納品先CD")) {
			return false;
		}
		//納品先CDを全角から半角へ変換
		if (!csFuncToHankaku(frmMain.selMasterCd)) {
			return false;
		}
		if (!csFuncChkSyokuzaiCd(frmMain.selMasterCd, "納品先CD", false)) {
			return false;
		}
		frmMain.hidMasterCd.value = frmMain.selMasterCd.value;
		//半角英数チェック
		if (!asjIsHankakuEisu(frmMain.selMasterCd)) {
			return false;
		}
		//桁数チェック
		if (!csFuncChkLength(frmMain.selMasterCd,10)){
			return false;
		}
	}
	
	//-- 納品先名称
	if (frmMain.selMasterNm.value != undefined) {

	    //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selMasterNm);
	    //ブランクチェック
	    if (!csFuncIsBlank(frmMain.selMasterNm,"納品先名称")){
		    return false;
		}
		
		//桁数チェック
		if (!csFuncChkLength(frmMain.selMasterNm,50)){
			return false;
		}
	}

	//-- 納品先住所
	if (frmMain.selAddressNm.value != undefined) {

	    //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selAddressNm);
	    //ブランクチェック
	    if (!csFuncIsBlank(frmMain.selAddressNm,"納品先住所")){
		    return false;
		}
		
		//桁数チェック
		if (!csFuncChkLength(frmMain.selAddressNm,100)){
			return false;
		}
	}

	return true;
}

/**
 *機能概要：納品先登録画面の入力内容チェック処理(検索時)
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckSearch() {
 
	//-- 納品先CD
	if (frmMain.selMasterCd != undefined) {
	
		//ブランクチェック
		if (!csFuncIsBlank(frmMain.selMasterCd,"納品先CD")) {
			return false;
		}
		//納品先CDを全角から半角へ変換
		if (!csFuncToHankaku(frmMain.selMasterCd)) {
			return false;
		}
		if (!csFuncChkSyokuzaiCd(frmMain.selMasterCd, "納品先CD", false)) {
			return false;
		}
		frmMain.hidMasterCd.value = frmMain.selMasterCd.value;
		//半角英数チェック
		if (!asjIsHankakuEisu(frmMain.selMasterCd)) {
			return false;
		}
		//桁数チェック
		if (!csFuncChkLength(frmMain.selMasterCd,10)){
			return false;
		}
	}
	return true;
}

//------ ○納品先検索画面
/**
 *機能概要：Cookieロード
 */
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("kSearchMaster_DispMaxCnt");
	if (xValue == "") {
		xValue = "15";
	}
	$("#selSearchMaster_DispMaxCnt").val(xValue);
	
	// 納品先CDタイプ
	xValue = csGetCookie("kSearchMaster_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchMaster_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);
	
	// 納品先名称タイプ
	xValue = csGetCookie("kSearchMaster_NameType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchMaster_NameType]").val([xValue]);
}


/**
 *機能概要：Cookie保存
 */
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selSearchMaster_DispMaxCnt").val();
	csSetCookie("kSearchMaster_DispMaxCnt", xValue);
	
	// 納品先CDタイプ
	xValue = $("input[name=rdoSearchMaster_CodeType]:checked").val();
	csSetCookie("kSearchMaster_CodeType", xValue);
	
	// 納品先名称タイプ
	xValue = $("input[name=rdoSearchMaster_NameType]:checked").val();
	csSetCookie("kSearchMaster_NameType", xValue);
}


/**
 *機能概要：ページをクリアする
 * (納品先検索画面)
 */
function asjSearchMaster_Clear() {

	$("#search_Master_divMeisaiBlock").html("");
	$("#search_Master_divWait").hide();
	frmSearchMaster.reset();
	
	//SelectBox TextBox の値を全て初期値に
	$("#txtSearchMaster_CodeFrom").val("");
	$("#txtSearchMaster_CodeTo").val("");
	$("#txtSearchMaster_Name").val("");
	$("#idTenpoSelector").val("0");
	cfLoadBumonSelect();

	//表示を「店舗＋部門順」(初期値)に
	//$("input[name=rdoSearchMaster_DispType]:checked").val("0");
	document.getElementById('rdoSearchMaster_DispType_0').checked = true;
	asjOnChangeDispType(true);
	
	asjLoadCookieData();
}


/**
 *機能概要：検索条件復活
 * (納品先検索画面)
 */
function asjSearchMaster_ShowCondition() {
	$("#search_Master_divMeisaiBlock").html("");
	$("#search_Master_divWait").hide();
	$("#search_Master_div_search_condition_tbl").toggle(true);
	$("#imgSearchMasterSearchAgain").toggle(false);
}

/**
 *機能概要：表示指定切り替え対応
 * (納品先検索画面)
 *
 * @param xDiasp 表示/非表示指定
 */
function asjOnChangeDispType(xDiasp) {
	$("#idSelTenpoHeader").toggle(xDiasp);
	$("#idSelTenpoField").toggle(xDiasp);
	$("#idTenpoSelector").toggle(xDiasp);
	$("#idSelBumonHeader").toggle(xDiasp);
	$("#idSelBumonField").toggle(xDiasp);
	$("#idBumonSelector").toggle(xDiasp);
}


/**
 *機能概要：納品先CD値指定切り替え対応
 * (納品先検索画面)
 *
 * @param xCodeType 納品先CD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchMaster_CodeTo").attr("disabled","disabled");
		$("#txtSearchMaster_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchMaster_CodeTo").removeAttr("disabled");
		$("#txtSearchMaster_CodeTo").removeClass("txtDisabled");
	}
}


/**
 *機能概要：検索押下処理
 * (納品先検索画面)
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearchMaster_Begin(xHoukou, xRcdNumber) {
var xKigyoCode;
var xDispMaxCnt;
var xCodeFrom;
var xCodeTo;
var xCodeType;
var xName;
var xNameType;
var xCenterFee;

var xDispType;	// 表示
var xTenpoCd;	// 店舗CD
var xBumonCd;	// 部門CD

	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	csFuncToHankaku(frmSearchMaster.txtSearchMaster_CodeFrom);
	if (!csFuncChkSyokuzaiCd(frmSearchMaster.txtSearchMaster_CodeFrom, "納品先CD", true)){
		return;
	}

	// 半角英数チェック(From)
	if (!asjIsHankakuEisu(frmSearchMaster.txtSearchMaster_CodeFrom)) {
		return;
	}
		
	//納品先CD  範囲指定時
	if ($("input[name=rdoSearchMaster_CodeType]:checked").val() == 1) {
	
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchMaster.txtSearchMaster_CodeTo);
		if (!csFuncChkSyokuzaiCd(frmSearchMaster.txtSearchMaster_CodeTo, "納品先CD", true)){
			return;
		}
		// 半角英数チェック(To)
		if (!asjIsHankakuEisu(frmSearchMaster.txtSearchMaster_CodeTo)) {
			return;
		}
		
		if (isNaN(frmSearchMaster.txtSearchMaster_CodeFrom.value) == false && isNaN(frmSearchMaster.txtSearchMaster_CodeTo.value) == false){
			// 大小比較チェック(数値)
			if (!csFuncNumcompare(frmSearchMaster.txtSearchMaster_CodeFrom, frmSearchMaster.txtSearchMaster_CodeTo)) {
				return;
			}
		}else{
			// 大小比較チェック(文字)
			if (!asjCmpHankakuEisu(frmSearchMaster.txtSearchMaster_CodeFrom, frmSearchMaster.txtSearchMaster_CodeTo)) {
				return;
			}
		}
		
	}
	
	//納品先名称
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchMaster.txtSearchMaster_Name);
	
	//桁数チェック(名称)
	if (!csFuncChkLength(frmSearchMaster.txtSearchMaster_Name,50)){
		return;
	}

	// 検索条件の隠し項目へのセット
	asjSetSearchCondition(xHoukou);
	
	// Wait画像表示
	$("#search_Master_divWait").show();
	// 明細クリア
	$("#search_Master_divMeisaiBlock").html("");
	// 検索ボタン、クリアボタンを使用不可に設定
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xKigyoCode  = $("#idKigyoSelector").val();
	xCodeFrom	= $("#txtSearchMaster_CodeFrom").val();
	xCodeTo		= $("#txtSearchMaster_CodeTo").val();
	xCodeType	= $("input[name=rdoSearchMaster_CodeType]:checked").val();
	xName		= $("#txtSearchMaster_Name").val();
	xNameType	= $("input[name=rdoSearchMaster_NameType]:checked").val();
	xDispMaxCnt = $("#selSearchMaster_DispMaxCnt").val();
	xDispType	= $("input[name=rdoSearchMaster_DispType]:checked").val();
	xCenterFee	= $("input[name=rdoSearchMaster_CenterFee]:checked").val();

	// 店舗CD・部門CD
	if ($("#idTenpoSelector").val() != null){
		xTenpoCd	= $("#idTenpoSelector").val();
	}else{
		xTenpoCd	= $("#idSelect_Tenpo_InitValue").val();
	}
	if ($("#idBumonSelector").val() != null){
		xBumonCd	= $("#idBumonSelector").val();
	}else{
		xBumonCd	= $("#idSelect_Bumon_InitValue").val();
	}

	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	//ｻｰﾊﾞとﾛｰｶﾙで、以下の記述を使い分け(上がｻｰﾊﾞ、下がﾛｰｶﾙ)
	//, Name			: EscapeSJIS(xName)
	//, Name			: xName
	$("#search_Master_divMeisaiBlock").load
		(  "../tmfi60/search_vbs.asp #divSearchResult"
		 , {
		      KigyoCd		: xKigyoCode
		    , CodeFrom		: xCodeFrom
			, CodeTo		: xCodeTo
			, CodeType		: xCodeType
			, Name			: EscapeSJIS(xName)
			, NameType		: xNameType
			, CenterFee		: xCenterFee
			, DispMaxCnt	: xDispMaxCnt
			, DispType		: xDispType
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
			, TenpoCd		: xTenpoCd
			, BumonCd		: xBumonCd
		   }
		 , function(text, status) {asjSearchMaster_CallBack(text, status);}
		);
	
	//Cookie保存
	asjSaveCookieData();
	
}


/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 * (納品先検索画面)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjSearchMaster_CallBack(text, status) {

	// Wait画像非表示
	$("#search_Master_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
	    return false;
	}
	
	if (status == "success") {
		// 通信成功
		if (text.indexOf("selSearchMasterPage") >= 0) {
			// 検索条件を隠す
			$("#search_Master_div_search_condition_tbl").toggle(false);
			$("#imgSearchMasterSearchAgain").toggle(true);
		}
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
	// 検索ボタンを使用可能に
	$("#imgSubSearch").css("opacity", "1");
	$("#imgSubClear").css("opacity", "1");
}

/**
 *機能概要：納品先選択画面の選択処理(店舗＋部門順 or 店舗＋納品先順)
 * (納品先検索画面)
 *
 * @param xKigyoCd  企業CD
 * @param xTenpoCd  店舗CD
 * @param xBumonCd  部門CD
 * @param xMasterCd 納品先CD
 * @param xDispType 表示
 */
function asjChoiceTBumonNohin(xKigyoCd, xTenpoCd, xBumonCd, xMasterCd, xDispType) {
	frmMain.hidPhase.value			= P_CON_PHASE_SELECT;
	frmMain.hidSearchDispType.value = xDispType;
	frmMain.hidKigyoCd.value		= xKigyoCd;
	frmMain.hidTenpoCd.value		= xTenpoCd;
	frmMain.hidBumonCd.value		= xBumonCd;
	frmMain.hidMasterCdFirst.value	= xMasterCd;
	frmMain.submit();
}

/**
 *機能概要：納品先選択画面の選択処理(納品先マスタ)
 * (納品先検索画面)
 *
 * @param xKigyoCd 企業CD
 * @param xMasterCd 納品先CD
 * @param xDispType 表示
 */
function asjChoiceMaster(xKigyoCd, xMasterCd, xDispType) {
	frmMain.hidPhase.value			= P_CON_PHASE_SELECT;
	frmMain.hidSearchDispType.value = xDispType;
	frmMain.hidKigyoCd.value		= xKigyoCd;
	frmMain.hidMasterCd.value		= xMasterCd;
	frmMain.hidMasterCdFirst.value	= "";
	frmMain.submit();
}


/**
 *機能概要：検索条件の保持
 * (納品先検索画面)
 */
function asjSetSearchCondition(jHoukou) {

	frmMain.hidSearchDispMaxCnt.value	= $("#selSearchMaster_DispMaxCnt").val();
	frmMain.hidSearchDispType.value		= $("input[name=rdoSearchMaster_DispType]:checked").val();
	frmMain.hidSearchSelKigyoCd.value	= $("#idKigyoSelector").val();
	frmMain.hidSearchMasterCdFrom.value	= $("#txtSearchMaster_CodeFrom").val();
	frmMain.hidSearchMasterCdTo.value	= $("#txtSearchMaster_CodeTo").val();
	frmMain.hidSearchCdType.value		= $("input[name=rdoSearchMaster_CodeType]:checked").val();
	frmMain.hidSearchMasterNm.value		= $("#txtSearchMaster_Name").val();
	frmMain.hidSearchNmType.value		= $("input[name=rdoSearchMaster_NameType]:checked").val();
	frmMain.hidSearchCenterFee.value		= $("input[name=rdoSearchMaster_CenterFee]:checked").val();
	frmMain.hidSearchExecFlg.value		= 1;
	
	frmMain.hidSearchHoukou.value		= jHoukou;

	// 店舗・部門用
	if ($("#idTenpoSelector").val() != null){
		frmMain.hidSearchTenpoCd.value	= $("#idTenpoSelector").val();
	}else{
		frmMain.hidSearchTenpoCd.value	= $("#idSelect_Tenpo_InitValue").val();
	}
	if ($("#idBumonSelector").val() != null){
		frmMain.hidSearchBumonCd.value	= $("#idBumonSelector").val();
	}else{
		frmMain.hidSearchBumonCd.value	= $("#idSelect_Bumon_InitValue").val();
	}
		
	// 以下はオブジェクト存在時のみセット
	if ($("#idKigyoSelector").val() != undefined) {
		frmMain.hidSearchSelKigyoCd.value = $("#idKigyoSelector").val();
	}
		
	// 検索押下フラグを戻す
	frmMain.hidSearchClickFlg.value = 0;
}


/**
 *機能概要：ページ遷移処理（前のデータ）
 * (納品先検索画面)
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearchMaster_RcdNumber").val();
	
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 2;
	
	asjSearchMaster_Begin(2, xRcdNumber);
}


/**
 *機能概要：ページ遷移処理（次のデータ）
 * (納品先検索画面)
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearchMaster_RcdNumber").val();
	
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 1;
	
	asjSearchMaster_Begin(1, xRcdNumber);
}


/**
 *機能概要：ページ遷移処理（指定ページ）
 * (納品先検索画面)
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#hidSearchMaster_DispMaxCnt").val();

	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xDispMaxCnt * (xPage - 2);
	frmMain.hidSearchHoukou.value = 1;
	
	asjSearchMaster_Begin(1,  xDispMaxCnt * (xPage - 2));
}


/**
 *機能概要：検索条件の保持
 * (納品先検索画面)
 */
function asjSearchAgainExecute(jSearchClickFlg) {
	var jSearchExecFlg  = $("#hidSearchExecFlg").val();
	var jRecNo = $("#hidSearchRecNo").val();
	var jHoukou = $("#hidSearchHoukou").val();
	
	if(jSearchExecFlg == "1" && jSearchClickFlg == "1"){
		asjSearchMaster_Begin(jHoukou,jRecNo);
	}
}

/**
 *機能概要：半角英数チェック
 * (納品先検索画面)
 */
function asjIsHankakuEisu(jVal){
	if(jVal.value.match(/[^0-9A-Za-z]+/) == null){
		return true;
	}else{
		alert("半角英数で入力してください。")
		jVal.focus()
		return false;
	}
} 

/**
 *機能概要：半角英数範囲チェック
 * (納品先検索画面)
 */
function asjCmpHankakuEisu(jValFrom, jValTo){
	if (jValFrom.value != "" && jValTo.value != ""){
		if(jValFrom.value > jValTo.value){
			alert("範囲指定が誤っています")
			jValFrom.focus();
			return false;
		}
	}
	return true;
} 

-->
</script>
