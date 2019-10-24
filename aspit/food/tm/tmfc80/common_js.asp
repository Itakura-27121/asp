<!-- common_js.asp -->
<%
Response.Buffer = True
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名		: common_js.asp
'*  機能概要		: 共通JavaScript関数
'*  備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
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

//-- 入力チェック
<%	Call csFuncIsBlank %>		//-- ブランクチェック
//<%	Call csFuncChkZenkaku %>	//-- 全角チェック
//<%	Call csFuncChkDate %>		//-- 日付妥当性チェック
//<%	Call csFuncIsNumeric2 %>	//-- 数値チェック（桁指定あり）
<%	Call csFuncChkLength %>		//-- 文字数をカウント(全角は2文字)
<%	Call csFuncChkSQL %>		//-- SQL文チェック
<%	Call csFuncToHankaku %>		//-- 全角文字から半角文字へ変換
<%	Call csFuncIsCode %>		//-- コードチェック(数字のみ許可)
<%	Call csFuncNumcompare %>	//-- 数値大小比較チェック

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
    
	// ○コマンド左側
	// 新規登録ボタン押下時処理
	$("#imgNew").click(function(){
		asjNew();
	});
	
	// 再検索ボタン押下時処理
	$("#imgSearchAgain").click(function(){
		asjSearch();
	});
	
	// ○コマンド右側
	// 登録ボタン押下時処理
	$("#imgInsert").click(function(){
		asjInsert();
	});
	
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
		
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
	});

	// 複写登録ボタン押下時処理
	$("#imgCopy").click(function(){
		asjCopy();
	});
	
	// リセットボタン押下時処理
	$("#imgReset").click(function(){
		asjReset();
	});

	/*
		初期ロード処理
	*/
	//-- コマンドボタン表示制御
	$("#imgDelete").toggle(<% = cfBoolToJs(apblnImgDeleteVisible) %>);
	$("#imgCopy").toggle(<% = cfBoolToJs(apblnImgCopyVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(apblnImgUpdateVisible) %>);
	$("#imgInsert").toggle(<% = cfBoolToJs(apblnImgInsertVisible) %>);

	if (<%= apstrPhase %> == P_CON_PHASE_SEARCH ){
		asjLoadCookieData();
		//管理区分検索部レイヤ表示
		setTimeout('cfOpenPopup("divSearchMasterArea")',300);
	}
})


//------ ○コマンド左側
/**
 *機能概要：新規登録処理呼び出し
 */
function asjNew() {
	frmMain.hidPhase.value = P_CON_PHASE_NEW;
	frmMain.submit();
	return true;
}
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
/**
 *機能概要：複写登録び出し
 */
function asjCopy() {
	frmMain.hidPhase.value = P_CON_PHASE_COPY;
	frmMain.submit();
	return true;
}



//------ ○メイン画面のボタン
/**
 *機能概要：入力リセット
 */
function asjReset() {
var xConfirm;
	
	frmMain.reset();
}


//------ ○コマンド右側
/**
 *機能概要：登録処理呼び出し
 */
function asjInsert() {
    
	// 管理区分登録画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}
	
	//確認メッセージ
	if (!confirm(MSG_COMF002)) {
	    return;
	}
	
	//登録処理呼び出し
	frmMain.hidPhase.value		= P_CON_PHASE_INSERT;
	frmMain.hidMasterCd.value	= frmMain.selMasterCd.value;
	frmMain.submit();
	return true;
}
/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
    
    // 管理区分登録画面の入力内容チェック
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
 *機能概要：管理区分登録画面の入力内容チェック処理
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckInput() {
 
	//-- 管理区分CD
	if (frmMain.selMasterCd != undefined) {
		//ブランクチェック
		if (!csFuncIsBlank(frmMain.selMasterCd,"管理区分CD")) {
			return false;
		}
		//管理区分CDを全角から半角へ変換
		if (!csFuncToHankaku(frmMain.selMasterCd)) {
			return false;
		}
		//数値チェック
		if (!csFuncIsCode(frmMain.selMasterCd)) {
			return false;
		}
		//桁数チェック
		if (!csFuncChkLength(frmMain.selMasterCd,2)){
			return false;
		}
	}
	//-- 管理区分名称
	if (frmMain.selMasterNm.value != undefined) {

	    //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selMasterNm);
/*	    var xValue = frmMain.selMasterNm.value;
	    while(xValue.search('[,]')!=-1){
		    xValue=xValue.replace(',', '');
	    }
*/	    //ブランクチェック
	    if (!csFuncIsBlank(frmMain.selMasterNm,"管理区分名称")){
		    return false;
		}
		//桁数チェック
		if (!csFuncChkLength(frmMain.selMasterNm,50)){
			return false;
		}
	}
	
	return true;
}



//------ ○管理区分検索画面
/**
 *機能概要：Cookieロード
 */
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("SearchMaster_DispMaxCnt");
	if (xValue == "") {
		xValue = "15";
	}
	$("#selSearchMaster_DispMaxCnt").val(xValue);
	
	// 管理区分CDタイプ
	xValue = csGetCookie("SearchMaster_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchMaster_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);
	
	// 管理区分名称タイプ
	xValue = csGetCookie("SearchMaster_NameType");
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
	csSetCookie("SearchMaster_DispMaxCnt", xValue);
	
	// 管理区分CDタイプ
	xValue = $("input[name=rdoSearchMaster_CodeType]:checked").val();
	csSetCookie("SearchMaster_CodeType", xValue);
	
	// 管理区分名称タイプ
	xValue = $("input[name=rdoSearchMaster_NameType]:checked").val();
	csSetCookie("SearchMaster_NameType", xValue);
}


/**
 *機能概要：ページをクリアする
 * (従業員検索画面)
 */
function asjSearchMaster_Clear() {

	$("#search_Master_divMeisaiBlock").html("");
	$("#search_Master_divWait").hide();
	frmSearchMaster.reset();
	
	//SelectBox TextBox の値を全て初期値に
	$("#txtSearchMaster_CodeFrom").val("");
	$("#txtSearchMaster_CodeTo").val("");
	$("#txtSearchMaster_Name").val("");
	
	asjLoadCookieData();
}


/**
 *機能概要：検索条件復活
 * (管理区分検索画面)
 */
function asjSearchMaster_ShowCondition() {
	$("#search_Master_divMeisaiBlock").html("");
	$("#search_Master_divWait").hide();
	$("#search_Master_div_search_condition_tbl").toggle(true);
	$("#imgSearchMasterSearchAgain").toggle(false);
}


/**
 *機能概要：管理区分CD値指定切り替え対応
 * (管理区分検索画面)
 *
 * @param xCodeType 管理区分CD値指定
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
 * (管理区分検索画面)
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

	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	csFuncToHankaku(frmSearchMaster.txtSearchMaster_CodeFrom);
	// 数値チェック(From)
	if (!csFuncIsCode(frmSearchMaster.txtSearchMaster_CodeFrom, 1)) {
		return;
	}
	//桁数チェック(From)
	if (frmSearchMaster.txtSearchMaster_CodeFrom > 99){
	    return;
	}
	
	//管理区分CD  範囲指定時
	if ($("input[name=rdoSearchMaster_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchMaster.txtSearchMaster_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmSearchMaster.txtSearchMaster_CodeTo, 1)) {
			return;
		}
		//桁数チェック(To)
		if (frmSearchMaster.txtSearchMaster_CodeTo > 99){
	    	return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmSearchMaster.txtSearchMaster_CodeFrom, frmSearchMaster.txtSearchMaster_CodeTo)) {
			return;
		}
	}
	
	//管理区分名称
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchMaster.txtSearchMaster_Name);
	//桁数チェック(名称)
	if (!csFuncChkLength(frmSearchMaster.txtSearchMaster_Name,50)){
		return;
	}

	// 検索条件の隠し項目へのセット
	asjSetSearchCondition();
	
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

	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	//ｻｰﾊﾞとﾛｰｶﾙで、以下の記述を使い分け(上がｻｰﾊﾞ、下がﾛｰｶﾙ)
	//, Name			: EscapeSJIS(xName)
	//, Name			: xName
	$("#search_Master_divMeisaiBlock").load
		(  "../tmfc80/search_vbs.asp #divSearchResult"
		 , {
		      KigyoCd		: xKigyoCode
		    , CodeFrom		: xCodeFrom
			, CodeTo		: xCodeTo
			, CodeType		: xCodeType
			, Name			: EscapeSJIS(xName)
			, NameType		: xNameType
			, DispMaxCnt	: xDispMaxCnt
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
		   }
		 , function(text, status) {asjSearchMaster_CallBack(text, status);}
		);
	
	//Cookie保存
	asjSaveCookieData();
	
}


/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 * (管理区分検索画面)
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
		//alert(text);
	}
	// 検索ボタンを使用可能に
	$("#imgSubSearch").css("opacity", "1");
	$("#imgSubClear").css("opacity", "1");
}


/**
 *機能概要：管理区分選択画面の選択処理
 * (管理区分検索画面)
 *
 * @param xKigyoCd 企業CD
 * @param xMasterCd 管理区分CD
 */
function asjChoiceMaster(xKigyoCd, xMasterCd) {
	frmMain.hidPhase.value = P_CON_PHASE_SELECT;
	frmMain.hidKigyoCd.value = xKigyoCd;
	frmMain.hidMasterCd.value = xMasterCd;
	frmMain.submit();
}


/**
 *機能概要：検索条件の保持
 * (管理区分検索画面)
 */
function asjSetSearchCondition() {

	frmMain.hidSearchDispMaxCnt.value  = $("#selSearchMaster_DispMaxCnt").val();
	frmMain.hidSearchSelKigyoCd.value  = $("#idKigyoSelector").val();
	frmMain.hidSearchMasterCdFrom.value = $("#txtSearchMaster_CodeFrom").val();
	frmMain.hidSearchMasterCdTo.value   = $("#txtSearchMaster_CodeTo").val();
	frmMain.hidSearchCdType.value	   = $("input[name=rdoSearchMaster_CodeType]:checked").val();
	frmMain.hidSearchMasterNm.value	   = $("#txtSearchMaster_Name").val();
	frmMain.hidSearchNmType.value	   = $("input[name=rdoSearchMaster_NameType]:checked").val();
	frmMain.hidSearchExecFlg.value     = 1;
		
	// 以下はオブジェクト存在時のみセット
	if ($("#idKigyoSelector").val() != undefined) {
		frmMain.hidSearchSelKigyoCd.value = $("#idKigyoSelector").val();
	}
		
	// 検索押下フラグを戻す
	frmMain.hidSearchClickFlg.value = 0;
}


/**
 *機能概要：ページ遷移処理（前のデータ）
 * (管理区分検索画面)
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
 * (管理区分検索画面)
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
 * (従業員検索画面)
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
 * (管理区分検索画面)
 */
function asjSearchAgainExecute(jSearchClickFlg) {
	var jSearchExecFlg  = $("#hidSearchExecFlg").val();
	var jRecNo = $("#hidSearchRecNo").val();
	var jHoukou = $("#hidSearchHoukou").val();
	
	if(jSearchExecFlg == "1" && jSearchClickFlg == "1"){
		asjSearchMaster_Begin(jHoukou,jRecNo);
	}
}


-->
</script>
