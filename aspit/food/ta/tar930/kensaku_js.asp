<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.4.10 新規作成 by 佐藤
'************************************************************************

%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
var P_CON_LAYERTOP  = "100"				// 検索レイヤーのTOP位置
var P_CON_LAYERLEFT = "100"				// 検索レイヤーのLEFT位置

var P_CON_PHASE_SELECT_TENPO = "1"		// キャンペーン店舗セレクト
var P_CON_PHASE_SEARCH_CAMPAIN = "2"	// キャンペーン名選択画面
var P_CON_PHASE_SEARCH_TENPO = "3"		// キャンペーン登録店舗選択画面
var P_CON_PHASE_SEARCH_MAIN = "4"		// メイン画面検索実行時


$(function () {

 
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    
		    //企業ｾﾚｸﾄを表示する
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}
			//店舗ｾﾚｸﾄを表示する
			if ($("#idTenpoSelector_c").length > 0){
				$("#idTenpoSelector_c").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
    
 
    // キャンペーン名選択ボタン押下時処理
    $(".CampaignSearchAreaOpener").click(function(){
		asDispList(P_CON_PHASE_SEARCH_CAMPAIN);
    })    
   
    
    // キャンペーン登録店舗選択ボタン押下時処理
    $(".TenpoSearchAreaOpenerC").click(function(){
		
		//キャンペーン名選択チェック
		if (frmKensaku.hidCampaignCd.value == "" ) {
			alert("キャンペーンを選択してください");
		}else{
			asDispList(P_CON_PHASE_SEARCH_TENPO);
		}

    })
    
   
    // 期間指定のラジオボタン変更時処理
    $("*[name=rdoDateKikan]").click(function(){
		switch ($(this).val()) {
			case "1": // 単日指定
				$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").attr("disabled", true);
				$("#idCalenderTo1").hide();
				$("#idCalenderTo2").show();
				break;
			case "2": // 範囲指定
				$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").removeAttr("disabled");
				$("#idCalenderTo1").show();
				$("#idCalenderTo2").hide();
				break;
		}

    })    

	if ($("#divKensaku").size() != 0) {
		if (frmKensaku.hidFcKbn.value ==0) {
			//ｼﾞｰｻﾞｰSVRログイン時は処理しない
			asjLoadTenpoSelect();
		}
	}


})

//=================================================
// ■メイン画面用
//=================================================

//=================================================
// 店舗セレクトボックスをキャンペーンコードで絞り込み
//=================================================
function asjLoadTenpoSelect(){

	// 店舗セレクト無効化
	$("#idTenpoSelector_c").attr("disabled", "disabled");
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});

	$("#idTenpoSelector_c").load
		("../tar930/meisai.asp"
		 , {  hidCampaignCd		: frmKensaku.hidCampaignCd.value
			, hidReqKigyoCd		: frmKensaku.hidReqKigyoCd.value
		    , ProcessMode		: P_CON_PHASE_SELECT_TENPO
           }
         , function(text, status) {afLoadTenpoSelectc_CallBack(text, status);}
        );
}

// 店舗セレクトの再読込み(コールバック)
function afLoadTenpoSelectc_CallBack(text, status) {

	if (status == "success") {
		// 店舗セレクト無効化解除
		$("#idTenpoSelector_c").removeAttr("disabled");
		// 店舗セレクト変更イベント
		$("#idTenpoSelector_c").trigger("change");
	
	}

}
//曜日名表示
function afGetYoubi_F()
{
	<% csGetDayname "frmKensaku.selFromYear", _
					"frmKensaku.selFromMonth", _
					"frmKensaku.selFromDay","idFromYoubi" %>
	return true;
}

function afGetYoubi_T()
{
	<% csGetDayname "frmKensaku.selToYear", _
					"frmKensaku.selToMonth", _
					"frmKensaku.selToDay","idToYoubi" %>
	return true;
}
// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){


	// 入力チェック
	if (!afItemChk(P_CON_PHASE_SEARCH_MAIN)){
		return false;
	}
	
	// 検索条件の保持(出力パターン)
	if (frmKensaku.hidTenpoKbn.value == "1"){
	//本部
		frmKensaku.hidOutputPtn.value = $("input[name=rdoPattern]:checked").val();
	}else{
	//店舗
		frmKensaku.hidOutputPtn.value = frmKensaku.rdoPattern.value;
	}
		
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	asjExecute(jBtnMode, 1);
	
 }
 
  /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jBtnMode, jWkCreateFlg){
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jWkCreateFlg:0 ････ Wkを作成しない
	// jWkCreateFlg:1 ････ Wkを作成する 
	
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jTenpoCd = '';			// 検索対象店舗CD
	var jPattern = '';			// 出力パターン

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jDispHeader = '';		// 表示期間


	// 選択店舗
	if (frmKensaku.hidTenpoKbn.value == "1"){
	//本部
		jMeisaiTenpo = asjGetMultipleValue(frmKensaku.selTenpo);
	}else{
	//店舗
		jMeisaiTenpo = frmKensaku.selTenpo.value;
	}
	
	// 出力パターン
	jPattern = frmKensaku.hidOutputPtn.value;

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(jWkCreateFlg == 0){
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
	}
	

	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
        
	jLoad = "#divMeisai";
	
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	

	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
        $(jLoad).load
		(  "../tar930/crw.asp"
		 , {
			YearF				: frmKensaku.selFromYear.value
		   ,MonthF				: frmKensaku.selFromMonth.value
		   ,DayF				: frmKensaku.selFromDay.value
		   ,YearT				: frmKensaku.selToYear.value
		   ,MonthT				: frmKensaku.selToMonth.value
		   ,DayT				: frmKensaku.selToDay.value
		   ,CampaignCd			: frmKensaku.hidCampaignCd.value
		   ,CampaignNm			: EscapeSJIS($("#lblCampaignNm").text())
		   ,CampaignDateF		: frmKensaku.hidCampaignDateF.value
		   ,CampaignDateT		: frmKensaku.hidCampaignDateT.value
		   ,selTenpoList		: jMeisaiTenpo
		   ,hidReqKigyoCd		: frmKensaku.hidReqKigyoCd.value
 		   ,rdoDateKikan		: $("input[name=rdoDateKikan]:checked").val()
 		   ,rdoPattern			: jPattern
		   ,wkCreateFlg         : jWkCreateFlg
 		   ,wkCreateDate        : jWkCreateDate
  		   ,dispMode            : jBtnMode
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
		   ,hidPage			    : csGetCookie('hidPage')
		   ,hidDate				: csGetCookie('hidDate')
		   ,hidTime			    : csGetCookie('hidTime')	   
        }
         , function(text, status) {asjExecute_CallBack(text, status);}
        ); 
        
        /*
        	,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value	
        */
       
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　} else {
	
		if (status == "success") {
			// 通信成功
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
		}
	}
	
    //ie6で画面遷移から戻ってきた時に店舗selectが残るので開いて閉じる
	// $("#divKensaku").toggle();
	// $("#divKensaku").toggle();	
	

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);  // 検索実行ボタン
	asjSetImgPrevDisplay(1);	 // プレビューボタン
	asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
}
 
// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
// ==========================================
function asjGetMultipleValue(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';

	if (jLength > 0){
		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return '0';
		}
	
		for (var jIdx=0; jIdx < jLength; jIdx++){
	
			if (vObject[jIdx].selected == true){
			//選択されている
				if (jValueTxt == ''){
					jValueTxt = jValueTxt + vObject[jIdx].value;
				} else {
					jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
				}
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	return jValueTxt;
}

//=================================================
// ■キャンペーン検索画面用
//=================================================
//入力チェック
function afItemChk(xPhase) {

<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncChkDate %>		//日付チェック  
<%	Call csFuncDatecompare %>   //日付大小チェック
<%	Call csFuncIsCode %>		//コードチェック　
<%	Call csFuncChkLength %>		//コードチェック
<%	Call csFuncChkSQL %>		//コードチェック
<%	Call csFuncNumcompare %>	//コードチェック　　

var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;
var xDateF
var xDateT


	if (xPhase == P_CON_PHASE_SEARCH_CAMPAIN) {
	//===============================//
	// ◆キャンペーン名選択画面
	//===============================//

		/*----------------------- */
		/* キャンペーン期間(FROM) */
		/*----------------------- */
		//年の入力チェック
		if (!csFuncIsBlank(frmSearchCampaign.selFromYear, '年(FROM)')){ return false; }

		//全角文字から半角文字へ変換
		csFuncToHankaku(frmSearchCampaign.selFromYear);
	
		//年の数値チェック
		if (!csFuncIsNumeric(frmSearchCampaign.selFromYear, '年(FROM)')){ return false; }
		
		if (frmSearchCampaign.selFromYear.value < J_MIN_YEAR){
			frmSearchCampaign.selFromYear.focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < frmSearchCampaign.selFromYear.value){
			frmSearchCampaign.selFromYear.focus();
			alert(MSG_ERR012);
			return false;
		}

		//日付の妥当性チェック
		if (!csFuncChkDate(frmSearchCampaign.selFromYear,frmSearchCampaign.selFromMonth,frmSearchCampaign.selFromDay)){ return false; }

		/*---------------------- */
		/* キャンペーン期間(TO)  */
		/*---------------------- */
		if (frmSearchCampaign.selToYear.value != "" || frmSearchCampaign.selToMonth.value != "0" || frmSearchCampaign.selToDay.value != "0") {
			// 年月日1つでも入力があればブランクチェックを行う
			if (!csFuncIsBlank(frmSearchCampaign.selToYear, 'キャンペーン期間(TO)')){ return false; }
		}
		
		if (frmSearchCampaign.selToYear.value != "") {
			
			if (frmSearchCampaign.selToMonth.value == "0") {
				alert("キャンペーン期間(TO)を入力してください");
				frmSearchCampaign.selToMonth.focus();
				return false;
			}
			
			if (frmSearchCampaign.selToDay.value == "0") {
				alert("キャンペーン期間(TO)を入力してください");
				frmSearchCampaign.selToDay.focus();
				return false;
			}
			
			//全角文字から半角文字へ変換
			csFuncToHankaku(frmSearchCampaign.selToYear);
	
			//年の数値チェック
			if (!csFuncIsNumeric(frmSearchCampaign.selToYear, '年(TO)')){ return false; }
			
			if (frmSearchCampaign.selToYear.value < J_MIN_YEAR){
				frmSearchCampaign.selToYear.focus();
				alert(MSG_ERR012);
				return false;
			}
	
			if (J_MAX_YEAR < frmSearchCampaign.selToYear.value){
				frmSearchCampaign.selToYear.focus();
				alert(MSG_ERR012);
				return false;
			}
			
			//年・月・日のいずれか一つでも入力があれば、妥当性のチェック
			if (frmSearchCampaign.selToYear.value != "" | frmSearchCampaign.selToMonth.value != "0" | frmSearchCampaign.selToDay.value != "0") {
				//日付の妥当性チェック
				if (!csFuncChkDate(frmSearchCampaign.selToYear,frmSearchCampaign.selToMonth,frmSearchCampaign.selToDay)){ return false; }
			}
			
			//大小チェック
			if (!csFuncDatecompare(frmSearchCampaign.selFromYear,frmSearchCampaign.selFromMonth,frmSearchCampaign.selFromDay,
								   frmSearchCampaign.selToYear,frmSearchCampaign.selToMonth,frmSearchCampaign.selToDay)) {
				return false;
			}
		}

		/*------------------------- */
		/* キャンペーンコード(FROM) */
		/*------------------------- */
		// 全角から半角へ変更(From)
		csFuncToHankaku(frmSearchCampaign.txtCodeFrom);

		// 数値チェック(From)
		if (!csFuncIsCode(frmSearchCampaign.txtCodeFrom, 1)) {return false;}


		/*----------------------- */
		/* キャンペーンコード(TO) */
		/*----------------------- */
		if (frmSearchCampaign.txtCodeTo.value != "") {
	
			// 全角から半角へ変更
			csFuncToHankaku(frmSearchCampaign.txtCodeTo);
			
			// 数値チェック
			if (!csFuncIsCode(frmSearchCampaign.txtCodeTo, 1)) {return false;}
			
			// 大小比較チェック
			if (!csFuncNumcompare(frmSearchCampaign.txtCodeFrom, frmSearchCampaign.txtCodeTo)) {return false;}
		}

		/*----------------------- */
		/* キャンペーン名称       */
		/*----------------------- */
		// Byteチェック
		if (!csFuncChkLength(frmSearchCampaign.txtName, 50)) {return false;}
	
		// Sqlチェック
		csFuncChkSQL(frmSearchCampaign.txtName);
	
	
	}else if (xPhase == P_CON_PHASE_SEARCH_MAIN) {
	//===============================//
	// ◆メイン画面検索実行時
	//===============================//
	
		/*----------------------- */
		/* キャンペーン名 */
		/*----------------------- */
		if (frmKensaku.hidCampaignCd.value == "") {
			alert("キャンペーンを選択してください");
			return false;
		}

		/*----------------------- */
		/* キャンペーン期間(FROM) */
		/*----------------------- */
		
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.selFromYear);
		
		//年の入力チェック(ブランク)
		if (!csFuncIsBlank(frmKensaku.selFromYear, '年(FROM)')){ return false; }
		
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.selFromYear, '年(FROM)')){ return false; }
		
		if (frmKensaku.selFromYear.value < J_MIN_YEAR){
			frmKensaku.selFromYear.focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < frmKensaku.selFromYear.value){
			frmKensaku.selFromYear.focus();
			alert(MSG_ERR012);
			return false;
		}
		
		//日付の妥当性チェック
		if (!csFuncChkDate(frmKensaku.selFromYear,frmKensaku.selFromMonth,frmKensaku.selFromDay)){ return false; }

		/*---------------------- */
		/* キャンペーン期間(TO)  */
		/*---------------------- */
		//範囲指定を選択している場合のみTOのチェック
		if ($("input[name=rdoDateKikan]:checked").val() == "2") {
	
			//全角文字から半角文字へ変換
			csFuncToHankaku(frmKensaku.selToYear);
			
			//年の入力チェック(ブランク)
			if (!csFuncIsBlank(frmKensaku.selToYear, '年(TO)')){ return false; }
			
			//年の数値チェック
			if (!csFuncIsNumeric(frmKensaku.selToYear, '年(TO)')){ return false; }
			
			if (frmKensaku.selToYear.value < J_MIN_YEAR){
				frmKensaku.selToYear.focus();
				alert(MSG_ERR012);
				return false;
			}
	
			if (J_MAX_YEAR < frmKensaku.selToYear.value){
				frmKensaku.selToYear.focus();
				alert(MSG_ERR012);
				return false;
			}
			
			//日付の妥当性チェック
			if (!csFuncChkDate(frmKensaku.selToYear,frmKensaku.selToMonth,frmKensaku.selToDay)){ return false; }
			
			//大小チェック
			if (!csFuncDatecompare(frmKensaku.selFromYear,frmKensaku.selFromMonth,frmKensaku.selFromDay,
								   frmKensaku.selToYear,frmKensaku.selToMonth,frmKensaku.selToDay)) {
				return false;
			}
		}
	
		//指定期間がキャンペーン期間内かのチェック
		xDateF = frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value
		
		if ($("input[name=rdoDateKikan]:checked").val() == "1") {
			xDateT = xDateF
		}else{
			xDateT = frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value
		}
		
		
		if (xDateF < frmKensaku.hidCampaignDateF.value || frmKensaku.hidCampaignDateT.value < xDateT){
			frmKensaku.selFromYear.focus();
			alert("キャンペーン期間内で指定してください");
			return false;
		}

		
		// 店舗選択ﾁｪｯｸ
		if (frmKensaku.selTenpo.value==''){
			alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
			return false;
		}

	
	}else if (xPhase == P_CON_PHASE_SEARCH_TENPO) {
	//===============================//
	// ◆キャンペーン登録店舗選択画面
	//===============================//

	
	//共通関数の方でやってるから多分いらない
	
		/*------------------------- */
		/* 店舗コード(FROM) */
		/*------------------------- */
/*
		// 全角から半角へ変更(From)
		csFuncToHankaku(frmTenpoListSearch.txtCodeFrom);

		// 数値チェック(From)
		if (!csFuncIsCode(frmTenpoListSearch.txtCodeFrom, 1)) {return false;}

*/
		/*----------------------- */
		/* 店舗コード(TO) */
		/*----------------------- */
/*
		if (frmTenpoListSearch.txtCodeTo.value != "") {
	
			// 全角から半角へ変更
			csFuncToHankaku(frmTenpoListSearch.txtCodeTo);
			
			// 数値チェック
			if (!csFuncIsCode(frmTenpoListSearch.txtCodeTo, 1)) {return false;}
			
			// 大小比較チェック
			if (!csFuncNumcompare(frmTenpoListSearch.txtCodeFrom, frmTenpoListSearch.txtCodeTo)) {return false;}
		}
*/

		/*----------------------- */
		/* 店舗名称       */
		/*----------------------- */
/*
		// Byteチェック
		if (!csFuncChkLength(frmTenpoListSearch.txtName, 50)) {return false;}
	
		// Sqlチェック
		csFuncChkSQL(frmTenpoListSearch.txtName);
*/
	
	}
	
	return true;

}


/**
 *機能概要：キャンペーン検索ボタン押下処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch_Begin(xHoukou, xRcdNumber) {

	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch_c").css("opacity") != "1") {
		return;
	}

	// 入力チェック
	if (!afItemChk(P_CON_PHASE_SEARCH_CAMPAIN)){
		return false;
	}

	// ボタン使用不可
	$("#imgSubClear_c").css("opacity", "0.3");
	$("#imgSubSearch_c").css("opacity", "0.3");


	// 検索条件のCookie保存
	//表示件数
	csSetCookie("SelDispMax_2",frmSearchCampaign.selSearch_DispMaxCnt.value);
	
	// Wait画像表示
	$("#idAjaxWaitGif_C").show();
	
	
	// 明細クリア 
	$("#search_divMeisaiBlock").html("");
	
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});

	
	// 明細ページ読込み開始	
	$("#search_divMeisaiBlock").load
		(  "../tar930/meisai.asp  #divCampaignSearchResult"
		 , {  ProcessMode	: P_CON_PHASE_SEARCH_CAMPAIN
			, DispMaxCnt	: $("#selSearch_DispMaxCnt").val()
			, selKigyoCd	: frmSearchCampaign.selKigyoList.value
			, CYearF		: $("#idFromYear_C").val()
			, CYearT		: $("#idToYear_C").val()
			, CMonthF		: $("#idFromMonth_C").val()
			, CMonthT		: $("#idToMonth_C").val()
			, CDAYF			: $("#idFromDay_C").val()
			, CDAYT			: $("#idToDay_C").val()
			, CCodeF		: frmSearchCampaign.txtCodeFrom.value
			, CCodeT		: frmSearchCampaign.txtCodeTo.value
			, CName			: EscapeSJIS(frmSearchCampaign.txtName.value)
			, selTenpoCd	: frmSearchCampaign.selTenpo.value
			, Houkou		: xHoukou
			, RcdNumber		: xRcdNumber
		   }
		 , function(text, status) {asjSearch_CallBack(text, status, P_CON_PHASE_SEARCH_CAMPAIN );}
		);
	
		
}


// キャンペーンリンク選択時処理
// 親画面にキャンペーン名と対象期間をセット 
function afOnClickSelected_CampaignLink(xCampaignCd,xCampaignNm,xDateF,xDateT,xKigyoCd) {
var xYear = "";
var xMonth = "";
var xDay = "";


	//画面項目にセット
	$("#lblCampaignNm").text(xCampaignNm);
		
	xYear = xDateF.substr(0,4);
	xMonth = xDateF.substr(5,2);
	xDay = xDateF.substr(8,2);
	
	$("#idFromYear").val(xYear);
	$("#idFromMonth").val(xMonth);
	$("#idFromDay").val(xDay);

	xYear = xDateT.substr(0,4);
	xMonth = xDateT.substr(5,2);
	xDay = xDateT.substr(8,2);
	
	$("#idToYear").val(xYear);
	$("#idToMonth").val(xMonth);
	$("#idToDay").val(xDay);
	
	//隠し項目にセット
	$("#hidCampaignCd").val(xCampaignCd);
	$("#hidCampaignDateF").val(xDateF);
	$("#hidCampaignDateT").val(xDateT);
	$("#hidReqKigyoCd").val(xKigyoCd);
	
	cfClosePopup();
	
	//キャンペーン登録店舗名セレクトボックスのデータを読み込みなおし
	asjLoadTenpoSelect();
	
}

//曜日名表示
function afGetYoubi_CF()
{
	<% csGetDayname "frmSearchCampaign.selFromYear", _
					"frmSearchCampaign.selFromMonth", _
					"frmSearchCampaign.selFromDay","idFromYoubi_C" %>
	return true;
}
function afGetYoubi_CT()
{
	<% csGetDayname "frmSearchCampaign.selToYear", _
					"frmSearchCampaign.selToMonth", _
					"frmSearchCampaign.selToDay","idToYoubi_C" %>
	return true;
}

//=================================================
// ■店舗検索画面用
//=================================================

// 店舗検索処理
function afExecuteTenpoSearch(xHoukou, xStartNum) {
var xTenpoSearch_DispMaxCnt;
var xTenpoSearch_CodeFrom;
var xTenpoSearch_CodeTo;
var xTenpoSearch_Name;


	// ボタン使用不可
	$("#imgSubClear_t").css("opacity", "0.3");
	$("#imgSubSearch_t").css("opacity", "0.3");


	// 検索条件のCookie保存
	//表示件数
	csSetCookie("SelDispMax_3",frmTenpoListSearch.selDispNum.value);

	
	// 検索用値を取得
	xTenpoSearch_DispMaxCnt = frmTenpoListSearch.selDispNum.value;
	xTenpoSearch_CodeFrom   = frmTenpoListSearch.txtCodeFrom.value;
	xTenpoSearch_CodeTo     = frmTenpoListSearch.txtCodeTo.value;
	xTenpoSearch_Name       = EscapeSJIS(frmTenpoListSearch.txtName.value);
	
	
	// 待ち画像表示
    $("#idAjaxWaitGif").show();
    
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoSearchArea_MeisaiWrapper").load
		(  "../tar930/meisai.asp  #divTenpoSearchResult"
		
		 , {  ProcessMode		: P_CON_PHASE_SEARCH_TENPO
		    , CodeFrom			: xTenpoSearch_CodeFrom
		    , CodeTo			: xTenpoSearch_CodeTo
		    , CName				: xTenpoSearch_Name
		    , DispMaxCnt		: xTenpoSearch_DispMaxCnt
		    , KensakuHoukou		: xHoukou
		    , StartNum			: xStartNum
		    , SelectedVal		: $("#idTenpoSelector_c").val() + ""
			, hidCampaignCd		: frmKensaku.hidCampaignCd.value
			, hidReqKigyoCd		: frmKensaku.hidReqKigyoCd.value  
		   }
         , function(text, status) {asjSearch_CallBack(text, status, P_CON_PHASE_SEARCH_TENPO);}
        );
        
        
} 

// 店舗複数選択のチェックボックス押下時処理
function afOnChangeTenpoMultiSelectCheckBox(xObj) {

	if (xObj.checked == true) {
		$("#idTenpoSelectoeOption_" + xObj.value).attr("selected", "selected");
		// "選択無し"の選択を外す
		$("#idTenpoSelectoeOption_0").removeAttr("selected");
	} else {
		$("#idTenpoSelectoeOption_" + xObj.value).removeAttr("selected");
		// 選択店舗が存在しない場合は"選択無し"を選択する
		if ($("#idTenpoSelector_c").val() == null) {
			$("#idTenpoSelectoeOption_0").attr("selected", "selected");
		}
	}
}

// 店舗複数選択のチェックボックスボタンを全選択する
function afTenpoMultiSelectCheckBox_AllCheck() {
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").attr("checked", true);
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
		afOnChangeTenpoMultiSelectCheckBox($(this)[0]);
	});
}

// 店舗複数選択のチェックボックスボタンを全選択解除する
function afTenpoMultiSelectCheckBox_AllCheckOff() {
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").removeAttr("checked");
	$("#idTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
		afOnChangeTenpoMultiSelectCheckBox($(this)[0]);
	});
}
//=================================================
// ■検索画面共通分
//=================================================
/**
 * 機能概要：選択画面の表示
 */
function asDispList(xPhase)
{

	asjClearSubWin(xPhase);
	
	if (xPhase == P_CON_PHASE_SEARCH_CAMPAIN) {
	//キャンペーン名選択画面
	
		cfOpenPopup("divDispCampaignListArea", P_CON_LAYERTOP, P_CON_LAYERLEFT);
		
	}else{
	//キャンペーン登録店舗選択画面
	
		cfOpenPopup("idTenpoSearchArea_C", P_CON_LAYERTOP, P_CON_LAYERLEFT);
	
	}
	
}

/**
 *機能概要：Cookieからの初期設定値ロード
 */
function asjCookieLoad(xPhase) {
var jSelVal;
	
	
	// クッキーの値を取得(表示件数)
	jSelVal = csGetCookie("SelDispMax_" + xPhase);
	if (jSelVal == ''){jSelVal=10}

	if(xPhase == P_CON_PHASE_SEARCH_CAMPAIN){
	// キャンペーン名選択画面
		frmSearchCampaign.selSearch_DispMaxCnt.value = jSelVal;	
	}else{
	// キャンペーン登録店舗選択画面
		frmTenpoListSearch.selDispNum.value = jSelVal;	
	}

}


function asjClearSubWin(xPhase) {

	if(xPhase == P_CON_PHASE_SEARCH_CAMPAIN){
	// キャンペーン名選択画面
		// 明細部をクリア
		frmSearchCampaign.reset();
		$("#search_divMeisaiBlock").html("");
		$("#idAjaxWaitGif_C").hide();
		afGetYoubi_CF();
		afGetYoubi_CT();
	}else{
	// キャンペーン登録店舗選択画面
		frmTenpoListSearch.reset();
		$("#idTenpoSearchArea_MeisaiWrapper").html("");
		$("#idAjaxWaitGif").hide();
	}
	
	asjCookieLoad(xPhase);

}

/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 * @param phase  処理フェーズ
 */
function asjSearch_CallBack(text, status, phase) {
var WaiteGifNm = "";
var imgSearchNm = "";
var imgClearNm = "";


	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	if (phase == P_CON_PHASE_SEARCH_CAMPAIN) {
	//キャンペーン名選択画面
	
		WaiteGifNm = "#idAjaxWaitGif_C";
		imgSearchNm = "#imgSubSearch_c"
		imgClearNm = "#imgSubClear_c"
	
	}else{
	//キャンペーン登録店舗選択画面
		WaiteGifNm = "#idAjaxWaitGif";
		imgSearchNm = "#imgSubSearch_t"
		imgClearNm = "#imgSubClear_t"
	}
	
	// Wait画像非表示
	$(WaiteGifNm).hide();
	
	if (status == "success") {
		// 通信成功		
		//画面ｻｲｽﾞを設定
		csSetPopupSize();
		
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました。");
	}
	
	// ボタン使用可
	$(imgSearchNm).css("opacity", "1");
	$(imgClearNm).css("opacity", "1");

}


/**
 *機能概要：ページ遷移処理（ページセレクトボックス変更）
 */
function asjMovePage(xPhase ,xPage) {

var xDispMaxCnt = 0;

	if (xPhase == P_CON_PHASE_SEARCH_CAMPAIN) {
	//キャンペーン名選択画面
		xDispMaxCnt = $("#selSearch_DispMaxCnt").val();
		asjSearch_Begin(1,  xDispMaxCnt * (xPage - 2));
	}else{
	//キャンペーン登録店舗選択画面
		xDispMaxCnt = $("#selDispNum").val();
		afExecuteTenpoSearch(1,  xDispMaxCnt * (xPage - 2));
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
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}


// ==========================================
// 機能概要: Body onload時処理
// ==========================================
function asjOnLoad(vErrCd)
{
	// 初期表示にエラーが発生している場合、
	// コマンドボタンや出力条件指定ボタンを非表示にする
	
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ表示制御
		asjSetImgKensakuDisplay(0);
		asjSetImgPrevDisplay(0);
		asjSetImgPdfSetDisplay(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
	}
}


// ==========================================
// 機能概要: 検索フォームリセット処理
// ==========================================
function asjFrmKensakuReset()
{
	// フォームリセット
	frmKensaku.reset();
	frmKensaku.rdoDateKikan[1].click();
	
	// 曜日再セット
	afGetYoubi_F();
	afGetYoubi_T();
	
	// キャンペーン名のリセット
	var xCampaignNm = frmKensaku.hidCampaignNm.value;
	$("#lblCampaignNm").text(xCampaignNm);

	// 店舗ｾﾚｸﾄﾎﾞｯｸｽの絞込み(店舗ログイン時実施しない)
	if (frmKensaku.hidTenpoKbn.value == "1"){
		if (frmKensaku.hidFcKbn.value == '0') {
			// 本部ログイン時はテンポセレクトボックスを戻す
			asjLoadTenpoSelect();
		} else {
			// ジー・ザー・SVRの場合は中身を空にする
			var len = frmKensaku.idTenpoSelector_c.length;
			for (var jIdx=len-1; jIdx>=0; jIdx--){
				frmKensaku.idTenpoSelector_c.options[jIdx] = null;
			}
		}
	}
}

-->
</script>
<%
End Sub
%>

