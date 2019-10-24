<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev12.5.25 新規作成 by 佐藤
'************************************************************************

%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<script Language="JavaScript">
<!--
var P_CON_LAYERTOP  = "100";			// 検索レイヤーのTOP位置
var P_CON_LAYERLEFT = "100";			// 検索レイヤーのLEFT位置


var P_CON_PHASE_SEARCH = "1";			// 検索実行

var P_CON_PHASE_INSERT = "2";			// 新規登録
var P_CON_PHASE_COPY = "3";				// 複写登録

var P_CON_PHASE_SELECT_CAMPAIN	= "4";	// キャンペーン選択時
var P_CON_PHASE_SELECT_TENPO	= "5";	// 店舗選択時

var P_CON_PHASE_UPDATE_INSERT	= "6";	// 更新(新規登録)
var P_CON_PHASE_UPDATE_COPY		= "7";	// 更新(複写登録)
var P_CON_PHASE_UPDATE_CAMPAIN	= "8";	// 更新(キャンペーン選択時)
var P_CON_PHASE_UPDATE_TENPO	= "9";	// 更新(店舗選択時)

var P_CON_PHASE_DELETE			= "10";	// 削除

var P_CON_PHASE_TENPOCHANGE		= "11";	// メニュー参照店舗変更時
var P_CON_PHASE_CAMPAIN_REROAD	= "12";	// キャンペーン名再読み込み処理

var J_MIN_YEAR = 1900;					//入力年(MIN値)
var J_MAX_YEAR = 2999;					//入力年(MAX値)

<%	Call csFuncIsBlank %>				//必須チェック
<%	Call csFuncToHankaku %>				//全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>				//数値チェック
<%	Call csFuncIsNumeric2 %>			//数値チェック
<%	Call csFuncChkDate %>				//日付チェック  
<%	Call csFuncDatecompare %>			//日付大小チェック
<%	Call csFuncIsCode %>				//コードチェック　
<%	Call csFuncChkLength %>				//桁数チェック
<%	Call csFuncChkSQL %>				//SQL文チェック

$(function () {

var xDateF = '';
var xDateT = '';

    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    
			
			//店舗ｾﾚｸﾄを表示する
			if ($("#idTenpoSelector").length > 0){
				$("#idTenpoSelector").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });

    // 新規登録ボタン押下時処理
	$("#imgInsert").click(function(){
		afjLoadToroku(P_CON_PHASE_INSERT,"","","","","","");
	});

    // 複写登録ボタン押下時処理
	$("#imgCopy").click(function(){
		xDateF = frmToroku.selFromYear.value + "/" + frmToroku.selFromMonth.value + "/" + frmToroku.selFromDay.value
		xDateT = frmToroku.selToYear.value + "/" + frmToroku.selToMonth.value + "/" + frmToroku.selToDay.value
		
		afjLoadToroku(P_CON_PHASE_COPY,frmToroku.txtCode.value,frmToroku.txtName.value,xDateF,xDateT,frmToroku.hidselMenuTepo.value,"");
	});
	
	
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		afUpdate(frmToroku.phase.value);
	});

    // 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		afDelete();
	});
	
   
    // 期間指定のラジオボタン変更時処理
    $("*[name=rdoDateKikan]").click(function(){
		switch ($(this).val()) {
			case "1": // 単日指定
			
				$("#idTargetKikanArea_To").css("display","none");
				break;
				
			case "2": // 範囲指定
			
				$("#idTargetKikanArea_To").css("display","");
				break;
		}

    }) 
   
    //メニュー参照店舗変更時
    $("#selMenuTepo").live("change", function(){
		//
		if (frmMeisai.menuCnt.value != "0") {
			afLoadMenu();
		}
		
    })
	
})

function afLoadMenu(){
var xMenuCnt = '';
var xMenuCd = '';
var xMenuNm = '';
var xHanbaisu = '';
	
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});

	//ﾒﾆｭｰ件数
	xMenuCnt = Number($("#idMenuAllCnt").val());


	for (var jIdx=0; jIdx < xMenuCnt; jIdx++){
	
		if ($("#lblMenuCd"+ jIdx).size() != 0){
		//選択されている
			if (xMenuCd == ''){
				xMenuCd = xMenuCd + $("#lblMenuCd"+ jIdx).text();
				
				if ($("#idHanbaisu"+ jIdx).val() == "") {
					xHanbaisu = xHanbaisu + "0";
				}else{
					xHanbaisu = xHanbaisu + $("#idHanbaisu"+ jIdx).val();
				}
							
			} else {
				xMenuCd = xMenuCd + ',' + $("#lblMenuCd"+ jIdx).text();
				if ($("#idHanbaisu"+ jIdx).val() == '') {
					xHanbaisu = xHanbaisu + ',' + "0";
				}else{
					xHanbaisu = xHanbaisu + ',' + $("#idHanbaisu"+ jIdx).val();
				}				
			}
		}
	}

	$("#divMenuTable").load
		("toroku.asp"
		 , {  phase				: P_CON_PHASE_TENPOCHANGE
			, CampaignCd		: frmToroku.txtCode.value
		    , YearF				: frmToroku.selFromYear.value
		    , MonthF			: frmToroku.selFromMonth.value
		    , DayF				: frmToroku.selFromDay.value
		    , YearT				: frmToroku.selToYear.value
		    , MonthT			: frmToroku.selToMonth.value
		    , DayT				: frmToroku.selToDay.value
			, MenuTenpoCd		: frmToroku.selMenuTepo.value
			, MenuCnt			: $("#idMenuCnt").val()
			, MenuCd			: xMenuCd
			, Hanbaisu			: xHanbaisu
           }
         , function(text, status) {afLoadMenu_CallBack(text, status);}
        );
}

//登録画面表示(コールバック)
function afLoadMenu_CallBack(text, status) {
	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {

	
		}
	}
}

// ==========================================
// 機能概要: 削除ボタン押下時処理
// ==========================================
function afDelete() {


	if (confirm("削除します。よろしいですか？")==false){
		return false;
	}

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});


	// ﾁｪｯｸOK･･･更新処理実行
	$("#divMeisai").load
		("toroku.asp #divTorokuTable" 
		 , {  phase				: P_CON_PHASE_DELETE
			, CampaignCd		: frmToroku.txtCode.value
          }
         , function(text, status) {afUpdate_CallBack(text, status);}
        );	
	
	
	return true;
}
// ==========================================
// 機能概要: 更新ボタン押下時処理
// ==========================================
function afUpdate(pPhase) {
var xPhase;
var xMsg = '';

var xTenpoCnt = '';
var xTenpoCd = '';
var xTenpoNm = '';
var xTenpoChk = '';

var xMenuCnt = '';
var xMenuCd = '';
var xMenuNm = '';
var xHanbaisu = '';


	// 入力ﾁｪｯｸ
	if (!afItemChk(pPhase)){
		return false;
	}
	
	xMsg = "更新します。よろしいですか？";
	
	if (pPhase == P_CON_PHASE_INSERT || pPhase == P_CON_PHASE_COPY) {
	// 新規登録/複写登録
		xMsg = "登録します。よろしいですか？";
	}

	if (pPhase == P_CON_PHASE_SELECT_CAMPAIN) {
	// キャンペーン選択時
		xMsg = "メニュー反映選択店舗に、目標販売数が上書きされますがよろしいですか？";
	}
		
	//pPhaseによってメッセージが違う
	if (confirm(xMsg)==false){
		return false;
	}


	// Wait画像表示
	$("#Ajax_divWait").show();

	xPhase = Number(pPhase) + 4;


	//店舗件数
	xTenpoCnt = Number($("#idTenpoAllCnt").val());
	
	for (var jIdx=0; jIdx < xTenpoCnt; jIdx++){

		if ($("#lblTenpoCd"+ jIdx).size() != 0){
		//選択されている
			if (xTenpoCd == ''){
			
				if (pPhase != P_CON_PHASE_SELECT_TENPO) {
				//店舗選択時以外はラベル
					xTenpoCd = $("#lblTenpoCd"+ jIdx).text();
					xTenpoNm = $("#lblTenpoNm"+ jIdx).text();
				
				}else{
				//店舗選択時は隠し項目
					xTenpoCd = $("#lblTenpoCd"+ jIdx).val();
					xTenpoNm = $("#lblTenpoNm"+ jIdx).val();
				}
				
				if (pPhase == P_CON_PHASE_SELECT_CAMPAIN) {
				//キャンペーン選択時
					xTenpoChk = $("#idChkTenpo"+ jIdx).attr("checked");
				}else{
					xTenpoChk = "true";
				}
				
			} else {
			
				xTenpoCd = xTenpoCd + ',' + $("#lblTenpoCd"+ jIdx).text();
				xTenpoNm = xTenpoNm + ',' + $("#lblTenpoNm"+ jIdx).text();
				
				if (pPhase == P_CON_PHASE_SELECT_CAMPAIN) {
				//キャンペーン選択時
					xTenpoChk = xTenpoChk + ',' + $("#idChkTenpo"+ jIdx).attr("checked");
				}else{
					xTenpoChk = xTenpoChk + ',' + "true";
				}
			}
		}
	}
	
	
	//ﾒﾆｭｰ件数
	xMenuCnt = Number($("#idMenuAllCnt").val());

	for (var jIdx=0; jIdx < xMenuCnt; jIdx++){
	
		if ($("#lblMenuCd"+ jIdx).size() != 0){
		//選択されている
			if (xMenuCd == ''){
				xMenuCd = $("#lblMenuCd"+ jIdx).text();
				xMenuNm = $("#lblMenuNm"+ jIdx).text();
				if ($("#idHanbaisu"+ jIdx).val() == "") {
					xHanbaisu = "0";
				}else{
					xHanbaisu = $("#idHanbaisu"+ jIdx).val();
				}
				
			} else {
				xMenuCd = xMenuCd + ',' + $("#lblMenuCd"+ jIdx).text();
				xMenuNm = xMenuNm + ',' + $("#lblMenuNm"+ jIdx).text();
				
				if ($("#idHanbaisu"+ jIdx).val() == '') {
					xHanbaisu = xHanbaisu + ',' + "0";
				}else{
					xHanbaisu = xHanbaisu + ',' + $("#idHanbaisu"+ jIdx).val();
				}

			}
		}
	}

	//$("#divMeisai").html('');

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	
	// ﾁｪｯｸOK･･･更新処理実行
	$("#divMeisai").load
		("toroku.asp #divTorokuTable" 
		 , {  phase				: xPhase
			, CampaignCd		: frmToroku.txtCode.value
			, CampaignNm		: EscapeSJIS(frmToroku.txtName.value)
			, MenuTenpoCd		: frmToroku.selMenuTepo.value
		    , YearF				: frmToroku.selFromYear.value
		    , MonthF			: frmToroku.selFromMonth.value
		    , DayF				: frmToroku.selFromDay.value
		    , YearT				: frmToroku.selToYear.value
		    , MonthT			: frmToroku.selToMonth.value
		    , DayT				: frmToroku.selToDay.value
			, TenpoCnt			: $("#idTenpoCnt").val()
			, TenpoCd			: xTenpoCd
			, TenpoNm			: EscapeSJIS(xTenpoNm)
			, TenpoChk			: xTenpoChk
			, MenuCnt			: $("#idMenuCnt").val()
			, MenuCd			: xMenuCd
			, MenuNm			: EscapeSJIS(xMenuNm)
			, Hanbaisu			: xHanbaisu
          }
         , function(text, status) {afUpdate_CallBack(text, status);}
        );	
	
	
	return true;
}

//登録画面表示(コールバック)
function afUpdate_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {

		if (status == "success") {
	
			if (frmToroku.phase.value == P_CON_PHASE_INSERT || frmToroku.phase.value == P_CON_PHASE_COPY) {
			
				if (frmToroku.hidMessage.value != "") {
					asjSetImgUpdateDisplay(1);
					afGetYoubi_F();	
					afGetYoubi_T();
					return;
				}
			}
			
			asjSetImgCopyDisplay(0);
			asjSetImgUpdateDisplay(0);
			asjSetImgDeleteDisplay(0);
		
			
			//キャンペーン名リロード処理
			afLoadCampaign();
	
			//$("#idCampaignNm").toggle();
			$("#idCampaignNm").hide();
			$("#idCampaignNm").show();
	
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
		}
	}
}


//更新(削除)処理後、キャンペーン名をリロードする
function afLoadCampaign(){
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});

	$("#idCampaignNm").load
		("toroku.asp"
		 , {  phase		 : P_CON_PHASE_CAMPAIN_REROAD
			, CampaignCd : frmKensaku.selCampaignNm.value
           }
         , function(text, status) {afLoadCampaign_CallBack(text, status);}
        );
}

//キャンペーン名リロード(コールバック)
function afLoadCampaign_CallBack(text, status) {

	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {

	
		}
	}
}


// ==========================================
// 機能概要: 店舗追加ボタン押下時処理
// ==========================================
function afOpenTenpoPopup(){
	afInitializeTenpoSearchArea();
	$("#idBtnTenpoHanei").hide();
	cfOpenPopup("idTenpoSearchArea_C", P_CON_LAYERTOP, P_CON_LAYERLEFT);
}

// ==========================================
// 機能概要: メニュー追加ボタン押下時処理
// ==========================================
function afOpenMenuPopup(){

	afInitializeMenuSearchArea();
	$("#idBtnMenuHanei").hide();
	cfOpenPopup("idMenuSearchArea", P_CON_LAYERTOP, P_CON_LAYERLEFT);
}

// ==========================================
// 機能概要: 明細リンク押下時処理
// ==========================================
function afOnClickSelected_Link(xMode, xCampaignCd, xCampaignNm, xDateF, xDateT, xTenpoCd, xTenpoNm){
	afjLoadToroku(xMode, xCampaignCd, xCampaignNm, xDateF, xDateT,xTenpoCd, xTenpoNm);
}

//=================================================
// 機能概要: 登録入力画面表示
//=================================================
function afjLoadToroku(xMode, xCampaignCd, xCampaignNm, xDateF, xDateT,xTenpoCd, xTenpoNm){
	
	$("#divMeisai").html('');
	
	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgInsertDisplay(0);		// 新規登録ボタン
	asjSetImgCopyDisplay(0);		// 複写登録ボタン
	asjSetImgUpdateDisplay(0);		// 更新ボタン
	asjSetImgDeleteDisplay(0);		// 削除ボタン
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"GET"});
		

	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");

	$("#divMeisai").load
		("toroku.asp #divTorokuTable"
		 , {  phase				: xMode
			, CampaignCd		: xCampaignCd
			, CampaignNm		: EscapeSJIS(xCampaignNm)
			, DateF				: xDateF
			, DateT				: xDateT
			, TenpoCd			: xTenpoCd
			, TenpoNm			: EscapeSJIS(xTenpoNm)
           }
         , function(text, status) {afjLoadToroku_CallBack(text, status, xMode);}
        );
}

//登録画面表示(コールバック)
function afjLoadToroku_CallBack(text, status, xMode) {
	
	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {

		if (status == "success") {
			// 通信成功
			if(frmToroku.hidErrFlg.value == "") {
				
				asjSetImgKensakuDisplay(1);
				if (frmKensaku.hidTenpoKbn.value == "3"){
				//本部
					asjSetImgInsertDisplay(1);	// 新規登録ボタン
				}
			}

	
			if (xMode == P_CON_PHASE_INSERT) {
			//新規登録
				if(frmToroku.hidErrFlg.value == "") {
					asjSetImgUpdateDisplay(1);
					afGetYoubi_F();	
					afGetYoubi_T();
				}
			
			}else if (xMode == P_CON_PHASE_COPY) {
			//複写登録
				if(frmToroku.hidErrFlg.value == "") {
					asjSetImgUpdateDisplay(1);
					afGetYoubi_F();	
					afGetYoubi_T();
				}
			
			}else if (xMode == P_CON_PHASE_SELECT_CAMPAIN) {
			//キャンペーン選択時
				if(frmToroku.hidErrFlg.value == "") {
				
					asjSetImgCopyDisplay(1);
					asjSetImgUpdateDisplay(1);
					asjSetImgDeleteDisplay(1);
					afGetYoubi_F();	
					afGetYoubi_T();
				}
			
			}else if (xMode == P_CON_PHASE_SELECT_TENPO) {
			//店舗選択時
				if(frmToroku.hidErrFlg.value == "") {
					asjSetImgUpdateDisplay(1);
				}
			
			}
			
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
		}	
	}
	
	
}

//=================================================
// ■検索画面用
//=================================================
//曜日名表示
function afGetYoubi_Fk()
{
	<% csGetDayname "frmKensaku.selFromYear", _
					"frmKensaku.selFromMonth", _
					"frmKensaku.selFromDay","idFromYoubi_k" %>
	return true;
}
function afGetYoubi_Tk()
{
	<% csGetDayname "frmKensaku.selToYear", _
					"frmKensaku.selToMonth", _
					"frmKensaku.selToDay","idToYoubi_k" %>
	return true;
}
//=================================================
// ■登録画面用
//=================================================

function afGetYoubi_F()
{
	<% csGetDayname "frmToroku.selFromYear", _
					"frmToroku.selFromMonth", _
					"frmToroku.selFromDay","idFromYoubi" %>
	return true;
}
function afGetYoubi_T()
{
	<% csGetDayname "frmToroku.selToYear", _
					"frmToroku.selToMonth", _
					"frmToroku.selToDay","idToYoubi" %>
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
// 機能概要: ｺﾏﾝﾄﾞ(新規登録)ﾎﾞﾀﾝ表示切替
// ==========================================

function asjSetImgInsertDisplay(jFlg){
	if (jFlg == 0){
		$("#imgInsert").hide();
	}else{
		$("#imgInsert").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(複写登録)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgCopyDisplay(jFlg){
	if (jFlg == 0){
		$("#imgCopy").hide();
	}else{
		$("#imgCopy").show();
	}
}
// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(更新)ﾎﾞﾀﾝ表示切替
// ==========================================

function asjSetImgUpdateDisplay(jFlg){
	if (jFlg == 0){
		$("#imgUpdate").hide();
	}else{
		$("#imgUpdate").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(削除)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgDeleteDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDelete").hide();
	}else{
		$("#imgDelete").show();
	}
}

// ==========================================
// 機能概要: 検索押下時処理
// ==========================================
 function asjPrepareExecute(jBtnMode){

	// 入力チェック
	if (!afItemChk(P_CON_PHASE_SEARCH)){
		return false;
	}

	//クッキーに保存
	csSetCookie("DispMaxCnt_C",frmKensaku.selSearch_DispMaxCnt.value);
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgInsertDisplay(0);		// 新規登録ボタン
	asjSetImgCopyDisplay(0);		// 複写登録ボタン
	asjSetImgUpdateDisplay(0);		// 更新ボタン
	asjSetImgDeleteDisplay(0);		// 削除ボタン
	
	
	asjExecute(0, 0);
	
 }
 

/**
 *機能概要：ページ遷移処理（ページセレクトボックス変更）
 */
function asjMovePage(xPage) {

var xDispMaxCnt = 0;

	xDispMaxCnt = $("#selSearch_DispMaxCnt").val();
	asjExecute(1,  xDispMaxCnt * (xPage - 2));
	
} 
 
  /***
 * 機能概要:: 明細表示処理実行
  * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 ***/
 function asjExecute(xHoukou, xRcdNumber){
	
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jTenpoCd = '';			// 検索対象店舗CD

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jDispHeader = '';		// 表示期間


	// 選択店舗
	if (frmKensaku.hidTenpoKbn.value == "3"){
	//本部
		jMeisaiTenpo = asjGetMultipleValue(frmKensaku.selTenpo);
	}else{
	//店舗
		jMeisaiTenpo = frmKensaku.selTenpo.value;
	}


	$("#divMeisai").html('');
	

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
        
	jLoad = "#divMeisai";
	
	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
        $("#divMeisai").load
		(  "meisai.asp #divMeisaiTable"
		 , {
		    YearF				: frmKensaku.selFromYear.value
		   ,MonthF				: frmKensaku.selFromMonth.value
		   ,DayF				: frmKensaku.selFromDay.value
		   ,YearT				: frmKensaku.selToYear.value
		   ,MonthT				: frmKensaku.selToMonth.value
		   ,DayT				: frmKensaku.selToDay.value
		   ,CampaignCd			: frmKensaku.selCampaignNm.value
		   ,selTenpoList		: jMeisaiTenpo
 		   ,rdoDateKikan		: $("input[name=rdoDateKikan]:checked").val()
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
		   ,DispMaxCnt          : frmKensaku.selSearch_DispMaxCnt.value
		   ,Houkou				: xHoukou
		   ,RcdNumber			: xRcdNumber
		   
        }
         , function(text, status) {asjExecute_CallBack(text, status);}
        ); 
 
       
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
    //$("#divKensaku").toggle();

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);  // 検索実行ボタン
	
	if (frmKensaku.hidTenpoKbn.value == "3"){
	//本部
		asjSetImgInsertDisplay(1);	// 新規登録ボタン
	}
	
	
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
// 機能概要: 入力チェック
//=================================================
function afItemChk(xPhase) {


	if (xPhase == P_CON_PHASE_SEARCH) {
	//===============================//
	// ◆検索実行時
	//===============================//

		//キャンペーン期間(FROM)
		if(!afCheckCampaignPeriodFrom("frmKensaku")) {
			return false;
		}
		
		//範囲指定選択時
		if ($("input[name=rdoDateKikan]:checked").val() == "2") {
		
			//キャンペーン期間(TO)
			if(!afCheckCampaignPeriodTo("frmKensaku")) {
				return false;
			}
		
		}
	
		// 店舗選択ﾁｪｯｸ
		if (frmKensaku.selTenpo.value==''){
			alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
			return false;
		}		
	
	}else if (xPhase == P_CON_PHASE_INSERT || xPhase == P_CON_PHASE_COPY) {
	//===============================//
	// ◆更新(新規登録または複写登録)
	//===============================//
		
		//キャンペーンコード
		if(!afCheckCampaignCode()) {
			return false;
		}
		
		//キャンペーン名
		if(!afCheckCampaignName()) {
			return false;
		}
		
		//キャンペーン期間
		if(!afCheckCampaignPeriodFrom("frmToroku")) {
			return false;
		}
		
		//キャンペーン期間
		if(!afCheckCampaignPeriodTo("frmToroku")) {
			return false;
		}

		//ﾒﾆｭｰ選択（1つ以上選択していること）
		if (frmMeisai.menuCnt.value == "0"){
			alert("1つ以上メニューを選択してください");
			return false;
		
		}
		
		//目標販売数
		if(!afCheckHanbisu()) {
			return false;
		}

	} else if (xPhase == P_CON_PHASE_SELECT_CAMPAIN) {
	//===============================//
	// ◆更新(キャンペーン選択時)
	//===============================//
	
		//キャンペーン名
		if(!afCheckCampaignName()) {
			return false;
		}
		
		//キャンペーン期間
		if(!afCheckCampaignPeriodFrom("frmToroku")) {
			return false;
		}
		
		//キャンペーン期間
		if(!afCheckCampaignPeriodTo("frmToroku")) {
			return false;
		}
		
		//ﾒﾆｭｰ選択（1つ以上選択していること）
		if (frmMeisai.menuCnt.value == "0"){
			alert("1つ以上メニューを選択してください");
			return false;
		}		
		
		//目標販売数
		if(!afCheckHanbisu()) {
			return false;
		}

	}else if (xPhase == P_CON_PHASE_SELECT_TENPO) {
	//===============================//
	// ◆更新(店舗選択時)
	//===============================//

		//ﾒﾆｭｰ選択（1つ以上選択していること）
		if (frmMeisai.menuCnt.value == "0"){
			alert("1つ以上メニューを選択してください");
			return false;
		
		}


		//目標販売数
		if(!afCheckHanbisu()) {
			return false;
		}
	}
	
	//チェックOK
	return true;

}

// ==========================================
// 機能概要: キャンペーンコードの入力値チェック
// ==========================================		
function afCheckCampaignCode() {
	
	//必須チェック
	if (!csFuncIsBlank(frmToroku.txtCode, 'キャンペーンCD')){ return false; }
	
	//全角から半角へ変更
	csFuncToHankaku(frmToroku.txtCode);
	
	//数値、正数、整数チェック
	if (!csFuncIsCode(frmToroku.txtCode, 1)) { return false; }
	
	//桁数チェック
	if (!csFuncChkLength(frmToroku.txtCode, 8)) { return false; }
	
	return true;
}

// ==========================================
// 機能概要: キャンペーン名の入力値チェック
// ==========================================
function afCheckCampaignName() {
			
	//必須チェック
	if (!csFuncIsBlank(frmToroku.txtName, 'キャンペーン名')){ return false; }
	
	//SQLチェック
	csFuncChkSQL(frmToroku.txtName);
	
	//桁数チェック
	if (!csFuncChkLength(frmToroku.txtName, 50)) { return false; }
	
	return true;
}

// ==========================================
// 機能概要: キャンペーン期間(FROM)の入力値チェック
// ==========================================
function afCheckCampaignPeriodFrom(xForm) {
	
	//未入力チェック
	if (!csFuncIsBlank(eval(xForm).selFromYear, 'キャンペーン期間From')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(eval(xForm).selFromYear);
	
	//数値チェック
	if (!csFuncIsNumeric(eval(xForm).selFromYear, 'キャンペーン期間From')){ return false; }
	
	//日付の妥当性チェック
	if (!csFuncChkDate(eval(xForm).selFromYear,eval(xForm).selFromMonth,eval(xForm).selFromDay)){
		eval(xForm).selFromYear.focus();
		return false;
	}
		
	//年の範囲チェック
	if (eval(xForm).selFromYear.value < J_MIN_YEAR){
		eval(xForm).selFromYear.focus();
		alert(MSG_ERR012);
		return false;
	}
	if (J_MAX_YEAR < eval(xForm).selFromYear.value){
		eval(xForm).selFromYear.focus();
		alert(MSG_ERR012);
		return false;
	}
	
	return true;
}

// ==========================================
// 機能概要: キャンペーン期間(TO)の入力値チェック
// ==========================================
function afCheckCampaignPeriodTo(xForm) {
		
	//未入力チェック
	if (!csFuncIsBlank(eval(xForm).selToYear, 'キャンペーン期間To')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(eval(xForm).selToYear);

	//数値チェック
	if (!csFuncIsNumeric(eval(xForm).selToYear, 'キャンペーン期間To')){ return false; }
		
	//日付の妥当性チェック
	if (!csFuncChkDate(eval(xForm).selToYear,eval(xForm).selToMonth,eval(xForm).selToDay)){
		eval(xForm).selToYear.focus();
		return false;
	}
		
	//年の範囲チェック
	if (eval(xForm).selToYear.value < J_MIN_YEAR){
		eval(xForm).selToYear.focus();
		alert(MSG_ERR012);
		return false;
	}
	if (J_MAX_YEAR < eval(xForm).selToYear.value){
		eval(xForm).selToYear.focus();
		alert(MSG_ERR012);
		return false;
	}
	
	//大小チェック
	if (!csFuncDatecompare(eval(xForm).selFromYear,eval(xForm).selFromMonth,eval(xForm).selFromDay,
							eval(xForm).selToYear,eval(xForm).selToMonth,eval(xForm).selToDay)) {
		eval(xForm).selFromYear.focus();
		return false;
	}
	
	return true;
}

// ==========================================
// 機能概要: 目標販売数の入力値チェック
// ==========================================
function afCheckHanbisu() {
	var jIdx;
	
	for (jIdx = 0; jIdx < Number($("#idMenuAllCnt").val()) + 1; jIdx++){
		//オブジェクト存在チェック
		if ($("#idHanbaisu"+ jIdx).size() != 0){
			//空白でない場合、チェック実施
			if ($("#idHanbaisu"+ jIdx).val() != ""){
				//数値チェック、整数チェック、桁数チェック
				if (!csFuncIsNumeric2($("#idHanbaisu"+ jIdx)[0],8,0)) { return false; }
			
				//正数チェック
				if ($("#idHanbaisu"+ jIdx).val() < 0) {
					alert(cfReplaceMessage(MSG_ERR006,"0"));
					$("#idHanbaisu"+ jIdx).focus();
					return false;
				}
			}
		}
	}
	
	return true;
}

// ==========================================
// 機能概要: メニュー反映選択のチェックボックスを全選択する
// ==========================================
function afMenuHaneiCheckBox_AllCheck() {
	$("#idTblTenpo input:checkbox").attr("checked", true);
}

// ==========================================
// 機能概要: メニュー反映選択のチェックボックスを全解除する
// ==========================================
function afMenuHaneiCheckBox_AllCheckOff() {
	$("#idTblTenpo input:checkbox").removeAttr("checked");
}


/**
 *機能概要：Cookieからの初期設定値ロード
 */
function asjCookieLoad() {
var jSelVal;
	
	// クッキーの値を取得(表示件数)
	jSelVal = csGetCookie("DispMaxCnt_C");
	if (jSelVal == ''){jSelVal=10}

	frmKensaku.selSearch_DispMaxCnt.value = jSelVal;	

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
		asjSetImgInsertDisplay(0);
		
		asjSetImgCopyDisplay(0);	
		asjSetImgUpdateDisplay(0);	
		asjSetImgDeleteDisplay(0);	
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
		
	}else{
	
		if (frmKensaku.hidTenpoKbn.value == "4") {
			asjSetImgInsertDisplay(0);	
		}
		
		asjSetImgCopyDisplay(0);
		asjSetImgUpdateDisplay(0);
		asjSetImgDeleteDisplay(0);
		
		//クッキー値の呼び出し
		asjCookieLoad();

		afGetYoubi_Fk();	
		afGetYoubi_Tk();
		
	}
	
}
-->
</script>
<%
End Sub
%>

