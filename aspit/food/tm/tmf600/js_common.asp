<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2012/04/06 Rev 12.4.6  新規作成 by 小川
'************************************************************************
%>
<%
Response.Buffer = True
Response.Charset = "Shift_JIS"

'Sub asCreateJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_Command() 
'*  版数　　　: 001
'*  機能概要　: ｺﾏﾝﾄﾞ部用JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/04/06 Rev 12.4.6  新規作成 by 小川
'*		　	  : Rev 12.6.5 バグ修正 by 高木
'*            : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>

<script Language="JavaScript" src="../../common_t/js_ajax_escape.js"></script>
<script Language="JavaScript">
<!--

// フェイズ（agstrPhase）
var P_CON_PHASE_SEARCH	     = "0"	//検索開始
var P_CON_PHASE_SELECT	     = "1"	//検索結果表示
var P_CON_PHASE_NEW		     = "2"	//新規登録
var P_CON_PHASE_COPY	     = "4"	//複写登録
var P_CON_PHASE_RETRY	     = "5"	//更新失敗リトライ
var P_CON_PHASE_DELETE    	 = "7"	//削除
var P_CON_PHASE_INSERT	     = "8"	//登録
var P_CON_PHASE_UPDATE	     = "9"	//更新
var P_CON_PHASE_SET	         = "10"	//部署上位設定
var P_CON_PHASE_SETINS       = "11"	//部署上位設定・登録
var P_CON_PHASE_SETUPD       = "12"	//部署上位設定・更新
var P_CON_PHASE_SETDEL       = "13"	//部署上位設定・削除
var P_CON_PHASE_TENPO_BUSHO  = "14"	//店舗部署設定マスタ


// メッセージ
var MSG_TMF600_000 = "{0}をリセットします。よろしいですか？";
var MSG_TMF600_001 = "部署情報を登録します。よろしいですか？";
var MSG_TMF600_002 = "部署情報を更新します。よろしいですか？";
var MSG_TMF600_003 = "部署情報を削除します。よろしいですか？";
var MSG_TMF600_004 = "部署上位情報を登録します。よろしいですか？";
var MSG_TMF600_005 = "部署上位情報を更新します。よろしいですか？";
var MSG_TMF600_006 = "部署上位情報を削除します。よろしいですか？";

<%'*----- モジュールグローバル変数の宣言 '%>
var apKensakuParameter;
var apFukushaParameter;
var apMeisaiParameter;
var apFukushaMeisaiParameter;

/**
 *機能概要：コマンドボタン定義
 */
$(function() {

    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmMain");
    apKensakuParameter.addCookieDef("intDisplayCount");
    apFukushaParameter = cfCreateParameterObj("frmFukushaLayer");
    apMeisaiParameter = cfCreateParameterObj();
    apFukushaMeisaiParameter = cfCreateParameterObj();

    <%'表示制御 '%>
    $("#imgFukushaUpdate").hide();
    <% If agstrPhase = P_CON_PHASE_TENPO_BUSHO Then %>
        $("#imgBtnSearchLayer").show();
        asChangeBushoCodeShiteiMethod();
    <% End If %>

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
	// 登録ボタン押下時処理（部署登録）
	$("#imgInsert").click(function(){
		asjInsert();
	});
	
	// 更新ボタン押下時処理（部署登録）
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
		
	// 削除ボタン押下時処理（部署登録）
	$("#imgDelete").click(function(){
		asjDelete();
	});
	
	// 登録ボタン押下時処理（部署上位登録）
	$("#imgBusyoInsert").click(function(){
		asjBusyoInsert();
	});
	
	// 更新ボタン押下時処理（部署上位登録）
	$("#imgBusyoUpdate").click(function(){
		asjBusyoUpdate();
	});
	
	// 削除ボタン押下時処理（部署上位登録）
	$("#imgBusyoDelete").click(function(){
		asjBusyoDelete();
	});
	
	// 複写登録ボタン押下時処理
	$("#imgCopy").click(function(){
		asjCopy();
	});
	
	// 部署上位登録ボタン押下時処理
	$("#imgSet").click(function(){
		asjSet();
	});
	
	// 店舗部署設定マスタボタン押下時処理
	$("#imgTenpoBushoSetteiMaster").click(function(){
		asjTenpoBushoSetteiMaster();
	});

    // 部署マスタボタン押下時処理
	$("#imgBushoMaster").click(function(){
	    asjSearch();
	});

    // コード・指定方法
	$("#idBushoCodeShiteiMethod input[name=intBushoCodeShiteiMethod]").click(asChangeBushoCodeShiteiMethod);

    // 検索実行ボタン押下時処理
	$("#imgSearch").click(function(){
	    <%'明細表示後の検索ボタン再押下であればﾒｯｾｰｼﾞ'%>
        if (apMeisaiParameter._keyList.length > 0 && $("#divMeisai").html() != "" ){
            if( !confirm("入力途中のデータがあります。\n内容をクリアして検索を実行してもよろしいですか。") ){
                return false;
            }
        }
	    <%'入力値を検証する '%>
        if (!afValidateInput()) {
            return;
        }
	    <%'クッキー値保存 '%>
        apKensakuParameter.saveCookie();
	    <%'検索実行 '%>
        asMeisaiSearch();
	});

    //検索条件開閉ボタン押下時処理
	$("img[name=imgSearchLayer]").click(function(){
	    asChangeKensakuDisplay();
	});

    //複写検索ボタン押下時処理
	$("#imgSearch_Fukusha").click(function(){
	    <%'入力値を検証する '%>
        if (!afValidateInput_Fukusha()) {
            return;
        }
	    <%'検索実行 '%>
        asFukushaSearch();
	});
	
	// リセットボタン押下時処理
	$("#imgReset").click(function(){
		asjReset();
	});

    // 更新ボタン押下時処理（店舗部署設定登録）
	$("#imgTenpoBushoUpdate").click(function(){
	    <%'入力値を検証する '%>
        if (!afValidateInput_MeisaiSearch()) {
            return;
	    }

        <%'チェックが1つ以上付いているかの確認'%>
        var xFlg_Checked = 0;
        for( var xIdx = 0 ; xIdx < $(".blnSentakuFlg").length ; xIdx++ ){
            if( $(".blnSentakuFlg")[xIdx].checked == true ){
                xFlg_Checked = 1
            }
        }
	    if (!confirm(MSG_COMF003)) {
	        return;
	    }
	    asUpdate_TenpoBushoSettei();
	});

    // 複写登録レイヤーボタン押下時処理
	$("#imgCopy_TenpoBusho").click(function(){
	    <%'レイヤー初期化(検索画面の表示/明細画面の非表示)'%>
        $("#idFukushaKensaku").show();
	    $("#idFukushaArea_MeisaiWrapper").html("");
	    $("#idCommonMessageBlock_Fukusha").hide();
	    $("#imgFukushaUpdate").hide();
	    <%'レイヤー展開 '%>
        cfOpenPopup("idFukushaLayer");
	});

    // 複写登録ボタン押下時処理
	$("#imgFukushaUpdate").click(function(){
	    <%'入力値を検証する '%>
        if (!afValidateInput_FukushaSearch()) {
            return;
	    }
	    if (!confirm('複写元の設定データで全て上書きします。よろしいですか？')) {
	        return true;
	    }
	    asUpdate_Fukusha();
	});
	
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
	frmMain.action = "default.asp?hidMenuPhase=0"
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


/**
 *機能概要：部署上位登録処理呼び出し
 */
function asjSet() {
	frmMain.hidPhase.value = P_CON_PHASE_SET;
	frmMain.submit();
	return true;
}

/**
 *機能概要：店舗部署設定マスタ処理呼び出し
 */
function asjTenpoBushoSetteiMaster() {
	frmMain.action = "default.asp?hidMenuPhase=1"
	frmMain.submit();
	return true;
}


//------ ○メイン画面のボタン
/**
 *機能概要：入力リセット(店舗部署マスタ画面の際は、検索条件のコード部の表示制御も行う)
 */
function asjReset() {
var xConfirm;
	
    frmMain.reset();

    <% If agstrPhase = P_CON_PHASE_TENPO_BUSHO Then %>
    asChangeBushoCodeShiteiMethod();
    <% End If %>
}


//------ ○コマンド右側
/**
 *機能概要：登録処理呼び出し（部署登録）
 */
function asjInsert() {
    
	// 部署登録画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}
	
	//部署情報を登録します。よろしいですか？
	if (!confirm(MSG_TMF600_001)) {
	    return;
	}
	
	//登録処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_INSERT;
	frmMain.hidBusyoCd.value	= frmMain.selBusyoCd.value;
	frmMain.submit();
	return true;
}


/**
 *機能概要：更新処理呼び出し（部署登録）
 */
function asjUpdate() {
    
    // 部署登録画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}
	
	//部署情報を更新します。よろしいですか？
	if (!confirm(MSG_TMF600_002)) {
		return;
	}
	
	//更新処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_UPDATE;
	frmMain.submit();
	return true;
}



/**
 *機能概要：削除処理呼び出し（部署登録）
 */
function asjDelete() {
	//部署情報を削除します。よろしいですか？
	if (!confirm(MSG_TMF600_003)) {
		return;
	}
	
	//削除処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_DELETE;
	frmMain.submit();
	return true;
}


/**
 *機能概要：登録処理呼び出し（部署上位登録）
 */
function asjBusyoInsert() {
    
    // 部署上位登録画面の入力内容チェック
	if (!asjBusyoJyoiCheckInput()) {
		return;
	}
	
	//部署上位情報を登録します。よろしいですか？
	if (!confirm(MSG_TMF600_004)) {
		return;
	}
	
	//登録処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_SETINS;
	frmMain.submit();
	return true;
}


/**
 *機能概要：更新処理呼び出し（部署上位登録）
 */
function asjBusyoUpdate() {
	
	// 部署上位登録画面の入力内容チェック
	if (!asjBusyoJyoiCheckInput()) {
		return;
	}
	
	//部署上位情報を更新します。よろしいですか？
	if (!confirm(MSG_TMF600_005)) {
		return;
	}
	
	//更新処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_SETUPD;
	frmMain.submit();
	
	return true;
}


/**
 *機能概要：削除処理呼び出し（部署上位登録）
 */
function asjBusyoDelete() {
	
	//部署上位情報を削除します。よろしいですか？
	if (!confirm(MSG_TMF600_006)) {
		return;
	}
	
	//削除処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_SETDEL;
	frmMain.submit();
	return true;
}


/**
 *機能概要：部署登録画面の入力内容チェック処理
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckInput() {
    
	//部署CD
	if (frmMain.selBusyoCd != undefined) {
		//ブランクチェック
		if (!csFuncIsBlank(frmMain.selBusyoCd,"部署CD")) {
			return false;
		}
		//部署CDを全角から半角へ変換
		if (!csFuncToHankaku(frmMain.selBusyoCd)) {
			return false;
		}
		//数値チェック
		if (!csFuncIsCode(frmMain.selBusyoCd)) {
			return false;
		}
		//桁数チェック
		if (!csFuncChkLength(frmMain.selBusyoCd,8)){
			return false;
		}
	}
	
	//部署名称
	if (frmMain.selBusyoNm.value != undefined) {
	    //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selBusyoNm);
	    var xValue = frmMain.selBusyoNm.value;
	    while(xValue.search('[,]')!=-1){
		    xValue=xValue.replace(',', '');
	    }
	    //ブランクチェック
	    if (!csFuncIsBlank(frmMain.selBusyoNm,"部署名称")){
		    return false;
		}
	}
	//桁数チェック
	if (!csFuncChkLength(frmMain.selBusyoNm,30)){
		return false;
	}
	
	//標準生産性
	//ブランクチェック
	if (!csFuncIsBlank(frmMain.selSeisansei,"標準生産性")){
	    return false;
	}
	//数値チェック
	if (!csFuncIsCode(frmMain.selSeisansei,0)) {
		return false;
	}
	//桁数チェック
	if (!csFuncChkLength(frmMain.selSeisansei,4)) {
		return false;
	}
	
	//標準接客数
	//ブランクチェック
    if (!csFuncIsBlank(frmMain.selSekyakusu,"標準接客数")){
	    return false;
	}
	//数値桁数チェック
	if (!csFuncIsNumeric2(frmMain.selSekyakusu,2,3)){
		return false;
	}
	
	return true;
}


/**
 *機能概要：部署上位登録画面の入力内容チェック処理
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjBusyoJyoiCheckInput() {
    
    //変更後部署名称1
    if (frmMain.selChgNm0.value != undefined) {
        //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selChgNm0);
	    var xValue = frmMain.selChgNm0.value;
	    while(xValue.search('[,]')!=-1){
		    xValue=xValue.replace(',', '');
	    }
	    frmMain.selChgNm0.value = xValue;
		if (!csFuncChkLength(frmMain.selChgNm0,20)) {
			return false;
		}
        
        if (frmMain.selChgNm0.value == "") {
		    alert("変更後名称" + "を入力してください");
		    //ロックされていない場合のみセットフォーカス//
		    if(frmMain.selChgNm0.disabled == false){
			    frmMain.selChgNm0.focus();
		    }
		    return false;
	    }	    
    }
    
    //変更後部署名称2
    if (frmMain.selChgNm1.value != undefined) {
        
        //「'」、「"」のチェック → あればリプレス
	    csFuncChkSQL(frmMain.selChgNm1);
	    var xValue = frmMain.selChgNm1.value;
	    while(xValue.search('[,]')!=-1){
		    xValue=xValue.replace(',', '');
	    }
	    frmMain.selChgNm1.value = xValue;
		if (!csFuncChkLength(frmMain.selChgNm1,20)) {
			return false;
		}
        
        if (frmMain.selChgNm1.value == "") {	
		    alert("変更後名称" + "を入力してください");
		    //ロックされていない場合のみセットフォーカス//
		    if(frmMain.selChgNm1.disabled == false){
			    frmMain.selChgNm1.focus();
		    }
		    return false;
	    }
    }
	return true;
}



//------ ○部署検索画面
/**
 *機能概要：Cookieロード
 */
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("SearchBusyo_DispMaxCnt");
	if (xValue == "") {
		xValue = "15";
	}
	$("#selSearchBusyo_DispMaxCnt").val(xValue);
	
	// 部署CDタイプ
	xValue = csGetCookie("SearchBusyo_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchBusyo_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);
	
	// 部署名称タイプ
	xValue = csGetCookie("SearchBusyo_NameType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchBusyo_NameType]").val([xValue]);
}


/**
 *機能概要：Cookie保存
 */
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selSearchBusyo_DispMaxCnt").val();
	csSetCookie("SearchBusyo_DispMaxCnt", xValue);
	
	// 部署CDタイプ
	xValue = $("input[name=rdoSearchBusyo_CodeType]:checked").val();
	csSetCookie("SearchBusyo_CodeType", xValue);
	
	// 部署名称タイプ
	xValue = $("input[name=rdoSearchBusyo_NameType]:checked").val();
	csSetCookie("SearchBusyo_NameType", xValue);
}


/**
 *機能概要：ページをクリアする
 * (従業員検索画面)
 */
function asjSearchBusyo_Clear() {

	$("#search_busyo_divMeisaiBlock").html("");
	$("#search_busyo_divWait").hide();
	frmSearchBusyo.reset();
	
	//SelectBox TextBox の値を全て初期値に
	$("#txtSearchBusyo_CodeFrom").val("");
	$("#txtSearchBusyo_CodeTo").val("");
	$("#txtSearchBusyo_Name").val("");
	
	asjLoadCookieData();
}


/**
 *機能概要：検索条件復活
 * (部署検索画面)
 */
function asjSearchBusyo_ShowCondition() {
	$("#search_busyo_divMeisaiBlock").html("");
	$("#search_busyo_divWait").hide();
	$("#search_busyo_div_search_condition_tbl").toggle(true);
	$("#imgSearchBusyoSearchAgain").toggle(false);
}


/**
 *機能概要：部署CD値指定切り替え対応
 * (部署検索画面)
 *
 * @param xCodeType 部署CD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchBusyo_CodeTo").attr("disabled","disabled");
		$("#txtSearchBusyo_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchBusyo_CodeTo").removeAttr("disabled");
		$("#txtSearchBusyo_CodeTo").removeClass("txtDisabled");
	}
}


/**
 *機能概要：検索押下処理
 * (部署検索画面)
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearchBusyo_Begin(xHoukou, xRcdNumber) {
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
	csFuncToHankaku(frmSearchBusyo.txtSearchBusyo_CodeFrom);
	// 数値チェック(From)
	if (!csFuncIsCode(frmSearchBusyo.txtSearchBusyo_CodeFrom, 1)) {
		return;
	}
	//桁数チェック(From)
	if (frmSearchBusyo.txtSearchBusyo_CodeFrom > 9999){
	    return;
	}
	
	//部署CD  範囲指定時
	if ($("input[name=rdoSearchBusyo_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchBusyo.txtSearchBusyo_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmSearchBusyo.txtSearchBusyo_CodeTo, 1)) {
			return;
		}
		//桁数チェック(To)
		if (frmSearchBusyo.txtSearchBusyo_CodeTo > 9999){
	    	return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmSearchBusyo.txtSearchBusyo_CodeFrom, frmSearchBusyo.txtSearchBusyo_CodeTo)) {
			return;
		}
	}
	
	//部署名称
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchBusyo.txtSearchBusyo_Name);
	//桁数チェック(名称)
	if (frmSearchBusyo.txtSearchBusyo_Name.length > 30){
	   	return;
	}
	
	// 検索条件の隠し項目へのセット
	asjSetSearchCondition();
	
	// Wait画像表示
	$("#search_busyo_divWait").show();
	// 明細クリア
	$("#search_busyo_divMeisaiBlock").html("");
	// 検索ボタン、クリアボタンを使用不可に設定
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xKigyoCode  = $("#idKigyoSelector").val();
	xCodeFrom	= $("#txtSearchBusyo_CodeFrom").val();
	xCodeTo		= $("#txtSearchBusyo_CodeTo").val();
	xCodeType	= $("input[name=rdoSearchBusyo_CodeType]:checked").val();
	xName		= $("#txtSearchBusyo_Name").val();
	xNameType	= $("input[name=rdoSearchBusyo_NameType]:checked").val();
	xDispMaxCnt = $("#selSearchBusyo_DispMaxCnt").val();

	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	//ｻｰﾊﾞとﾛｰｶﾙで、以下の記述を使い分け(上がｻｰﾊﾞ、下がﾛｰｶﾙ)
	//, Name			: EscapeSJIS(xName)
	//, Name			: xName
	$("#search_busyo_divMeisaiBlock").load
		(  "../tmf600/sub_search_busyo.asp #divSearchResult"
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
		 , function(text, status) {asjSearchBusyo_CallBack(text, status);}
		);
	
	//Cookie保存
	asjSaveCookieData();
	
}


/**
 *機能概要：非同期通信終了時処理(loadのコールバック)
 * (部署検索画面)
 *
 * @param text 応答テキスト
 * @param status 結果ステータス
 */
function asjSearchBusyo_CallBack(text, status) {

	// Wait画像非表示
	$("#search_busyo_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
	    return false;
	}
	
	if (status == "success") {
		// 通信成功
		if (text.indexOf("selSearchBusyoPage") >= 0) {
			// 検索条件を隠す
			$("#search_busyo_div_search_condition_tbl").toggle(false);
			$("#imgSearchBusyoSearchAgain").toggle(true);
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
 *機能概要：部署選択画面の選択処理
 * (部署検索画面)
 *
 * @param xKigyoCd 企業CD
 * @param xBusyoCd 部署CD
 */
function asjChoiceBusyo(xKigyoCd, xBusyoCd) {
	frmMain.hidPhase.value = P_CON_PHASE_SELECT;
	frmMain.hidKigyoCd.value = xKigyoCd;
	frmMain.hidBusyoCd.value = xBusyoCd;
	frmMain.submit();
}


/**
 *機能概要：検索条件の保持
 * (部署検索画面)
 */
function asjSetSearchCondition() {

	frmMain.hidSearchDispMaxCnt.value  = $("#selSearchBusyo_DispMaxCnt").val();
	frmMain.hidSearchSelKigyoCd.value  = $("#idKigyoSelector").val();
	frmMain.hidSearchBusyoCdFrom.value = $("#txtSearchBusyo_CodeFrom").val();
	frmMain.hidSearchBusyoCdTo.value   = $("#txtSearchBusyo_CodeTo").val();
	frmMain.hidSearchCdType.value	   = $("input[name=rdoSearchBusyo_CodeType]:checked").val();
	frmMain.hidSearchBusyoNm.value	   = $("#txtSearchBusyo_Name").val();
	frmMain.hidSearchNmType.value	   = $("input[name=rdoSearchBusyo_NameType]:checked").val();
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
 * (部署検索画面)
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearchBusyo_RcdNumber").val();
	
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 2;
	
	asjSearchBusyo_Begin(2, xRcdNumber);
}


/**
 *機能概要：ページ遷移処理（次のデータ）
 * (部署検索画面)
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearchBusyo_RcdNumber").val();
	
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 1;
	
	asjSearchBusyo_Begin(1, xRcdNumber);
}


/**
 *機能概要：ページ遷移処理（指定ページ）
 * (従業員検索画面)
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#hidSearchBusyo_DispMaxCnt").val();

	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xDispMaxCnt * (xPage - 2);
	frmMain.hidSearchHoukou.value = 1;
	
	asjSearchBusyo_Begin(1,  xDispMaxCnt * (xPage - 2));
}


/**
 *機能概要：検索条件の保持
 * (部署検索画面)
 */
function asjSearchAgainExecute(jSearchClickFlg) {
	var jSearchExecFlg  = $("#hidSearchExecFlg").val();
	var jRecNo = $("#hidSearchRecNo").val();
	var jHoukou = $("#hidSearchHoukou").val();
	
	if(jSearchExecFlg == "1" && jSearchClickFlg == "1"){
		asjSearchBusyo_Begin(jHoukou,jRecNo);
	}
}



/**
 *機能概要：コード・指定方法の変更時処理
 * (部署検索画面)
 */
function asChangeBushoCodeShiteiMethod() {
    var xBushoCodeShiteiMethod = $("#idBushoCodeShiteiMethod input[name=intBushoCodeShiteiMethod]:checked").val();
    switch (xBushoCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定 or 前方一致
            $("#strBushoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strBushoCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strBushoCode").prop("disabled", true).addClass("txtDisabled");
            $("#idBushoCodeTextArea").hide();
            $("#idBushoCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strBushoCodeFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strBushoCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strBushoCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idBushoCodeText").hide();
            $("#idBushoCodeTextArea").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strBushoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strBushoCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strBushoCode").prop("disabled", true).addClass("txtDisabled");
            $("#idBushoCodeTextArea").hide();
            $("#idBushoCodeText").show();
            break;
    }
}


/**
 *機能概要：店舗部署設定画面の入力検索条件を検証する
 * (店舗部署設定 検索画面)
 */
function afValidateInput(){
    
    <%'コード：コードチェック・半角文字数チェック(4) '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idBushoCodeShiteiMethod input[name=intBushoCodeShiteiMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strBushoCodeFrom");
            $xObj2 = $("#strBushoCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsCode_jQueryObj($xObj)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val()-0 > $xObj2.val()-0) {
                        alert("コードの範囲指定が誤っています");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strBushoCode");
            $xObj2 = $("#strBushoCodeTemp");
            cfValidateSQL_jQueryObj($xObj);
            cfConvertToHankaku_jQueryObj($xObj);
            <%'空白削除・配列に分解'%>
            var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
            $xObj.val(xArray.join("\n"));
            for (var xIdx in xArray) {
                var xTempValue = xArray[xIdx].trim();
                if (xTempValue != "") {
                    $xObj2.val(xTempValue);
                    if (!cfValidateIsCode_jQueryObj($xObj2)) {
                        $xObj.focus();
                        return false;
                    }
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
                        $xObj.focus();
                        return false;
                    }
                } else {
                    xArray.splice(xIdx, 1);
                }
            }
            if (xArray.length > 200) {
                alert("200件まで指定可能です");
                $xObj.focus();
                return false;
            }
            $xObj.val(xArray.join("\n"));
            break;
    }
    <%'名称：禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#strBushoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
        return false;
    }
    return true;
}

/**
 *機能概要：店舗部署設定画面の検索実行
 * (店舗部署設定 検索画面)
 */
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()    
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strTenpoName"] = afAjaxSearch_EscapeSJIS($("#lngTenpoCode :selected").html());
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $("#divMeisai").load
        (  "../tmf600/meisai_tenpo_busho_settei_meisaiAjax.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%'明細Div・コマンドボタンを表示 '%>
                $("#divMeisai").show();
                <%'更新ボタン表示'%>
                $("#imgTenpoBushoUpdate").show();
                <%'明細ParameterObjの初期化 '%>
                apMeisaiParameter.initialize();
                apMeisaiParameter.addFormDefById("intCurrentPage");
                apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
                apMeisaiParameter.addFormDefById("strWorkCreateDate");
                apMeisaiParameter.addFormDefById("lngRecordCnt");
                apMeisaiParameter.addFormDefById("hidCurrentPage");
                apMeisaiParameter.addFormDefById("hidMaxPage");
                apMeisaiParameter.addFormDefById("strSourceId");
                apMeisaiParameter.addFormDefById("lngTenpoCode");
                var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
                for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                    apMeisaiParameter.addFormDefById("blnSentakuFlg_" + xIdx);
                    apMeisaiParameter.addFormDefById("strBushoHyojijun_" + xIdx);
                    apMeisaiParameter.addFormDefById("lngBushoCode_" + xIdx);
                }
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%' データ無し '%>
                asShowMessage("<% Response.Write MSG_INF007 %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
    }
    <%' ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}


/**
* 機能概要：明細の全選択ボタン・全選択解除ボタン押下時の処理
* 　　引数：vCheckFlg _ true:全選択 , false:全選択解除
*/
function asAllCheckedControl(vCheckFlg) {
    var xObj = $('#divResult_MeisaiSearch input.blnSentakuFlg')
    for( var xIdx = 0 ; xIdx < xObj.length ; xIdx++ ){
        <%' 選択チェックボックスが活性のときのみ、全選択・解除の制御を行う '%>
        if( xObj[xIdx].disabled == false ){
            xObj[xIdx].checked = vCheckFlg
        }
    }
}


/**
 *機能概要：明細再表示処理（明細表示部）
 * (店舗部署設定)
 *  引数        : vObj : イベント発生元オブジェクト
 */
function asReDisplay_MeisaiSearch(vObj) {
    <%'入力値を検証する '%>
    if (!afValidateInput_MeisaiSearch()) {
        if (vObj.tagName.toLowerCase() == "select") {
            vObj.value = vObj.prevValue;
        }
        return;
    }
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidCurrentPage").val(1);
                break;
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
                break;
            case "intCurrentPage":              <%'指定ページへ移動'%>
                $("#hidCurrentPage").val($("#intCurrentPage").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                $("#hidCurrentPage").val($("#hidMaxPage").val());
                break;
            case "intMeisaiDisplayCount":       <%'表示件数変更'%>
                $("#hidCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#imgTenpoBushoUpdate").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $("#divResult_MeisaiSearch").load
        (  "../tmf600/meisai_tenpo_busho_settei_meisaiAjax.asp"
            , xDataMap
            , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}

/**
 *機能概要：店舗部署設定画面の明細部分を検証する
 * (店舗部署設定 明細画面)
 */
function afValidateInput_MeisaiSearch(){
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'選択チェックにチェックがついてる行のみ '%>
        if( $("#blnSentakuFlg_" + xIdx).prop("checked") == true ){
            <%'部署表示順：数値チェック(4,0) '%>
            $xObj = $("#strBushoHyojijun_" + xIdx);
            if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
                return false;
            }
        }
    }
    return true;
}

/**
 *機能概要：明細更新処理（明細表示部）
 * (店舗部署設定 更新)
 */
function asUpdate_TenpoBushoSettei() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").show();
    <%'更新ボタン非表示'%>
    $("#imgTenpoBushoUpdate").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $.ajax({
        url: "../tmf600/meisai_tenpo_busho_settei_updateAjax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage(xResult.strResultMessage);
            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr.responseText);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

/**
 * 機能概要：ajaxWait画像の表示
 * 備考        : メッセージ表示部を非表示に
 */
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").width($(document).width())
                         .height($(document).height())
                         .show();
    $("#idCommonMessageBlock").hide();
}


/**
 * 機能概要：ajaxWait画像の非表示
 */
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}


/**
 * 機能概要：指定メッセージを表示する
'* 引数    : vMessage : 指定メッセージ
 */
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}

/**
 * 機能概要：検索条件入力部の表示切替
 */
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}

/**
 *  機能概要    : 検索条件入力部の表示設定
 *  引数        : vFlg：true:表示する、false:非表示にする
 */
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? "<% cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB) %>" : "<% cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB) %>"));
}

/**
 *機能概要：店舗部署複写画面の入力検索条件を検証する
 * (店舗部署設定 複写検索画面)
 */
function afValidateInput_Fukusha(){
    if( $("#lngTenpoCode_FukushaSaki").val() == null ){
        alert("複写先店舗を選択してください");
        $("#lngTenpoCode_FukushaSaki").focus();
        return false;
    }
    return true;
}

/**
 *機能概要：複写登録画面の検索実行
 * (店舗部署設定 複写登録レイヤー)
 */
function asFukushaSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idFukushaArea_MeisaiWrapper").hide();
    $("#idCommonMessageBlock_Fukusha").hide();
    $("#imgFukushaUpdate").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()    
    <%'パラメータ取得 '%>
    var xDataMap = apFukushaParameter.getDataMap();
    xDataMap["strTenpoName_FukushaMoto"] = afAjaxSearch_EscapeSJIS($("#lngTenpoCode_FukushaMoto :selected").html());
    <%' 明細Divをクリア '%>
    $("#idFukushaArea_MeisaiWrapper").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $("#idFukushaArea_MeisaiWrapper").load
        (  "../tmf600/meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp"
          , xDataMap
          , function(text, status) {asFukushaSearch_CallBack(text, status);}
        );
}
function asFukushaSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult_Fukusha").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%'明細Div・コマンドボタンを表示 '%>
                $("#idFukushaArea_MeisaiWrapper").show();    
                $("#imgFukushaUpdate").show();
                <%'検索条件部を非表示'%>
                $("#idFukushaKensaku").hide();
                <%'明細ParameterObjの初期化 '%>
                apFukushaMeisaiParameter.initialize();
                apFukushaMeisaiParameter.addFormDefById("intCurrentPage_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("intMeisaiDisplayCount_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("strWorkCreateDate_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("lngRecordCnt_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("hidCurrentPage_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("hidMaxPage_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("strSourceId_Fukusha");
                apFukushaMeisaiParameter.addFormDefById("lngTenpoCode_FukushaMoto");
                apFukushaMeisaiParameter.addFormDefById("intFukushaMeisaiCheckedFlg");
                var xlngRecordCnt = $("#lngRecordCnt_Fukusha").val() - 0;
                for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                    apFukushaMeisaiParameter.addFormDefById("blnFukushaSentakuFlg_" + xIdx);
                    apFukushaMeisaiParameter.addFormDefById("lngFukushaSakiTenpoCode_" + xIdx);
                }
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%' データ無し '%>
                asShowMessage_Fukusha("<% Response.Write MSG_INF007 %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
                break;
        }
    } else {
    <%' ajaxエラー '%>
    asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
    <%'エラー内容を明細部に表示 '%>
    $("#idFukushaArea_MeisaiWrapper").html(text);
    $("#idFukushaArea_MeisaiWrapper").show();
    }
    <%' ajaxWait画面非表示化 '%>
    $("#idFukushaKensaku").hide();
    afAjaxWaitHide();
}

/**
 *機能概要：複写明細再表示処理
 * (店舗部署設定 複写登録レイヤー)
 *  引数        : vObj : イベント発生元オブジェクト
 */
function asReDisplay_FukushaSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId_Fukusha").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val() - 1);
                break;
            case "intCurrentPage_Fukusha":              <%'指定ページへ移動'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage_Fukusha").val($("#intCurrentPage_Fukusha").val() - 0 + 1);
                break;
        }
    }
    <%' 明細Divを非表示 '%>
    $("#idFukushaArea_MeisaiWrapper").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apFukushaMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apFukushaMeisaiParameter.getDataMap();
    xDataMap["intDisplayCount_Fukusha"] = xDataMap["intMeisaiDisplayCount_Fukusha"];
    xDataMap["intCurrentPage_Fukusha"] = xDataMap["hidCurrentPage_Fukusha"];
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_FukushaSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $("#divResult_FukushaSearch").load
        (  "../tmf600/meisai_tenpo_busho_settei_FukushaMeisaiAjax.asp"
            , xDataMap
            , function(text, status) {asFukushaSearch_CallBack(text, status);}
        );
}

/**
 *機能概要：店舗部署複写画面の明細部分を検証する
 * (店舗部署設定 複写画面)
 */
function afValidateInput_FukushaSearch(){
    <%' 複写元設定件数チェック '%>
    if( $("#lngFukushaMotoSetteiKensu").val() <= "0" ){
        alert("複写するデータがありません");
        return false;
    }

    
    <%' 店舗チェックボックス必須チェック '%>
    var xFlg_Checked = 0;
    for( var xIdx = 0 ; xIdx < $(".blnFukushaSentakuFlg").length ; xIdx++ ){
        if( $(".blnFukushaSentakuFlg")[xIdx].checked == true ){
            xFlg_Checked = 1
        }
    }
    if($("#intFukushaMeisaiCheckedFlg").val() == 0 && xFlg_Checked == 0 ){
        alert("店舗を１つ以上選択してください");
        return false;
    }
    return true;
}

/**
 *機能概要：複写明細更新処理（複写明細表示部）
 * (店舗部署設定 複写登録レイヤー 更新)
 */
function asUpdate_Fukusha() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#idFukushaArea_MeisaiWrapper").hide();
    <%'更新ボタン非表示'%>
    $("#imgFukushaUpdate").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apFukushaMeisaiParameter.getDataMap();
    <%' 明細Divをクリア '%>
    $("#idFukushaArea_MeisaiWrapper").html("");
    $.ajaxSetup({timeout:150000, type:"POST", cache: false});
    $.ajax({
        url: "../tmf600/meisai_tenpo_busho_settei_FukushaUpdateAjax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                asShowMessage_Fukusha(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
                <%'エラー内容を明細部に表示 '%>
                $("#idFukushaArea_MeisaiWrapper").html(text);
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Fukusha("<% Response.Write MSG_ERR001 %>");
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr.responseText);
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            $("#idFukushaKensaku").hide();
            afAjaxWaitHide();
        }
    });
}

/**
 * 機能概要：指定メッセージを表示する（複写）
'* 引数    : vMessage : 指定メッセージ
 */
function asShowMessage_Fukusha(vMessage) {
    $("#spanJyokenMessage_Fukusha").html(vMessage);
    $("#idCommonMessageBlock_Fukusha").show();
    afAjaxWaitHide();
}

-->
</script>
<%
'End Sub
%>