<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.7.14 新規作成  by 池松
'*				  : Rev 13.6.4  金額表示対応（※グラフの金額表示は未対応） by 高木
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.7.14 新規作成  by 池松
'*			　: Rev 13.6.4  金額表示対応（※グラフの金額表示は未対応） by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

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
			if ($("#idTenpoSelector").length > 0){
				$("#idTenpoSelector").css("display","");
			}
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
})

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(jErrCd){

	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
	$("#idSearchLayer").hide();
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
// 機能概要: ｺﾏﾝﾄﾞ(ｸﾞﾗﾌ出力)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgGraphDisplay(jFlg){
	if (jFlg == 0){
		$("#imgGraph").hide();
	}else{
		$("#imgGraph").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(詳細分析)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgBunsekiDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDetail").hide();
	}else{
		$("#imgDetail").show();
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
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	csSetCookie("RdoJyoken",$("input[name=rdoDateJyoken]:checked").val());	// 対象期間(年月日)
	csSetCookie("RdoKikan",$("input[name=rdoDateKikan]:checked").val());	// 対象期間条件(単日/範囲)
	csSetCookie("RdoSort",$("input[name=rdoSort]:checked").val());			// 出力順
	
	// 出力内容(本部ログイン時のみ)
	if (frmKensaku.hidTenpoKbn.value == "1"){
		csSetCookie("RdoShuturyoku",$("input[name=rdoShuturyoku]:checked").val());
	}
	
	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();
}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	frmKensaku.hidRdoJyoken.value = $("input[name=rdoDateJyoken]:checked").val();		    // 対象期間(年/月/日)
	frmKensaku.hidRdoKikan.value  = $("input[name=rdoDateKikan]:checked").val();		    // 対象期間(単日/範囲)
	
	if(frmKensaku.selFromYear){frmKensaku.hidSelYF.value   = frmKensaku.selFromYear.value;} // 対象年（FROM)
    if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;} // 対象月（FROM)
    if(frmKensaku.selFromDay){frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}     // 対象日（FROM)
    if($("input[name=rdoDateKikan]:checked").val() == 2){
		if(frmKensaku.selToYear){frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}   // 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;} // 対象月(TO)
		if(frmKensaku.selToDay){frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}     // 対象日(TO)
	}
	
	frmKensaku.hidRdoSort.value   = $("input[name=rdoSort]:checked").val();				    // 出力順
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;							// 選択企業CD
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、出力内容を保存
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidRdoShuturyoku.value = $("input[name=rdoShuturyoku]:checked").val();	// 出力区分
	 	frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpoList);		// 店舗名称ﾏﾙﾁｾﾚｸﾄ選択値
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ、店舗明細
	 	frmKensaku.hidRdoShuturyoku.value = 0;
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpoList.value;
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(){

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value

    // ---- 画面検索項目 ----
    kensakudata['rdoDateJyoken'] = frmKensaku.hidRdoJyoken.value;	  // 検索条件(年/月/日)
    kensakudata['rdoDateKikan']  = frmKensaku.hidRdoKikan.value;	  // 対象期間条件(単日/範囲)
    kensakudata['selFromYear']  = frmKensaku.hidSelYF.value			  // 対象年（FROM)
    kensakudata['selFromMonth'] = frmKensaku.hidSelMF.value			  // 対象月（FROM)
    kensakudata['selFromDay']   = frmKensaku.hidSelDF.value			  // 対象日（FROM)
	kensakudata['selToYear']    = frmKensaku.hidSelYT.value			  // 対象年（TO)
    kensakudata['selToMonth']   = frmKensaku.hidSelMT.value			  // 対象月（TO)
    kensakudata['selToDay']     = frmKensaku.hidSelDT.value			  // 対象日（TO)
	kensakudata['rdoSortOrder']	= frmKensaku.hidRdoSort.value;		  // 出力順
	kensakudata['MeisaiselKigyo']  = frmKensaku.hidSelKigyoCd.value;  // 抽出対象企業CD
	kensakudata['MeisaiselTenpo']  = frmKensaku.hidSelTenpoCd.value;  // 抽出対象店舗CD
	kensakudata['rdoShuturyoku'] = frmKensaku.hidRdoShuturyoku.value; // 出力内容
	kensakudata['KigyoCd']       = frmKensaku.hidSelKigyo.value;	  // 企業CD
	kensakudata['TenpoCd']       = frmKensaku.hidSelTenpo.value;	  // 店舗名称ﾏﾙﾁｾﾚｸﾄ選択値
	
	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
    // 次画面での検索実行ﾌﾗｸﾞ
    kensakudata['nextSearchExecuteFlg'] = 1;
	
	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var jRdoVal;
	var jDispCnt
	
	jDispCnt = '<%=request("hidDispCount")%>';
	
	// メニューからの遷移時のみ、検索条件よりCookieを読み込む
	if (jDispCnt == ""){
		//対象期間(年度/月度/日)
		jRdoVal = csGetCookie("RdoJyoken");
		if (jRdoVal == ''){jRdoVal=3}
		document.frmKensaku.rdoDateJyoken[jRdoVal-1].checked = true;

		//対象期間条件(単日/範囲)
		jRdoVal = csGetCookie("RdoKikan");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;

		// 対象期間の初期化
		cfInitDateSelect();
	
		//出力順
		jRdoVal = csGetCookie("RdoSort");
		if (jRdoVal == ''){jRdoVal=1}
		frmKensaku.rdoSort[jRdoVal-1].checked = true;
	
		//出力内容(本部ログイン時のみ)
		if (frmKensaku.hidTenpoKbn.value == "1"){
			jRdoVal = csGetCookie("RdoShuturyoku");
			if (jRdoVal == ''){jRdoVal=2}
			document.frmKensaku.rdoShuturyoku[jRdoVal].checked = true;
		}
		
		// ﾒﾆｭｰからの遷移時、店舗ﾏﾙﾁｾﾚｸﾄを活性状態に設定
		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){
	// 新規の検索時は抽出対象店舗CDをｸﾘｱする
	frmKensaku.hidSelKigyoCd.value = "";
	frmKensaku.hidSelTenpoCd.value = "";
	
	// 入力チェックを実施
	// 年が1900～9999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
	if(!csjCheckYear()){
		return false;
	}
	
	// 入力チェックを実施
	if (!csjTaisyobiChk()){
		return false;
	}
	/*
		出力順：金額順でのグラフ表示は行わない
		※グラフの金額表示は未対応 Rev 13.6.4
	*/
	if (jBtnMode == 3 && $("input[name=rdoSort]:checked").val() == 4){
		$("input[name=rdoSort]:checked").focus();
		alert("出力順「金額順」でのグラフ表示はできません。");
		return false;
	}
	
	// 店舗が1件も選択されていない場合、エラー(本部ログイン時のみ)
	if (frmKensaku.hidTenpoKbn.value == "1"){
		var jSelTenpo = asjGetMultipleValue(frmKensaku.selTenpoList);
		if (jSelTenpo == ""){
			alert(cfReplaceMessage(MSG_ERR001, '店舗'));
			return false;
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	var jSelTenpoCd = 0;
	if(jBtnMode == 1){
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下での明細出力時、検索条件に店舗CDを含む
		jSelTenpoCd = 1;
	}
	
	// Ajax処理開始
	asjExecute(jBtnMode, 1, jSelTenpoCd);
 }
 
// ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
 }
 
// ==========================================
// 機能概要: 入力チェック(対象期間範囲)
// ==========================================
function csjTaisyobiChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	var jHani;
	
	jHani = $("input[name=rdoDateKikan]:checked").val();
	jYMD  = $("input[name=rdoDateJyoken]:checked").val();
	
	//年(FROM)の入力チェック(ﾌﾞﾗﾝｸ、数値)
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
	if(jHani == "2"){
		//年(TO)の入力チェック(ﾌﾞﾗﾝｸ、数値/範囲指定の場合のみ)
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
	}
	
	if (jYMD == 1){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				frmKensaku.selFromYear.focus();
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (jYMD == 2){
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				frmKensaku.selFromYear.focus();
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				return false;
			}
		}
		
	//日	
	}else{
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		// Toのチェック、大小比較は範囲指定時のみ
		if(jHani == "2"){
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>

			//対象年月日(From,To)大小比較チェック
			var dayF
			var dayT
			
			dayF = frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
			dayT = frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
			if(dayF > dayT){
				// 「日付の範囲指定が間違っています」
				frmKensaku.selFromYear.focus();
				alert(cfReplaceMessage(MSG_ERR002_1, '日付'));
				return false;
			}
		}
	}
	return true;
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

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(jBtnMode, jWkCreateFlg, jTenpoSelFlg){
	// jWkCreateFlg:1　････ WKの作成う
	// jWkCreateFlg:0　････ WKの作成を行わない
	
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jTenpoSelFlg:0 ････ 店舗CDを条件に含まない
	// jTenpoSelFlg:1 ････ 店舗CDを条件に含む
	
	// 検索条件を設定 - ﾏﾙﾁ選択ﾘｽﾄ値の設定
	// 地区・業態の場合、selTenpoListは"0" / 総合計の場合、selMeiai、selTenpoListは"0"

    // WK未作成時用ﾊﾟﾗﾒｰﾀ初期化
    var jWkCreateDate = '';   // ワーク作成日付
    var jDataExist = '0';	  // Wkﾃﾞｰﾀ存在ﾌﾗｸﾞ
    var jErrorCd = '0';       // ｴﾗｰｺｰﾄﾞ(=3時、対象期間ﾁｪｯｸｴﾗｰ)
    
	if (jWkCreateFlg != 1){
		// WK未作成時ﾊﾟﾗﾒｰﾀ設定
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jDataExist = frmMeisai.hidDataExistFlg.value;
		jErrorCd = frmMeisai.hidErrorCd.value;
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
	
	// Load先を決定する
	var jLoad;
	
	jLoad = "#divMeisai";
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	
	//検索条件非表示
    $("#divKensaku").hide();
	
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
    var xDataMap = {
         selFromYear        : frmKensaku.hidSelYF.value
        ,selFromMonth       : frmKensaku.hidSelMF.value
        ,selFromDay         : frmKensaku.hidSelDF.value
        ,selToYear          : frmKensaku.hidSelYT.value
        ,selToMonth         : frmKensaku.hidSelMT.value
        ,selToDay           : frmKensaku.hidSelDT.value
        ,rdoJyoken          : frmKensaku.hidRdoJyoken.value
        ,rdoKikan	        : frmKensaku.hidRdoKikan.value
        ,rdoSort            : frmKensaku.hidRdoSort.value
        ,rdoShuturyoku      : frmKensaku.hidRdoShuturyoku.value
        ,selKigyoList       : frmKensaku.hidSelKigyo.value
        ,selTenpoList       : frmKensaku.hidSelTenpo.value
        ,searchKigyoCd      : frmKensaku.hidSelKigyoCd.value
        ,searchTenpoCd      : frmKensaku.hidSelTenpoCd.value
        ,wkCreateFlg        : jWkCreateFlg
        ,wkCreateDate       : jWkCreateDate
        ,dispMode           : jBtnMode
        ,addJyokenTenpo     : jTenpoSelFlg
        ,kitenbi            : frmKensaku.Select_Common_KitenDay.value
        ,wkDataExist        : jDataExist
        ,totalDataChkError  : jErrorCd
        ,hidPage            : frmKensaku.hidPage.value
        ,hidDate            : frmKensaku.hidDate.value
        ,hidTime            : frmKensaku.hidTime.value
    };
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : jLoad
        ,name       : "asjExecute"
        ,url        : "../tar150/crw.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // 通信成功
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            var xErrorHtml = "<% Response.Write MSG_ERR057 %>";
            xErrorHtml = "<span class='forMessage'>" + xErrorHtml + "</span>";
            xErrorHtml = "<td nowrap align='center'>" + xErrorHtml + "</td>";
            xErrorHtml = "<tr valign='center'>" + xErrorHtml + "</tr>";
            xErrorHtml = "<table align='center' height='100px' width='100%'>" + xErrorHtml + "</table>";
            $("#divMeisai").html(xErrorHtml);
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            $("#Ajax_divWait").hide();
            <%' ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可 '%>
            asjSetImgKensakuDisplay(1);  // 検索実行ボタン
            asjSetImgPrevDisplay(1);     // プレビューボタン
            asjSetImgGraphDisplay(1);    // グラフ出力ボタン
            asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
        }
    });
}

// ==========================================
// 機能概要: 画面遷移時、ﾌﾗｸﾞがONの場合は検索処理実行
// ==========================================
function asjSearchExecute() {

	if(frmKensaku.nextSearchExecuteFlg.value == 1){
	    DelayExecute("asjPrepareExecuteForPageMove()");
	}	
}

-->
</script>
<%
End Sub
%>