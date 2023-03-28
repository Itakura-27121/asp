<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*            : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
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
		    $("#idSearchLayer").attr("src","<%cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA)%>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    $("#idTenpoSelector").css("display","");
		    $("#idKigyoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA)%>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
			
		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
    });
})

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(jErrCd){

	// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
	asjAllCommandButtonDispChange(0);
	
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
// 機能概要: ｺﾏﾝﾄﾞ(ﾀﾞｳﾝﾛｰﾄﾞ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgDownLoadDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDownLoad").hide();
	}else{
		$("#imgDownLoad").show();
	}
}

// ==========================================
// 機能概要: 予測期間(予測方法)切替時処理
// ==========================================
function asjSetItemForEstimateKind(jFlg){
	// jFlg : 0 ⇒ 予測期間より予測
	// jFlg : 1 ⇒ 売上予測日別入力 
	
	if(jFlg == 0){
		// 期間、日付表示
		$("#divRdoEstimateRange").css("display","");
		// 日付は月度/期間切替の関数呼出
		asjSetItemForEstimateRange($("input[name=rdoEstimateRange]:checked").val());
		$("#divIncludeHolidaySale").css("display","");
	}else{
		// 期間、日付非表示
		$("#divRdoEstimateRange").css("display","none");
		$("#divGetsudo").css("display","none");
		$("#divKikan").css("display","none");
		$("#divIncludeHolidaySale").css("display","none");
	}
}

// ==========================================
// 機能概要: 予測期間(月度/期間)切替時処理
// ==========================================
function asjSetItemForEstimateRange(jFlg){
	// jFlg : 0 ⇒ 月度
	// jFlg : 1 ⇒ 期間
	
	if(jFlg == 0){
		// 過去ｘヶ月 を表示
		$("#divGetsudo").css("display","");
		$("#divKikan").css("display","none");
	}else{
		// 日付の範囲を表示
		$("#divGetsudo").css("display","none");
		$("#divKikan").css("display","");
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){
	// 予測期間(予測方法)
    csSetCookie("RdoEstimateKind", $("input[name=rdoEstimateKind]:checked").val());

    // 祝日売上取得フラグ
	csSetCookie("RdoIncludeHolidaySale", $("input[name=rdoIncludeHolidaySale]:checked").val());

	// 原価金額表示区分(表示されている場合のみ)
	if (((frmKensaku.hidTenpoKbn.value == '1' && '<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_NORMAL)%>') || ('<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_SVR)%>')) && '<%cwStr(apstrGenkaDispFlg)%>' == '1'){
		csSetCookie("RdoAmount", $("input[name=rdoAmount]:checked").val());
	}

	// 帳票表示設定
	csSetCookie("RdoRptOutput", $("input[name=rdoRptOutput]:checked").val());

    // 出力形式
	csSetCookie("RdoOutputType", $("input[name=lngOutputType]:checked").val());

	// 総人件費率計算方法
	csSetCookie("RdoPersonalCostRateCalculateMethod", $("input[name=lngPersonalCostRateCalculateMethod]:checked").val());

	// 検索条件用隠し項目設定
	asjSethidItemsForSearch();
}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){
	
	// 対象期間(年・月)
	if (frmKensaku.hidSelTaisyoYear){
		frmKensaku.hidSelTaisyoYear.value = frmKensaku.selTaisyo_Year.value;
	}
	
	if (frmKensaku.hidSelTaisyoMonth){
		frmKensaku.hidSelTaisyoMonth.value = frmKensaku.selTaisyo_Month.value;
	}
	
	// 予測期間
	frmKensaku.hidRdoEstimateKind.value = $("input[name=rdoEstimateKind]:checked").val();
	frmKensaku.hidRdoEstimateRange.value = $("input[name=rdoEstimateRange]:checked").val();
	
	// 予測期間(月度)
	if (frmKensaku.hidSelGetsudoY){
		frmKensaku.hidSelGetsudoY.value = frmKensaku.selGetsudoY.value;
	}
	
	if (frmKensaku.hidSelGetsudoM){
		frmKensaku.hidSelGetsudoM.value = frmKensaku.selGetsudoM.value;
	}
	
	if (frmKensaku.hidSelPastRange){
		frmKensaku.hidSelPastRange.value = frmKensaku.selPastRange.value;
	}
	
	// 予測期間(期間)
	if(frmKensaku.selFromYear){
		frmKensaku.hidSelYF.value   = frmKensaku.selFromYear.value;
	}
	
	if(frmKensaku.selFromMonth){
		frmKensaku.hidSelMF.value   = frmKensaku.selFromMonth.value;
	}
	
	if(frmKensaku.selFromDay){
		frmKensaku.hidSelDF.value   = frmKensaku.selFromDay.value;
	}
	
	if(frmKensaku.selToYear){
		frmKensaku.hidSelYT.value   = frmKensaku.selToYear.value;
	}
	
	if(frmKensaku.selToMonth){
		frmKensaku.hidSelMT.value   = frmKensaku.selToMonth.value;
	}
	
	if(frmKensaku.selToDay){
		frmKensaku.hidSelDT.value   = frmKensaku.selToDay.value;
	}
	
    // 祝日を予測期間に含む／含まない
	if(frmKensaku.hidRdoIncludeHolidaySale){
	    frmKensaku.hidRdoIncludeHolidaySale.value = $("input[name=rdoIncludeHolidaySale]:checked").val();
	}
	
	// 原価金額表示区分
	// 店舗・ジーログイン時は隠し項目よりセット
	if(frmKensaku.hidRdoAmount){
		frmKensaku.hidRdoAmount.value = frmKensaku.rdoAmount.value;
	}
	
	// 本部・SVRログイン時、かつ原価表示区分表示の場合はチェックボックスの選択値をセットし直す
	if (((frmKensaku.hidTenpoKbn.value == '1' && '<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_NORMAL)%>') || '<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_SVR)%>') && '<%cwStr(apstrGenkaDispFlg)%>' == '1'){
		if(frmKensaku.hidRdoAmount){
			frmKensaku.hidRdoAmount.value = $("input[name=rdoAmount]:checked").val();
		}
	}
	
	// 帳票表示区分
	if(frmKensaku.hidRdoRptOutput){
		frmKensaku.hidRdoRptOutput.value = $("input[name=rdoRptOutput]:checked").val();
	}
	
    // 出力形式
	if(frmKensaku.hidRdoOutputType){
	    frmKensaku.hidRdoOutputType.value = $("input[name=lngOutputType]:checked").val();
	}
	
	// 総人件費率計算方法
	if(frmKensaku.hidRdoPersonalCostRateCalculateMethod){
	    frmKensaku.hidRdoPersonalCostRateCalculateMethod.value = $("input[name=lngPersonalCostRateCalculateMethod]:checked").val();
	}
		
	// 選択企業CD
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;
	
	// 選択店舗
	if (frmKensaku.hidTenpoKbn.value == "1"){
		frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpoList);
	}else{
		// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ・店舗別店舗明細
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
	
    backflg = 1;
    count = 0;

    // ---- 画面検索項目 ----
    kensakudata['selTaisyoYear']     = frmKensaku.hidSelTaisyoYear.value;     // 対象期間(年)
    kensakudata['selTaisyoMonth']    = frmKensaku.hidSelTaisyoMonth.value;    // 対象期間(月)
    kensakudata['rdoEstimateKind']   = frmKensaku.hidRdoEstimateKind.value;   // 予測期間(予測方法)
    kensakudata['rdoEstimateRange']  = frmKensaku.hidRdoEstimateRange.value;  // 予測期間(期間/月度)
    kensakudata['selGetsudoY']		 = frmKensaku.hidSelGetsudoY.value;		  // 予測期間(月度_年)
    kensakudata['selGetsudoM']		 = frmKensaku.hidSelGetsudoM.value;		  // 予測期間(月度_月)
    kensakudata['selPastRange']		 = frmKensaku.hidSelPastRange.value;      // 予測期間(過去xヶ月)
    kensakudata['selFromYear']		 = frmKensaku.hidSelYF.value;			  // 予測期間年（FROM)
    kensakudata['selFromMonth']		 = frmKensaku.hidSelMF.value;			  // 予測期間月（FROM)
    kensakudata['selFromDay']		 = frmKensaku.hidSelDF.value;			  // 予測期間日（FROM)
    kensakudata['selToYear']		 = frmKensaku.hidSelYT.value;		  	  // 予測期間年（TO)
    kensakudata['selToMonth']		 = frmKensaku.hidSelMT.value;		  	  // 予測期間月（TO)
    kensakudata['selToDay']			 = frmKensaku.hidSelDT.value;		  	  // 予測期間日（TO)
    kensakudata['rdoIncludeHolidaySale'] = frmKensaku.hidRdoIncludeHolidaySale.value;	//(1:祝日の売上を予測期間に含める / 0:含めない)
    kensakudata['rdoAmount']         = frmKensaku.hidRdoAmount.value;		  // 原価金額表示区分
    kensakudata['rdoRptOutput']	     = frmKensaku.hidRdoRptOutput.value;	  // 帳票表示区分
    kensakudata['rdoOutputType']	 = frmKensaku.hidRdoOutputType.value;	  // 出力形式
    kensakudata['rdoPersonalCostRateCalculateMethod'] = frmKensaku.hidRdoPersonalCostRateCalculateMethod.value; // 総人件費率計算方法
	kensakudata['MeisaiselKigyo']  = frmKensaku.hidSelMeisaiKigyo.value;      // 抽出対象企業CD
	kensakudata['MeisaiselTenpo']  = frmKensaku.hidSelMeisaiTenpo.value;      // 抽出対象店舗CD
	kensakudata['KigyoCd']         = frmKensaku.hidSelKigyo.value;			  // 企業CD(検索条件選択値)
	kensakudata['TenpoCd']         = frmKensaku.hidSelTenpo.value;			  // 店舗CD(検索条件選択値)

	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var jRdoVal;
	var jDispCnt;
	
	jDispCnt = '<%cwStr(request("hidDispCount"))%>';
	// ﾒﾆｭｰからの遷移時のみ、Cookie値から設定値を読み込む
	if (jDispCnt == ""){
		// 予測期間(予測方法)
		jRdoVal = csGetCookie("RdoEstimateKind");
		if (jRdoVal == ''){jRdoVal=0}
		if (document.frmKensaku.rdoEstimateKind){
			document.frmKensaku.rdoEstimateKind[jRdoVal].checked = true;
		}
		
		// 予測期間の表示制御を行う
		jRdoVal = $("input[name=rdoEstimateKind]:checked").val();
		asjSetItemForEstimateKind(jRdoVal);
		
	    // 祝日を予測期間に含める / 含めない
		jRdoVal = csGetCookie("RdoIncludeHolidaySale");
		if (jRdoVal == ''){jRdoVal=1}
		if (document.frmKensaku.rdoIncludeHolidaySale){
		    $("input[name=rdoIncludeHolidaySale]").val([jRdoVal]);
		}

		// 原価金額表示区分
		jRdoVal = csGetCookie("RdoAmount");
		if (jRdoVal == ''){jRdoVal=0}
		
		// 原価金額表示区分表示時のみ、値をセットする
		if (((frmKensaku.hidTenpoKbn.value == '1' && '<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_NORMAL)%>') || ('<%cwStr(apintFcKbn)%>' == '<%cwStr(G_CON_FC_MODE_SVR)%>')) && '<%cwStr(apstrGenkaDispFlg)%>' == '1'){
			if (document.frmKensaku.rdoAmount) {
				document.frmKensaku.rdoAmount[jRdoVal].checked = true;
			}
		}
		
		// 帳票出力区分
		jRdoVal = csGetCookie("RdoRptOutput");
		if (jRdoVal == ''){jRdoVal=0}
		if (document.frmKensaku.rdoRptOutput){
			document.frmKensaku.rdoRptOutput[jRdoVal].checked = true;
		}
		
	    // 出力形式
		jRdoVal = csGetCookie("RdoOutputType");
		if (jRdoVal == ''){jRdoVal=<%cwStr(P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY)%>}
		if (document.frmKensaku.lngOutputType){
		    document.frmKensaku.lngOutputType[jRdoVal].checked = true;
		}
		
		// 総人件費率計算方法
		jRdoVal = csGetCookie("RdoPersonalCostRateCalculateMethod");
		if (jRdoVal == ''){jRdoVal=<%cwStr(P_CON_TOTAL_PERSONAL_COST)%>}
		if (document.frmKensaku.lngPersonalCostRateCalculateMethod){
		    document.frmKensaku.lngPersonalCostRateCalculateMethod[jRdoVal].checked = true;
		}
		
		// 予測期間の曜日設定(FROM/TO)
		cfSetCalenderDayName(document.frmKensaku.selFromYear.value, 
							 document.frmKensaku.selFromMonth.value, 
							 document.frmKensaku.selFromDay.value, 
							 'idFromYoubi');
							 
		cfSetCalenderDayName(document.frmKensaku.selToYear.value, 
							 document.frmKensaku.selToMonth.value, 
							 document.frmKensaku.selToDay.value, 
							 'idToYoubi');
		
		// 企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		
		// 店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){
	// 新規の検索時は抽出対象企業、店舗CDをｸﾘｱする
	frmKensaku.hidSelMeisaiTenpo.value = "";
	frmKensaku.hidSelMeisaiKigyo.value = "";
	
	// 対象期間入力チェック
	if (!csjTaisyoDateChk()){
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
	
	var jKind;
	jKind  = $("input[name=rdoEstimateKind]:checked").val();
	
	// 入力チェックを実施(「予測期間より予測」時のみ)
	if (jKind == 0){
		if (!csjEstimateDateChk()){
			return false;
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
	asjAllCommandButtonDispChange(0);
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	var jSelTenpoCd = 0;
	if(jBtnMode == 1){
		// 検索ﾎﾞﾀﾝ押下での明細出力時、検索条件に店舗CDを含む
		jSelTenpoCd = 1;
	}
	
	// Ajax処理開始
	asjExecute(jBtnMode, 1, jSelTenpoCd, 1);
 }
 
// ==========================================
// 機能概要: 入力チェック(対象期間)
// ==========================================
function csjTaisyoDateChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	// NULL、数値チェック
	if(!csFuncIsBlank(frmKensaku.selTaisyo_Year, '対象期間')){ return false; }
	if(!csFuncIsNumeric(frmKensaku.selTaisyo_Year)){ return false; }

	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	
	if ($("#idTaisyo_Year").val() < J_MIN_YEAR){
		$("#idTaisyo_Year").focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#idTaisyo_Year").val()){
		$("#idTaisyo_Year").focus();
		alert(MSG_ERR012);
		return false;
	}
	
	return true;
}

// ==========================================
// 機能概要: 入力チェック(予測期間)
// ==========================================
function csjEstimateDateChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric2 %>
// 日付比較チェック
<% Call csFuncDatecompare %>

	var jRange;
	jRange = $("input[name=rdoEstimateRange]:checked").val();

	if (jRange == 1){
		// (2) 予測期間=期間の場合
		// NULLチェック
		if (!csFuncIsBlank(frmKensaku.selFromYear, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromMonth, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromDay, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToYear, '予測期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToMonth, '予測期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToDay, '予測期間To')){ return false; }
		
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
		//対象年月日(From,To)大小比較チェック
		if (!csFuncDatecompare(frmKensaku.selFromYear, frmKensaku.selFromMonth, frmKensaku.selFromDay,frmKensaku.selToYear, frmKensaku.selToMonth, frmKensaku.selToDay)) {
			frmKensaku.selFromYear.focus();
			return false;
		}

		// 範囲チェック(6か月を超えている場合はエラー)
		var xStartDate = new Date(frmKensaku.selFromYear.value + '/' + frmKensaku.selFromMonth.value + '/' + frmKensaku.selFromDay.value);
		var xEndDate = new Date(frmKensaku.selToYear.value + '/' + frmKensaku.selToMonth.value + '/' + frmKensaku.selToDay.value);
		xStartDate.setMonth(xStartDate.getMonth() + 6);
		xStartDate.setDate(xStartDate.getDate() - 1);
		if ((xStartDate < xEndDate) == true){
		    alert("予測期間は6カ月以内を設定してください。");
		    frmKensaku.selFromYear.focus();
			return false;
		}
	}
	return true;
}

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
function asjExecute(jBtnMode, jWkCreateFlg, jTenpoSelFlg, jLogInsFlg){
    // jBtnMode:1 ････ 検索実行(明細表示)
    // jBtnMode:2 ････ PDFプレビュー

    // jWkCreateFlg:1　････ WKの作成を行う
    // jWkCreateFlg:0　････ WKの作成を行わない
	
    // jTenpoSelFlg:0 ････ 店舗CDを条件に含まない
    // jTenpoSelFlg:1 ････ 店舗CDを条件に含む
	
    // jLogInsFlg:0 ････ 操作履歴ログ出力する
    // jLogInsFlg:1 ････ 操作履歴ログ出力しない
	
    // WK未作成時用ﾊﾟﾗﾒｰﾀ初期化
    var jWkCreateDate = '';   // ワーク作成日付
    var jWkExistFlg = '0';    // wk存在ﾁｪｯｸﾌﾗｸﾞ
    var jBackFlg = 0;		  // シフトからの戻りフラグ
    var jPageMove = "";		  // 画面遷移判定フラグ
    var jUriDate = "";		  // 売上日

    if (jWkCreateFlg != 1){
        // WK未作成時ﾊﾟﾗﾒｰﾀ設定
        jWkCreateDate = frmKensaku.hidWkCreateDate.value;
    }
	
    // シフトからの戻り時、遷移パラメータを検索条件にセット
    jBackFlg = frmKensaku.hidBackSeniFlg.value;
    if (jBackFlg == 1){
        jPageMove = "back";
        jUriDate = frmKensaku.hidUriageDate.value;
        frmKensaku.hidBackSeniFlg.value = "";
    }

    //明細画面をｸﾘｱ
    // PDF出力 かつ Wk未作成時は明細をクリアしない
    if(jBtnMode != 2 || jWkCreateFlg != 0){
        $("#divMeisai").html('');
    }
	
    $("#divMeisaiForPDF").html('');
	
    // Wait画像表示
    $("#Ajax_divWait").show();
	
    // Load先を決定する
    var jLoad;
	
    jLoad = "#divMeisai";
    if(jBtnMode == 2 && jWkCreateFlg == 0){
        jLoad = "#divMeisaiForPDF";
    }
	
    //検索条件非表示
    $("#divKensaku").hide();
	
    //出力条件ボタン制御
    $("#idSearchLayer").attr("src","<%cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA)%>");
    $("#idSearchLayer").attr("alt","出力条件を表示します");
	
    var xDataMap={
        selTaisyoYear       : frmKensaku.hidSelTaisyoYear.value
        ,selTaisyoMonth     : frmKensaku.hidSelTaisyoMonth.value
        ,rdoEstimateKind    : frmKensaku.hidRdoEstimateKind.value
        ,rdoEstimateRange   : frmKensaku.hidRdoEstimateRange.value
        ,selGetsudoY        : frmKensaku.hidSelGetsudoY.value
        ,selGetsudoM        : frmKensaku.hidSelGetsudoM.value
        ,selPastRange       : frmKensaku.hidSelPastRange.value
        ,selFromYear        : frmKensaku.hidSelYF.value
        ,selFromMonth       : frmKensaku.hidSelMF.value
        ,selFromDay         : frmKensaku.hidSelDF.value
        ,selToYear          : frmKensaku.hidSelYT.value
        ,selToMonth         : frmKensaku.hidSelMT.value
        ,selToDay           : frmKensaku.hidSelDT.value
        ,rdoIncludeHolidaySale : frmKensaku.hidRdoIncludeHolidaySale.value
        ,selKigyoList       : frmKensaku.hidSelKigyo.value
        ,selTenpoList       : frmKensaku.hidSelTenpo.value
        ,rdoAmount          : frmKensaku.hidRdoAmount.value
        ,rdoRptOutput       : frmKensaku.hidRdoRptOutput.value
        ,rdoOutputType      : frmKensaku.hidRdoOutputType.value
        ,rdoPersonalCostRateCalculateMethod : frmKensaku.hidRdoPersonalCostRateCalculateMethod.value
        ,editFlg            : jBtnMode
        ,wkCreateFlg        : jWkCreateFlg
        ,wkCreateDate       : jWkCreateDate
        ,addJyokenTenpo     : jTenpoSelFlg
        ,searchKigyoCd      : frmKensaku.hidSelMeisaiKigyo.value
        ,searchTenpoCd      : frmKensaku.hidSelMeisaiTenpo.value
        ,kitenbi            : frmKensaku.Select_Common_KitenDay.value
        ,logInsFlg          : jLogInsFlg
        ,pageMove           : jPageMove
        ,uridate            : jUriDate
        ,hidPage            : frmKensaku.hidPage.value
        ,hidDate            : frmKensaku.hidDate.value
        ,hidTime            : frmKensaku.hidTime.value
        ,sessID             : frmKensaku.hidSessID.value
        ,backflg            : jBackFlg
    }

	csAspitLoad({
	    selector   : jLoad
       ,name       : "asjExecute"
       ,url        : "../tar940/crw.asp"
       ,data       : xDataMap
       ,procid     : "<% cwStr(SESSION("PROCID")) %>"
       ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理

           if (!csSessionCheck_Ajax(responseText)) {
               return;
           } else {	
               if (textStatus == "success") {
                   // 通信成功                   
                   $("#hidOutputType").val(frmKensaku.hidRdoOutputType.value);   //ダウンロード用に出力形式保持
                   $("#hidPersonalCostRateCalculateMethod").val(frmKensaku.hidRdoPersonalCostRateCalculateMethod.value);
                   // 明細の表示設定
                   asjMeisaiDispSet();
               } else if (textStatus == "timeout") {
                   // ﾀｲﾑｱｳﾄ
                   asjSetTimeOutHtml();
               } else {
                   // 通信失敗
                   alert(MSG_ERR010);
               }
               //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可(ダウンロードボタンはデータがある場合のみ)
               asjSetImgKensakuDisplay(1);  // 検索実行ボタン
               asjSetImgPrevDisplay(1);	 // プレビューボタン
               asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
           }

	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
	    }
    });
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="100px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: シフトからの戻り遷移時、明細を表示する
// ==========================================
function asjMeisaiDisplay() {

	// 予測期間(FROM/TO)の曜日を設定する
	cfSetCalenderDayName(document.frmKensaku.selFromYear.value, 
						 document.frmKensaku.selFromMonth.value, 
						 document.frmKensaku.selFromDay.value, 
						 'idFromYoubi');
							 
	cfSetCalenderDayName(document.frmKensaku.selToYear.value, 
						 document.frmKensaku.selToMonth.value, 
						 document.frmKensaku.selToDay.value, 
						 'idToYoubi');
	
    // 予測期間の表示制御を行う
	var jRdoVal = $("input[name=rdoEstimateKind]:checked").val();
	asjSetItemForEstimateKind(jRdoVal);

	// 検索実行(セレクトボックスが表示されるまで待つ)
	DelayExecute("asjSearchForPageBack()");
}

// ==========================================
// 機能概要: コマンドボタン非表示、検索実行(シフトからの戻り時)
// ==========================================
function asjSearchForPageBack() {
	
	// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
	asjAllCommandButtonDispChange(0);
	
	// Ajax処理開始
	DelayExecute("asjExecute(1, 0, 1, 1)");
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
// 機能概要: ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ押下時
// ==========================================
function asjDownload() {
	$("input[name='hidPhase']").val("CSV");
	$("#idHidStrMakeDateTime").val($("#idWkCreateDate").val());
	$("#idFrmDL").submit();
}
-->
</script>
<%
End Sub
%>