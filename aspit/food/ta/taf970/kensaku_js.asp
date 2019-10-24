<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.5.7 新勤怠管理3次フェーズ対応 by 池松
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
		// 明細が表示されており、かつ予測金額チェックがOKの場合のみ処理を実施
		if($("input[name='hidInputChkFlg']").val() == 0) {
			$("#divKensaku").toggle()
			if ($("#divKensaku").is(':visible')){
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
			    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
			    $("#idTenpoSelector").css("display","");
			    $("#idKigyoSelector").css("display","");
			}else{
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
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
		}
    });
})

// ==========================================
// 機能概要: 画面表示初期処理
// ==========================================
function asjInitDisplay(vErrCd){
	
	// 初期画面生成エラー時、ボタン・検索条件部非表示
	// ただし、処理フェーズが検索や更新の際は、検索ボタンと検索部を表示する
	if ('<%=Request("hidPhase") %>' != '<%=P_CON_SEARCH %>' && '<%=Request("hidPhase") %>' != '<%=P_CON_UPDATE %>'){
		if (vErrCd != 0) {
			// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
			asjAllCommandButtonDispChange(0);
	
			// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
			$("#idSearchLayer").hide();
			return;
		}
	}
	
	// 対象期間、予測期間の曜日を設定
	asjSetYoubiForTaiFrom();
	asjSetYoubiForTaiTo();
	asjSetYoubiForYosFrom();
	asjSetYoubiForYosTo();
	
	// 企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
		
	// 店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}
	
	// 処理フェーズが検索・更新の場合、更新ボタン表示
	if (('<%=Request("hidPhase") %>' == '<%=P_CON_SEARCH %>' || '<%=Request("hidPhase") %>' == '<%=P_CON_UPDATE %>')){
		
		if ('<%=apMeisaiMsgCd%>' == 0) {
			// 明細表示処理でエラーがない場合のみ、表示
			asjSetImgUpdateDisplay(1);
		}
				
		//検索条件非表示
		$("#divKensaku").hide();
	
		//出力条件ボタン制御
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(vFlg){
	if (vFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(更新)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgUpdateDisplay(vFlg){
	if (vFlg == 0){
		$("#imgUpdate").hide();
	}else{
		$("#imgUpdate").show();
	}
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(vFlg)
{
	asjSetImgKensakuDisplay(vFlg);  // 検索実行ボタン
	asjSetImgUpdateDisplay(vFlg);	// プレビューボタン
}

// ==========================================
// 機能概要: リセットボタン押下時処理
// ==========================================
function asjSetInitSearchItem()
{
	// 明細が表示されており、かつ予測金額チェックがOKの場合のみ処理を実施
	if($("input[name='hidInputChkFlg']").val() == 0) {
		// 各種検索項目の初期値を設定する
		document.frmKensaku.rdoEstimateRange[0].checked = true; // 検索条件
		document.frmKensaku.selTaisyo_Year.value = frmKensaku.hidResetTaisyoYear.value;		// 対象期間(月度・年)
		document.frmKensaku.selTaisyo_Month.value = frmKensaku.hidResetTaisyoMonth.value;	// 対象期間(月度・月)
		document.frmKensaku.selFromYearT.value = "";	// 対象期間(期間・FROM年)
		document.frmKensaku.selFromMonthT.value = "";	// 対象期間(期間・FROM月)
		document.frmKensaku.selFromDayT.value = "";		// 対象期間(期間・FROM日)
		document.frmKensaku.selToYearT.value = "";		// 対象期間(期間・TO年)
		document.frmKensaku.selToMonthT.value = "";		// 対象期間(期間・TO月)
		document.frmKensaku.selToDayT.value = "";		// 対象期間(期間・TO日)
		document.frmKensaku.selGatsudoY.value = frmKensaku.hidResetGatsudoY.value;	// 予測期間(月度・年)
		document.frmKensaku.selGatsudoM.value = frmKensaku.hidResetGatsudoM.value;	// 予測期間(月度・月)
		document.frmKensaku.selPastRange.value = '3';	// 予測期間(過去ｘヵ月)
		document.frmKensaku.selFromYearY.value = "";	// 予測期間(期間・FROM年)
		document.frmKensaku.selFromMonthY.value = "";	// 予測期間(期間・FROM月)
		document.frmKensaku.selFromDayY.value = "";		// 予測期間(期間・FROM日)
		document.frmKensaku.selToYearY.value = "";		// 予測期間(期間・TO年)
		document.frmKensaku.selToMonthY.value = "";		// 予測期間(期間・TO月)
		document.frmKensaku.selToDayY.value = "";		// 予測期間(期間・TO日)
		document.frmKensaku.rdoIncludeHolidaySale[0].checked = true; // (1:祝日の売上を予測期間に含める / 0:含めない)
	
		// 企業名セレクトボックス(ジーログイン時のみ)
		if ('<%=apintFcKbn%>' == 1) {
			$("#idKigyoSelector option:first-child").attr("selected","selected");
			$("#idKigyoSelector").change();
		}
	
		// 店舗名セレクトボックス(本部ログイン時のみ)
		if ('<%=apintKbn%>' == 1 && '<%=apintFcKbn%>' != 1) {
			$("#idTenpoSelector option:first-child").attr("selected","selected");
		}
	
		// 期間表示切替(初期値は月度=0)
		asjSetItemForEstimateRange(0);

		// 対象期間、予測期間の曜日を設定
		asjSetYoubiForTaiFrom();
		asjSetYoubiForTaiTo();
		asjSetYoubiForYosFrom();
		asjSetYoubiForYosTo();
	}
}

// ==========================================
// 機能概要: 期間(月度/期間)表示切替処理
// ==========================================
function asjSetItemForEstimateRange(vFlg){
	// vFlg : 0 ⇒ 月度
	// vFlg : 1 ⇒ 期間
	
	if(vFlg == 0){
		// 過去ｘヶ月 を表示
		$("#divGatsudoTai").css("display","");
		$("#divKikanTai").css("display","none");
		$("#divGatsudoYos").css("display","");
		$("#divKikanYos").css("display","none");
	}else{
		// 日付の範囲を表示
		$("#divGatsudoTai").css("display","none");
		$("#divKikanTai").css("display","");
		$("#divGatsudoYos").css("display","none");
		$("#divKikanYos").css("display","");
	}
}

// ==========================================
// 機能概要: 検索処理実行
// ==========================================
function asjBtnSearchOnClick()
{
	// 明細が表示されており、かつ予測金額チェックがOKの場合のみ処理を実施
	if($("input[name='hidInputChkFlg']").val() == 0) {
		// 入力チェック
		if (!csjEstimateDateChk()) {
			// チェックエラー
			return false;
		}
	
		// コマンドボタンを非表示にする
		asjAllCommandButtonDispChange(0);

	    // Phase設定・submit処理
		frmKensaku.hidPhase.value = '<%=P_CON_SEARCH%>';
		frmKensaku.submit();
	}
}

// ==========================================
// 機能概要: 入力チェック(予測期間、対象期間)
// ==========================================
function csjEstimateDateChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric2 %>
// 日付比較チェック
<%  Call csFuncDatecompare %>

	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var jRange;

	jRange = $("input[name=rdoEstimateRange]:checked").val();

	if (jRange == 0){
		// (1) 検索条件=月度の場合
		// (1)-1対象期間(年)ブランク・数値チェック
		if(!csFuncIsBlank(frmKensaku.selTaisyo_Year, '対象期間')){ return false; }
		if(!csFuncIsNumeric2(frmKensaku.selTaisyo_Year,4,0)){ return false; }
		
		// 範囲チェック(1900～2999以外はエラー)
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
		
		// (1)-2予測期間(年)ブランク・数値チェック
		if(!csFuncIsBlank(frmKensaku.selGatsudoY, '予測期間')){ return false; }
		if(!csFuncIsNumeric2(frmKensaku.selGatsudoY,4,0)){ return false; }
		
	} else {
		// (2) 検索条件=期間の場合
		// (2)-1 対象期間入力チェック
		// NULLチェック
		if (!csFuncIsBlank(frmKensaku.selFromYearT, '対象期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromMonthT, '対象期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromDayT, '対象期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToYearT, '対象期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToMonthT, '対象期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToDayT, '対象期間To')){ return false; }
		
		// 数値・桁数(4桁)チェック
		if(!csFuncIsNumeric2(frmKensaku.selFromYearT,4,0)){ return false; }
		if(!csFuncIsNumeric2(frmKensaku.selToYearT,4,0)){ return false; }
		
		// 範囲チェック(1900～2999以外はエラー)
		// 対象期間(FROM年)
		if ($("#idFromYearT").val() < J_MIN_YEAR){
			$("#idFromYearT").focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < $("#idFromYearT").val()){
			$("#idFromYearT").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		// 対象期間(TO年)
		if ($("#idToYearT").val() < J_MIN_YEAR){
			$("#idToYearT").focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < $("#idToYearT").val()){
			$("#idToYearT").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		// 日付妥当性チェック
		<% csChkDate "frmKensaku.selFromYearT", "frmKensaku.selFromMonthT", "frmKensaku.selFromDayT" %>
		<% csChkDate "frmKensaku.selToYearT", "frmKensaku.selToMonthT", "frmKensaku.selToDayT" %>

		// From / To 大小比較チェック
		if (!csFuncDatecompare(frmKensaku.selFromYearT, frmKensaku.selFromMonthT, frmKensaku.selFromDayT, 
							   frmKensaku.selToYearT, frmKensaku.selToMonthT, frmKensaku.selToDayT)) {
			frmKensaku.selFromYearT.focus();
			return false;
		}
		
		// 期間チェック(最長1ヶ月)
		if (!asjChkTermRange(frmKensaku.selFromYearT, frmKensaku.selFromMonthT, frmKensaku.selFromDayT, 
							 frmKensaku.selToYearT, frmKensaku.selToMonthT, frmKensaku.selToDayT, 1, "対象期間") ){ 
			return false; 
		}
		
		// (2)-2 予測期間チェック
		// NULLチェック
		if (!csFuncIsBlank(frmKensaku.selFromYearY, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromMonthY, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selFromDayY, '予測期間From')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToYearY, '予測期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToMonthY, '予測期間To')){ return false; }
		if (!csFuncIsBlank(frmKensaku.selToDayY, '予測期間To')){ return false; }
		
		// 数値・桁数(4桁)チェック
		if(!csFuncIsNumeric2(frmKensaku.selFromYearY,4,0)){ return false; }
		if(!csFuncIsNumeric2(frmKensaku.selToYearY,4,0)){ return false; }
		
		// 日付妥当性チェック
		<% csChkDate "frmKensaku.selFromYearY", "frmKensaku.selFromMonthY", "frmKensaku.selFromDayY" %>
		<% csChkDate "frmKensaku.selToYearY", "frmKensaku.selToMonthY", "frmKensaku.selToDayY" %>

		// From / To 大小比較チェック
		if (!csFuncDatecompare(frmKensaku.selFromYearY, frmKensaku.selFromMonthY, frmKensaku.selFromDayY, 
							   frmKensaku.selToYearY, frmKensaku.selToMonthY, frmKensaku.selToDayY)) {
			frmKensaku.selFromYearY.focus();
			return false;
		}
		
		// 期間チェック(最長6ヶ月)
		if (!asjChkTermRange(frmKensaku.selFromYearY, frmKensaku.selFromMonthY, frmKensaku.selFromDayY, 
							 frmKensaku.selToYearY, frmKensaku.selToMonthY, frmKensaku.selToDayY, 6, "予測期間") ){ 
			return false; 
		}
		
	}

    // 企業ｾﾚｸﾄ必須チェック
	var $idKigyoSelector = $("#idKigyoSelector");
	if ($idKigyoSelector.length && !$idKigyoSelector.val()){
	    alert(MSG_ERR001.replace("{0}","企業"));
	    $idKigyoSelector.focus();
	    return false;
	}

    // 店舗ｾﾚｸﾄ必須チェック
	var $idTenpoSelector = $("#idTenpoSelector");
	if ($idTenpoSelector.length && !$idTenpoSelector.val()){
	    alert(MSG_ERR001.replace("{0}","店舗"));
	    $idTenpoSelector.focus();
	    return false;
	}

	return true;
}


// ==========================================
// 機能概要: 入力チェック(範囲チェック)
//   ⇒ 指定期間(vRange)を超えている場合、エラーとする
// ==========================================
function asjChkTermRange(vFromYearObj, vFromMonthObj, vFromDayObj, vToYearObj, vToMonthObj, vToDayObj, vRange, vItemName)
{
	// 範囲チェック(期間の指定範囲がxか月を超えている場合はエラー)
	var xStartDate = new Date(vFromYearObj.value + '/' + vFromMonthObj.value + '/' + vFromDayObj.value);
	var xEndDate = new Date(vToYearObj.value + '/' + vToMonthObj.value + '/' + vToDayObj.value);
	
	xStartDate.setMonth(xStartDate.getMonth() + parseInt(vRange));
	xStartDate.setDate(xStartDate.getDate() - 1);
	
	// チェックエラーの場合、メッセージを表示しフォーカスを当てる
	if ((xStartDate < xEndDate) == true){
		vFromYearObj.focus();
		alert(String(vItemName) + "は" + String(vRange) + "カ月以内を設定してください。");
		return false;
	}
	
	return true;
}

// ==========================================
// 機能概要: 対象期間(FROM)の曜日設定処理
// ==========================================
function asjSetYoubiForTaiFrom()
{
	cfSetCalenderDayName(document.frmKensaku.selFromYearT.value, 
						 document.frmKensaku.selFromMonthT.value, 
						 document.frmKensaku.selFromDayT.value, 
						 'idFromYoubiT');
}

// ==========================================
// 機能概要: 対象期間(TO)の曜日設定処理
// ==========================================
function asjSetYoubiForTaiTo()
{
	cfSetCalenderDayName(document.frmKensaku.selToYearT.value, 
						 document.frmKensaku.selToMonthT.value, 
						 document.frmKensaku.selToDayT.value, 
						 'idToYoubiT');
}

// ==========================================
// 機能概要: 予測期間(FROM)の曜日設定処理
// ==========================================
function asjSetYoubiForYosFrom()
{
	cfSetCalenderDayName(document.frmKensaku.selFromYearY.value, 
						 document.frmKensaku.selFromMonthY.value, 
						 document.frmKensaku.selFromDayY.value, 
						 'idFromYoubiY');
}
							 
// ==========================================
// 機能概要: 予測期間(TO)の曜日設定処理
// ==========================================
function asjSetYoubiForYosTo()
{
	cfSetCalenderDayName(document.frmKensaku.selToYearY.value, 
						 document.frmKensaku.selToMonthY.value, 
						 document.frmKensaku.selToDayY.value, 
						 'idToYoubiY');
}

-->
</script>
<%
End Sub
%>