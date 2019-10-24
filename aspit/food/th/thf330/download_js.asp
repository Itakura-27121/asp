<!-- download_js.asp -->
<%
'************************************************************************
'*  ファイル名　: download_js.asp
'*  機能概要　　: ﾀﾞｳﾝﾛｰﾄﾞ用JavaScript
'*  備考　　　　:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************

Sub asCreateDLJyokenJavascript()
'************************************************************************
'*  関数名　	: Sub asCreateDLJyokenJavascript() 
'*  機能概要	: ﾀﾞｳﾝﾛｰﾄﾞ条件入力用JavaScript
'*  備考　　	:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apstrMessage <> "" Then Exit Sub
%>
<script type="text/javascript">
<!--
<%
	Call csFuncIsBlank          '必須チェック
	Call csFuncChkZenkaku       '全角チェック
	Call csFuncIsNumeric        '数値チェック
	Call csFuncIsNumeric2       '数値チェック
	Call csFuncChkLength        '桁数チェック
	Call csFuncChkSQL           'SQL文チェック(禁則文字チェック)
	Call csFuncChkBracket       '中括弧有無チェック(中括弧"{}"は使用不可)
	Call csFuncNumcompare       '数値大小比較チェック
	Call csFuncToHankaku        '全角文字から半角文字へ変換
	Call csFuncChkDate          '日付の妥当チェック
	Call csFuncDatecompare		'日付の比較
%>

$(function(){
	
    //------------------------------------------------
    // ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ押下時処理
    //------------------------------------------------
	$("#imgDownload").click(function () {
		if (afOnClickDownload() == true){
			document.frmJyoken.submit();
		}
	});    
	
	// ﾛｯﾄ番号
	$("*[name=rdoLotNum]").click(function(){
		if ($(this).val() == 1) {
			$("#idLotNum_To").attr("disabled", "true");
			$("#idLotNum_To").addClass("txtDisabled");
		}else{
			$("#idLotNum_To").removeAttr("disabled");
			$("#idLotNum_To").removeClass("txtDisabled");
		}
	})
	
    // DLﾊﾟﾀｰﾝ変更時処理
    $("*[name=selDLPattern]").change(function(){
		afOnChangeDLPattern($(this).val());
	})
	// DLﾊﾟﾀｰﾝセレクトでのキーダウン時処理
	$("*[name=selDLPattern]").keydown(function(e){
		
		// キー押下後の選択DLﾊﾟﾀｰﾝを取得
		var jDLPatternCD = $("*[name=selDLPattern]").val();
		var selIndex = $("*[name=selDLPattern]")[0].selectedIndex;
		switch (e.keyCode) {
			case 38: // 『↑』押下時
				if (selIndex != 0) {
					jDLPatternCD = $("*[name=selDLPattern] option")[selIndex - 1].value;
				}
				break;
			case 40: // 『↓』押下時
				var optionSize = $("*[name=selDLPattern] option").size();
				if ((selIndex+1) < optionSize) {
					jDLPatternCD = $("*[name=selDLPattern] option")[selIndex + 1].value;
				}
				break;
		}
		
		// キー押下後の企業CDが今と異なる場合、変更イベントを発生させる
		if (jDLPatternCD != $("*[name=selDLPattern]").val()) {
			$("*[name=selDLPattern]").val(jDLPatternCD);
			$("*[name=selDLPattern]").trigger("change");
		}
		
		// 以降の処理はキャンセル
		return false;
	});
	
	// DLﾊﾟﾀｰﾝ名(ﾗﾍﾞﾙ)初期表示処理
	if ($("*[name=selDLPattern]").css("display") == "none") {
		return;
	}else{
		afOnChangeDLPattern($("*[name=selDLPattern]").val());
	}
    
    // 初期表示処理
	afOnLoad();
	
})

// DLﾊﾟﾀｰﾝ変更時処理
function afOnChangeDLPattern(xDLPatternCd) {
	var xName	= $("*[name=hidDlFileName_"	+ xDLPatternCd + "]").val();
	var jKbn	= $("*[name=hidDLpatternKbn_" + xDLPatternCd + "]").val();

	if (xName != "") {
		$("#idDlInitFileName").html("(" + xName + ")");
	} else {
		$("#idDlInitFileName").html("");
	}

	//--- DLﾊﾟﾀｰﾝ区分による画面の制御
	if (frmJyoken.hidReturnFlg.value == 0){
		$("*[name=txtDlFileName]").val(xName);
		$("#chkOutputJyoken_1").val([0]);
		$("#chkOutputJyoken_2").val([0]);
		$("#chkOutputJyoken_3").val([0]);
		$("#chkOutputJyoken_4").val([0]);
	}
	if (jKbn == 0){
	//--- ﾊﾟﾀｰﾝ：食材
		$(".idOutputJokenArea_All").removeAttr("disabled");			//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").attr("disabled","disabled");	//--- 出力条件（下部）

		$(".idOutputJokenArea_All").show();		//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").hide();	//--- 出力条件（下部）
		$("#idKitenbiArea_Start").show();		//--- 基点日From
		$("#idKitenbiArea_End").show();			//--- 基点日To
		$(".idAlertJyokenArea").show();			//--- ｱﾗｰﾄ条件
		$(".idNyushukkobiArea").hide();			//--- 入出庫日
		$("#idNyushukkoKbnArea").hide();		//--- 入出庫区分
		$("#idNyushukkoKbn").hide();			//--- 入出庫区分select
		
		//--- 入出庫日ｾｯﾄ（空白）
		if (frmJyoken.hidReturnFlg.value == 0){
			$("#selNyushukkoYear_From").val(['']);
			$("#selNyushukkoMonth_From").val(['']);
			$("#selNyushukkoDay_From").val(['']);
		}
		
	}else if (jKbn == 1){
	//--- ﾊﾟﾀｰﾝ：賞味期限
		$(".idOutputJokenArea_All").removeAttr("disabled");			//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").attr("disabled","disabled");	//--- 出力条件（下部）

		$(".idOutputJokenArea_All").show();		//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").hide();	//--- 出力条件（下部）
		$("#idKitenbiArea_Start").show();		//--- 基点日From
		$("#idKitenbiArea_End").hide();			//--- 基点日To
		$(".idAlertJyokenArea").show();			//--- ｱﾗｰﾄ条件
		$(".idNyushukkobiArea").show();			//--- 入出庫日
		$("#idNyushukkoKbnArea").hide();		//--- 入出庫区分
		$("#idNyushukkoKbn").hide();			//--- 入出庫区分select
		
		//--- 入出庫日ｾｯﾄ（ｼｽﾃﾑ日付）
		if (frmJyoken.hidReturnFlg.value == 0){
			$("#selNyushukkoYear_From").val([frmJyoken.hidYear.value]);
			$("#selNyushukkoMonth_From").val([frmJyoken.hidMonth.value]);
			$("#selNyushukkoDay_From").val([frmJyoken.hidDay.value]);
		}
		
	}else{
	//--- ﾊﾟﾀｰﾝ：入出庫区分
		$(".idOutputJokenArea_All").attr("disabled","disabled");	//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").removeAttr("disabled");		//--- 出力条件（下部）

		$(".idOutputJokenArea_All").hide();		//--- 出力条件（全項目）
		$(".idOutputJokenArea_Bottom").show();	//--- 出力条件（下部）
		$("#idKitenbiArea_Start").show();		//--- 基点日From
		$("#idKitenbiArea_End").hide();			//--- 基点日To
		$(".idAlertJyokenArea").hide();			//--- ｱﾗｰﾄ条件
		$(".idNyushukkobiArea").show();			//--- 入出庫日
		$("#idNyushukkoKbnArea").show();		//--- 入出庫区分
		$("#idNyushukkoKbn").show();			//--- 入出庫区分select

		//--- 入出庫日ｾｯﾄ（空白）
		if (frmJyoken.hidReturnFlg.value == 0){
			$("#selNyushukkoYear_From").val(['']);
			$("#selNyushukkoMonth_From").val(['']);
			$("#selNyushukkoDay_From").val(['']);
		}
	}
}

// 初期表示時処理
function afOnLoad() {
//	document.frmJyoken.reset();
	$("*[name=rdoLotNum]:checked").trigger("click");
	frmJyoken.hidReturnFlg.value = 0;
}

// リセットボタン押下時処理
function afOnClickResetButton() {
//	document.frmJyoken.reset();
	
	//--- 各画面項目の初期値セット
	if (frmJyoken.hidKigyoKubun.value == <%= CON_SIIRE %>){
		$("#idCK_EigyosyoSelector").val([frmJyoken.hidSelEigyosyoIniVal.value]);
		$("#idCK_KigyoSelector").val([0]);
	}else{
		$("#idCK_ShiiresakiSelector").attr("selectedIndex", 0);
		$("#idCK_EigyosyoSelector").attr("selectedIndex", 0);
		$("#idDaiBunruiSelector").val([0]);
	}
	//---食材
	$("*[name=txtSyokuzaiCd]").val(['']);	
	$("input[name=rdoSyokuzaiCD]").val([2]);
	$("*[name=txtSyokuzaiNm]").val(['']);
	$("input[name=rdoSyokuzaiNm]").val([1]);
	//---食材
	$("*[name=rdoOutputJyoken]").val([1]);
	$("#chkOutputJyoken_1").val([0]);
	$("#chkOutputJyoken_2").val([0]);
	
	//---基点日
	$("#selBase_Year_From").val([frmJyoken.hidYear.value]);
	$("#selBase_Month_From").val([frmJyoken.hidMonth.value]);
	$("#selBase_Day_From").val([frmJyoken.hidDay.value]);
	$("#selBase_Year_To").val(['']);
	$("#selBase_Month_To").val(['']);
	$("#selBase_Day_To").val(['']);

	//---アラート条件選択
	$("input[name=rdoAlertJyoken]").val([1]);
	//---％指定
	$("#selPer_Year").val(['']);
	$("#selPer_Month").val(['']);
	$("#selPer_Day").val(['']);
	$("*[name=txtPercentFrom]").val(['']);
	$("*[name=txtPercentTo]").val(['']);
	//---期間指定
	$("#selKikanY_From").val(['']);
	$("#selKikanM_From").val(['']);
	$("#selKikanD_From").val(['']);
	$("#selKikanY_To").val(['']);
	$("#selKikanM_To").val(['']);
	$("#selKikanD_To").val(['']);

	//---入出庫日
	var DLKbn = $("*[name=hidDLpatternKbn_" + frmJyoken.hidSelDLPatternTop.value + "]").val();
	if (DLKbn == "1"){
		$("#selNyushukkoYear_From").val([frmJyoken.hidYear.value]);
		$("#selNyushukkoMonth_From").val([frmJyoken.hidMonth.value]);
		$("#selNyushukkoDay_From").val([frmJyoken.hidDay.value]);
	}else{
		$("#selNyushukkoYear_From").val(['']);
		$("#selNyushukkoMonth_From").val(['']);
		$("#selNyushukkoDay_From").val(['']);
	}		
	$("#selNyushukkoYear_To").val(['']);
	$("#selNyushukkoMonth_To").val(['']);
	$("#selNyushukkoDay_To").val(['']);
	//--- 賞味期限
	$("*[name=selSyoumikigenYear_From]").val(['']);
	$("#selSyoumikigenMonth_From").val(['']);
	$("#selSyoumikigenDay_From").val(['']);
	$("*[name=selSyoumikigenYear_To]").val(['']);
	$("#selSyoumikigenMonth_To").val(['']);
	$("#selSyoumikigenDay_To").val(['']);
	//--- ﾛｯﾄ番号
	$("*[name=txtLotNum_From]").val(['']);
	$("*[name=txtLotNum_To]").val(['']);
	$("input[name=rdoLotNum]").val([1]);
	//--- 入出庫区分
	$("#idNyushukkoKbn").val([0]);
	//--- DLパターン
	$("#idDLPattern").val([frmJyoken.hidSelDLPatternTop.value]);
	$("*[name=txtDlFileName]").val(['']);
	//--- 圧縮型式
	$("input[name=rdoArchiveType]").val([csGetCookie("rdoArchiveType")]);
	
	$("*[name=rdoLotNum]:checked").trigger("click");
	afOnChangeDLPattern($("*[name=selDLPattern]").val());
}

// ダウンロード押下時処理
function afOnClickDownload() {
	
	var jChkFlg;	
	//--- DLﾊﾟﾀｰﾝ区分取得
	var jKbn　= $("*[name=hidDLpatternKbn_" + $("*[name=selDLPattern]").val() + "]").val();

	// クッキー保存
	csSetCookie("rdoArchiveType", $("*[name=rdoArchiveType]:checked").val());
	

	//--- 入力チェック ---//
	// 食材ｺｰﾄﾞ
	if (!asCheck(frmJyoken.txtSyokuzaiCd,"食材コード",false,true,false,false,true,true,true)){return false};
	// 食材名称
	if (!asCheck(frmJyoken.txtSyokuzaiNm,"食材名称",false,false,false,true,true,false,true)){return false};
	// 基点日
	if (jKbn == 2){
	//---【DLﾊﾟﾀｰﾝ：食材】Fromのみ
		if (!csFuncChkDate(frmJyoken.selBase_Year_From, frmJyoken.selBase_Month_From, frmJyoken.selBase_Day_From)){
			frmJyoken.selBase_Year_From.focus();
			return false;
		}
	}else{
	//---【DLﾊﾟﾀｰﾝ：賞味期限、入出庫区分】From、To
		//--- Fromﾁｪｯｸ
		if (!csFuncChkDate(frmJyoken.selBase_Year_From, frmJyoken.selBase_Month_From, frmJyoken.selBase_Day_From)){
			frmJyoken.selBase_Year_From.focus();
			return false;
		}
		if (frmJyoken.selBase_Year_From.value != "" && frmJyoken.selBase_Year_To.value != ""){
			//--- Toﾁｪｯｸ
			if (!csFuncChkDate(frmJyoken.selBase_Year_To, frmJyoken.selBase_Month_To, frmJyoken.selBase_Day_To)){
				frmJyoken.selBase_Year_To.focus();
				return false;
			}
			//--- 範囲ﾁｪｯｸ
			if (!csFuncDatecompare(frmJyoken.selBase_Year_From, frmJyoken.selBase_Month_From, frmJyoken.selBase_Day_From, frmJyoken.selBase_Year_To, frmJyoken.selBase_Month_To, frmJyoken.selBase_Day_To)){
				frmJyoken.selBase_Year_From.focus();
				return false;
			}
		}
	}
	
	if (jKbn == 0 || jKbn == 1){
	//---【DLﾊﾟﾀｰﾝ：食材、賞味期限】Fromのみ
		// ％指定（数値）
		if (frmJyoken.txtPercentFrom.value!="" || frmJyoken.txtPercentTo.value!=""){
			if (!asCheck(frmJyoken.txtPercentFrom,"％指定（数値）",false,true,false,false,true,true,true)){return false};
			if (!csFuncIsNumeric2(frmJyoken.txtPercentFrom,3,0)){return false};
			<% csMinusChk	"frmJyoken.txtPercentFrom" %>
			if (!asCheck(frmJyoken.txtPercentTo,"％指定（数値）",false,true,false,false,true,true,true)){return false};
			if (!csFuncIsNumeric2(frmJyoken.txtPercentTo,3,0)){return false};
			<% csMinusChk	"frmJyoken.txtPercentTo" %>
			if (!asCheckFromTo(frmJyoken.txtPercentFrom,frmJyoken.txtPercentTo,"％指定（数値）",false,false,false,false,false,false,false)){return false};		
		}
		// ％指定（日付）
		var jDateChkFlg = 0;
		if (frmJyoken.selPer_Year.value!="" || frmJyoken.selPer_Month.value!="" || frmJyoken.selPer_Day.value!=""){
		//--- 年月日でいづれかに入力があった場合、入力チェック
			if (!csFuncChkDate(frmJyoken.selPer_Year, frmJyoken.selPer_Month, frmJyoken.selPer_Day)){
				frmJyoken.selPer_Year.focus();
				return false;
			}
			jDateChkFlg = 1;
		}
		// ％指定の必須ﾁｪｯｸ
		if (jDateChkFlg == 1 && (frmJyoken.txtPercentFrom.value == "" && frmJyoken.txtPercentTo.value == "")){
		//--- 日付（％指定）の入力があった場合、数値（％指定）必須チェック
			alert("％(日付)入力時は％(数値)は入力必須になります。");
			frmJyoken.txtPercentFrom.focus();
			return false;
		}	
		if (jDateChkFlg == 0 && (frmJyoken.txtPercentFrom.value!="" || frmJyoken.txtPercentTo.value!="")){
		//--- 数値（％指定）の入力があった場合、alert("％(日付)必須チェック
			alert("％(数値)入力時は％(日付)は入力必須になります。");
			frmJyoken.txtPercentFrom.focus();
			return false;
		}	
	}

	// 期間指定
	if (jKbn == 0 || jKbn == 1){
	//---【DLﾊﾟﾀｰﾝ：食材、賞味期限】From、To
		//--- Fromﾁｪｯｸ
		if (frmJyoken.selKikanY_From.value!="" || frmJyoken.selKikanM_From.value!="" || frmJyoken.selKikanD_From.value!=""){
		//--- 年月日でいづれかに入力があった場合、入力チェック
			if (!csFuncChkDate(frmJyoken.selKikanY_From, frmJyoken.selKikanM_From, frmJyoken.selKikanD_From)){
				frmJyoken.selKikanY_From.focus();
				return false;
			}
			jChkFlg = 1; //--- 日付From入力あり 
		}
		//--- Toﾁｪｯｸ
		if (frmJyoken.selKikanY_To.value!="" || frmJyoken.selKikanM_To.value!="" || frmJyoken.selKikanD_To.value!=""){
		//--- 年月日でいづれかに入力があった場合、入力チェック
			if (!csFuncChkDate(frmJyoken.selKikanY_To, frmJyoken.selKikanM_To, frmJyoken.selKikanD_To)){
				frmJyoken.selKikanY_To.focus();
				return false;
			}
			//--- 範囲ﾁｪｯｸ
			if (jChkFlg == 1){
				if (!csFuncDatecompare(frmJyoken.selKikanY_From, frmJyoken.selKikanM_From, frmJyoken.selKikanD_From, frmJyoken.selKikanY_To, frmJyoken.selKikanM_To, frmJyoken.selKikanD_To)){
					frmJyoken.selKikanY_From.focus();
					return false;
				}
			}
		}
		jChkFlg = 0; //--- 初期化
	}
	// 入出庫日
	if (jKbn == 1 || jKbn == 2){
	//---【DLﾊﾟﾀｰﾝ：賞味期限、入出庫区分】From、To
		//--- Fromﾁｪｯｸ
		if ($("#selNyushukkoYear_From").val()!="" || $("#selNyushukkoMonth_From").val()!="" || $("#selNyushukkoDay_From").val()!=""){
		//--- 年月日でいづれかに入力があった場合、入力チェック
			if (!csFuncChkDate(frmJyoken.selNyushukkoYear_From, frmJyoken.selNyushukkoMonth_From, frmJyoken.selNyushukkoDay_From)){
				$("#selNyushukkoYear_From").focus();
				return false;
			}
			jChkFlg = 1; //--- 日付From入力あり 
		}else{
			if (jKbn == 1){
				alert("ダウンロードパターンの区分が【賞味期限】の場合、入出庫日のFrom日付は入力必須になります。");
				$("#selNyushukkoYear_From").focus();
				return false;	
			}
		}
		//--- Toﾁｪｯｸ
		if ($("#selNyushukkoYear_To").val()!="" || $("#selNyushukkoMonth_To").val()!="" || $("#selNyushukkoDay_To").val()!=""){
		//--- 年月日でいづれかに入力があった場合、入力チェック
			if (!csFuncChkDate(frmJyoken.selNyushukkoYear_To, frmJyoken.selNyushukkoMonth_To, frmJyoken.selNyushukkoDay_To)){
				$("#selNyushukkoYear_To").focus();
				return false;
			}
			//--- 範囲ﾁｪｯｸ
			if (jChkFlg == 1){
				if (!csFuncDatecompare(frmJyoken.selNyushukkoYear_From, frmJyoken.selNyushukkoMonth_From, frmJyoken.selNyushukkoDay_From, frmJyoken.selNyushukkoYear_To, frmJyoken.selNyushukkoMonth_To, frmJyoken.selNyushukkoDay_To)){
					$("#selNyushukkoYear_From").focus();
					return false;
				}
			}
		}
		jChkFlg = 0; //--- 初期化
	}
	// 賞味期限
	//--- Fromﾁｪｯｸ
	if (!asCheck(frmJyoken.selSyoumikigenYear_From,"賞味期限",false,false,false,false,true,false,true)){return false};
	if (!asCheck(frmJyoken.selSyoumikigenYear_To,"賞味期限",false,false,false,false,true,false,true)){return false};
	if ($("#selSyoumikigenYear_From").val()!="" || $("#selSyoumikigenMonth_From").val()!="" || $("#selSyoumikigenDay_From").val()!=""){
	//--- 年月日でいづれかに入力があった場合、入力チェック
		<% csToHankaku  "frmJyoken.selSyoumikigenYear_From" %>	// (From)全角⇒半角
		<% csIsCode     "frmJyoken.selSyoumikigenYear_From" %>	// (From)数値チェック
		if ($("#selSyoumikigenYear_From").val().length != 4) {
			alert("日付の設定が誤っています");
			$("#selSyoumikigenYear_From").focus();
			return false
		}
//		//--- 年ﾁｪｯｸ
//		if (!csjCheckYear(frmJyoken.selSyoumikigenYear_From)){return false};
		if (!csFuncChkDate(frmJyoken.selSyoumikigenYear_From, frmJyoken.selSyoumikigenMonth_From, frmJyoken.selSyoumikigenDay_From)){
			$("#selSyoumikigenYear_From").focus();
			return false;
		}
		jChkFlg = 1; //--- 日付From入力あり 
	}
	//--- Toﾁｪｯｸ
	if ($("#selSyoumikigenYear_To").val()!="" || $("#selSyoumikigenMonth_To").val()!="" || $("#selSyoumikigenDay_To").val()!=""){
	//--- 年月日でいづれかに入力があった場合、入力チェック
		<% csToHankaku  "frmJyoken.selSyoumikigenYear_To" %>	// (From)全角⇒半角
		<% csIsCode     "frmJyoken.selSyoumikigenYear_To" %>	// (From)数値チェック
		if ($("#selSyoumikigenYear_To").val().length != 4) {
			alert("日付の設定が誤っています");
			$("#selSyoumikigenYear_To").focus();
			return false
		}
//		//--- 年ﾁｪｯｸ
//		if (!csjCheckYear(frmJyoken.selSyoumikigenYear_To)){return false};	
		if (!csFuncChkDate(frmJyoken.selSyoumikigenYear_To, frmJyoken.selSyoumikigenMonth_To, frmJyoken.selSyoumikigenDay_To)){
			$("#selSyoumikigenYear_To").focus();
			return false;
		}
		//--- 範囲ﾁｪｯｸ
		if (jChkFlg == 1){
			if (!csFuncDatecompare(frmJyoken.selSyoumikigenYear_From, frmJyoken.selSyoumikigenMonth_From, frmJyoken.selSyoumikigenDay_From, frmJyoken.selSyoumikigenYear_To, frmJyoken.selSyoumikigenMonth_To, frmJyoken.selSyoumikigenDay_To)){
				$("#selSyoumikigenYear_From").focus();
				return false;
			}
		}
	}
	jChkFlg = 0; //--- 初期化
	// ﾛｯﾄ番号
	if (!asCheckFromTo(frmJyoken.txtLotNum_From,frmJyoken.txtLotNum_To,"ロット番号",false,true,false,false,true,true,true)){return false};
	
	// 『DLファイル名』チェック(ファイル名に使用不可の文字は消す)
	if (!csFuncChkSQL(frmJyoken.txtDlFileName)) {
		return false;
	}
	if (!csFuncChkBracket(frmJyoken.txtDlFileName)) {
		return false;
	}
	if (!cfValidateFileName(frmJyoken.txtDlFileName)) {
		return false;
	}

	if (!asCheck(frmJyoken.txtDlFileName,"DLファイル名",false,false,false,true,true,false,true)){return false};
//	<% csChkSQL     "document.frmJyoken.txtDlFileName" %>
//	<% csChkLength  "document.frmJyoken.txtDlFileName","30" %>
	

	// チェックOK
	return true;	
}

//=================================================
// 入力チェック
//=================================================
function asCheck(textBox,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkBracket) {

    //全角文字から半角文字へ変換
    if (ToHankaku) {
        csFuncToHankaku(textBox)
    }
	//SQL文チェック(禁則文字チェック)
    if (chkSQL) {
	    csFuncChkSQL(textBox)
    }
    // 文字ﾁｪｯｸ（"{}"使用不可）
    if (chkBracket) {
	    csFuncChkBracket(textBox)
    }
    //必須チェック
    if (chkIsBlank) {
        if (!csFuncIsBlank(textBox,Name)){return false};    
    }
	//全角チェック
    if (chkZenkaku) {
	    if (!csFuncChkZenkaku(textBox)){return false};
    }
	//数値チェック
    if (chkIsNumeric) {
	    if (!csFuncIsNumeric(textBox)){return false};
    }
	//桁数チェック
    if (chkLength) {
	    if (!csFuncChkLength(textBox,textBox.maxLength)){return false};
    }
    
    return true;
}

//=================================================
// 入力チェック(FromTo)
//=================================================
function asCheckFromTo(textBoxFrom,textBoxTo,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkBracket) {

	//From
	if (!asCheck(textBoxFrom,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkBracket)){return false};
	
	//To
	if (!asCheck(textBoxTo,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkBracket)){return false};

	// 大小比較チェック
	if (textBoxFrom.value != "" && textBoxTo.value != ""){
	    if (!csFuncNumcompare(textBoxFrom,textBoxTo)) {return false};
	}
	    
    return true;
}

//年テキスト入力のチェック
function csjCheckYear(jYear){
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	
	if (jYear.value < J_MIN_YEAR){
		jYear.focus();
		alert(MSG_ERR012);
		return false;
	}
	if (J_MAX_YEAR < jYear.value){
		jYear.focus();
		alert(MSG_ERR012);
		return false;
	}

	return true;
}

// -->
</script>
<%
End Sub
%>


<%
Sub asCreateDownloadJavascript()
'************************************************************************
'*  関数名		: Sub asCreateDownloadJavascript() 
'*  機能概要	: ﾀﾞｳﾝﾛｰﾄﾞ処理用JavaScript
'*  備考		:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apstrMessage <> "" Then Exit Sub
%>
<script type="text/javascript">
<!--

var agIntervalExec;
var agAjaxFlag = false;

// ダウンロード処理進行のチェック
function cfCheckDownloadProcess() {
	// Ajax処理中の場合処理を行わない
	if (agAjaxFlag == true) {
		return;
	}
	agAjaxFlag = true;
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});

	$("#idStatusMessage").load
		(  "../thf330/download_Ajax.asp"
		 , {  hidSessionId  : <%= agstrDownload_SessionId%>
		    , hidCreateDate : EscapeSJIS('<%= agstrDownload_CreateDate%>')

		    , selCK_ShiireList			: EscapeSJIS('<%= Request("selCK_ShiireList") %>')
		    , selCK_KigyoList			: EscapeSJIS('<%= Request("selCK_KigyoList") %>')
		    , selCK_EigyosyoList		: EscapeSJIS('<%= Request("selCK_EigyosyoList") %>')
		    , selDaiBunruiList			: EscapeSJIS('<%= Request("selDaiBunruiList") %>')
		    , txtSyokuzaiCd				: EscapeSJIS('<%= Request("txtSyokuzaiCd") %>')
		    , rdoSyokuzaiCD				: '<%= Request("rdoSyokuzaiCD") %>'
		    , txtSyokuzaiNm				: EscapeSJIS('<%= Request("txtSyokuzaiNm") %>')
		    , rdoSyokuzaiNm				: '<%= Request("rdoSyokuzaiNm") %>'
		    , rdoOutputJyoken			: '<%= Request("rdoOutputJyoken") %>'
		    , chkOutputJyoken_1			: '<%= Request("chkOutputJyoken_1") %>'
		    , chkOutputJyoken_2			: '<%= Request("chkOutputJyoken_2") %>'
		    , selBase_Year_From			: '<%= Request("selBase_Year_From") %>'
		    , selBase_Month_From		: '<%= Request("selBase_Month_From") %>'
		    , selBase_Day_From			: '<%= Request("selBase_Day_From") %>'
		    , selBase_Year_To			: '<%= Request("selBase_Year_To") %>'
		    , selBase_Month_To			: '<%= Request("selBase_Month_To") %>'
		    , selBase_Day_To			: '<%= Request("selBase_Day_To") %>'
		    , rdoAlertJyoken			: '<%= Request("rdoAlertJyoken") %>'
		    , selPer_Year				: '<%= Request("selPer_Year") %>'
		    , selPer_Month				: '<%= Request("selPer_Month") %>'
		    , selPer_Day				: '<%= Request("selPer_Day") %>'
		    , txtPercentFrom			: '<%= Request("txtPercentFrom") %>'
		    , txtPercentTo				: '<%= Request("txtPercentTo") %>'
		    , selKikanY_From			: '<%= Request("selKikanY_From") %>'
		    , selKikanM_From			: '<%= Request("selKikanM_From") %>'
		    , selKikanD_From			: '<%= Request("selKikanD_From") %>'
		    , selKikanY_To				: '<%= Request("selKikanY_To") %>'
		    , selKikanM_To				: '<%= Request("selKikanM_To") %>'
		    , selKikanD_To				: '<%= Request("selKikanD_To") %>'
		    , selNyushukkoYear_From		: '<%= Request("selNyushukkoYear_From") %>'
		    , selNyushukkoMonth_From	: '<%= Request("selNyushukkoMonth_From") %>'
		    , selNyushukkoDay_From		: '<%= Request("selNyushukkoDay_From") %>'
		    , selNyushukkoYear_To		: '<%= Request("selNyushukkoYear_To") %>'
		    , selNyushukkoMonth_To		: '<%= Request("selNyushukkoMonth_To") %>'
		    , selNyushukkoDay_To		: '<%= Request("selNyushukkoDay_To") %>'
		    , selSyoumikigenYear_From	: '<%= Request("selSyoumikigenYear_From") %>'
		    , selSyoumikigenMonth_From	: '<%= Request("selSyoumikigenMonth_From") %>'
		    , selSyoumikigenDay_From	: '<%= Request("selSyoumikigenDay_From") %>'
		    , selSyoumikigenYear_To		: '<%= Request("selSyoumikigenYear_To") %>'
		    , selSyoumikigenMonth_To	: '<%= Request("selSyoumikigenMonth_To") %>'
		    , selSyoumikigenDay_To		: '<%= Request("selSyoumikigenDay_To") %>'
		    , txtLotNum_From			: EscapeSJIS('<%= Request("txtLotNum_From") %>')
		    , txtLotNum_To				: EscapeSJIS('<%= Request("txtLotNum_To") %>')
		    , rdoLotNum					: '<%= Request("rdoLotNum") %>'
		    , selNyushukkoKbn			: '<%= Request("selNyushukkoKbn") %>'
		    , selDLPattern				: '<%= Request("selDLPattern") %>'
		    , txtDlFileName				: EscapeSJIS('<%= Request("txtDlFileName") %>')

           }
         , function(text, status) {cfCheckDownloadProcess_CallBack(text, status);}
        );
}
// ダウンロード処理進行のチェック(コールバック)
function cfCheckDownloadProcess_CallBack(text, status) {

	if (status == "success") {
		if (text.indexOf("お待ち下さい") == -1) {
			// 処理終了
			agIntervalExec = null;
			$("#idReturn").show();
		} else {
			// 処理中
			agAjaxFlag = false;
		}
	}
}

// 戻るボタン押下
function asjBackToSelect() {
	frmDownLoad.hidReturnFlg.value = 1;
	frmDownLoad.submit();
}

// -->
</script>
<%
End Sub
%>