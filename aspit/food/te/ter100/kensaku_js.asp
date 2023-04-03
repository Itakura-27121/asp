<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索部・コマンド部用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.9.1   自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForSearch() 
'*  機能概要    : 検索部用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.7.11  新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});

var xCalTitle_From;
var xCalTitle_To;

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
		$("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    $("#idTenpoSelector").css("display","");
		    $("#idKigyoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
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
    
    <%'▼検索条件の表示条件ラジオボタン変更時処理 %>
    $("*[name=rdoHyojiJoken]").click(function(){
		switch ($(this).val()) {
			case "0": // 日別
				
				// 「日付指定」
				document.getElementById("lblrdoSearch_0").innerText = "日付指定";
				asSetKijunDateForSearchJugyoin();
				
				//対象期間From表示
				$("#idTargetKikanArea_Getudo").css("display","none");
				$("#idTargetKikanArea_From").css("display","");
				
				//「労働時間着地予測を表示する」非活性
				$("#chkChakuchi").prop("disabled",true);
				
				break;
				
			case "1": // 従業員別
			
				// 「月度指定」
				document.getElementById("lblrdoSearch_0").innerText = "月度指定";
				
				if($("*[name=rdoSearch]:checked").val()==0){
				//対象期間：月度指定
					$("#idTargetKikanArea_Getudo").css("display","");
					$("#idTargetKikanArea_From").css("display","none");
				}else{
				//対象期間：期間指定
					$("#idTargetKikanArea_Getudo").css("display","none");
					$("#idTargetKikanArea_From").css("display","");
				}
				
				//「労働時間着地予測を表示する」非活性
				$("#chkChakuchi").prop("disabled",false);
				break;
		}
    }) 

    <%'▼検索条件の対象期間ラジオボタン変更時処理 %>
    $("*[name=rdoSearch]").click(function(){
		switch ($(this).val()) {
			case "0": // 日付指定（月度指定）
				
				$("#idTargetKikanArea_To").css("display","none");
				$("#idTargetDispKbn").css("display","");
				
				// 対象期間の日付を初期値に戻す
				frmKensaku.selFromYear.value = '<%=aplngDefaultYear%>';
				frmKensaku.selFromMonth.value = '<%=right("00" & aplngDefaultMonth,2)%>';
				frmKensaku.selFromDay.value = '<%=right("00" & aplngDefaultDay,2)%>';
				
				// 曜日取得
				afGetYoubi_F();

				// カレンダ
				xCalTitle_From = "対象期間";
				
				if($("*[name=rdoHyojiJoken]:checked").val()==0){
				//表示条件：日別
					$("#idTargetKikanArea_Getudo").css("display","none");
					$("#idTargetKikanArea_From").css("display","");
				}else{
				//表示条件：従業員別
					$("#idTargetKikanArea_Getudo").css("display","");
					$("#idTargetKikanArea_From").css("display","none");
				}
				
				break;
				
			case "1": // 期間指定
			
				$("#idTargetKikanArea_To").css("display","");
				$("#idTargetDispKbn").css("display","none");
				
				// 対象期間の日付を初期値に戻す
				frmKensaku.selFromYear.value = '<%=aplngDefaultYear%>';
				frmKensaku.selFromMonth.value = '<%=right("00" & aplngDefaultMonth,2)%>';
				frmKensaku.selFromDay.value = '<%=right("00" & aplngDefaultDay,2)%>';

				frmKensaku.selToYear.value = '<%=aplngDefToYear%>';
				frmKensaku.selToMonth.value = '<%=right("00" & aplngDefToMonth,2)%>';
				frmKensaku.selToDay.value = '<%=right("00" & aplngDefToDay,2)%>';

				// 曜日取得
				afGetYoubi_F();
				afGetYoubi_T();

				// カレンダ
				xCalTitle_From = "対象期間FROM";
				xCalTitle_To = "対象期間TO";
				
				//対象期間From表示
				$("#idTargetKikanArea_Getudo").css("display","none");
				$("#idTargetKikanArea_From").css("display","");
				
				break;
		}
    }) 
    
    //遷移情報
    if($("#hidKensakuPageMove").val() == 2){
		
		// PDF出力設定(Cookie値より取得)
		frmKensaku.hidPage.value = csGetCookie('hidPage');
		frmKensaku.hidDate.value = csGetCookie('hidDate');
		frmKensaku.hidTime.value = csGetCookie('hidTime');
		
		//クッキー呼び出し
		asjCookieLoad();

		//検索条件部にセット
		$("#txtEmployeeKensaku").val(<% = apstrJyugyoinCD%>);			    //従業員CD
		$("#rdoEmployee_<%= apintJyugyoinKbn%>").attr("checked","checked"); //従業員区分
		$("#rdoOuenDisp_<%= apintOuenmotoKbn%>").attr("checked","checked"); //応援元表示区分
		$("#rdoBudRet_<%= apintYojituKbn%>").attr("checked","checked");     //予実検索
		asjYojituChange(<%= apintYojituKbn%>);                              //予実検索項目ラジオボタン押下時処理

		// 検索条件のｸｯｷｰ保存
		asjSetCookie();

		// 表示制御 - ボタン、検索条件エリアを非表示に
		asjAllCommandButtonDispChange(0);
		
		// 処理開始
		setTimeout('asjExecute(1, 1, 1);',200);
	//	
	}

})


// ==========================================
// 機能概要: カレンダクリック(From)
// ==========================================
function afCalOnClick_From(vFromYear, vToYear)
{
	csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', xCalTitle_From, '', afGetYoubi_F, vFromYear, vToYear, 200, 100);
}

// ==========================================
// 機能概要: カレンダクリック(To)
// ==========================================
function afCalOnClick_To(vFromYear, vToYear)
{
	csSetCalender('idToYear', 'idToMonth', 'idToDay', xCalTitle_To, '', afGetYoubi_T, vFromYear, vToYear, 200, 100);
}

// ==========================================
// 機能概要: 曜日名表示
// ==========================================
function afGetYoubi_F()
{
	cfSetWeekdayName_jQueryObj($("#idFromYear"),$("#idFromMonth"),$("#idFromDay"),$("#idFromYoubi"));
	asSetKijunDateForSearchJugyoin();
	return true;
}

function afGetYoubi_T()
{
	cfSetWeekdayName_jQueryObj($("#idToYear"),$("#idToMonth"),$("#idToDay"),$("#idToYoubi"));
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asSetKijunDateForSearchJugyoin
'*  機能概要    : 従業員検索用の基準日の設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function asSetKijunDateForSearchJugyoin() {
    if ($("#divKensakuFrame input[name=rdoHyojiJoken]:checked").val() == "1" && $("#divKensakuFrame input[name=rdoSearch]:checked").val() == "0") {
        $("#idKijunDate").val("");
    } else {
        $("#idKijunDate").val($("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val());
    }
}

<%
'************************************************************************
'*  関数名　　: function asjOnLoad() 
'*  機能概要　: 画面表示初期処理
'*  引数　　　: vErrCd：エラーコード
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function asjOnLoad(vErrCd){
	
	// 初期画面生成エラー時、ボタン・検索条件部非表示
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
		asjAllCommandButtonDispChange(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
		return;
	}
	
    if($("#hidKensakuPageMove").val() != 2){
	    // Cookie読込
	    asjCookieLoad();
    	
	    // 予実検索切り換え処理(全て)
	    asjYojituChange(0);
	}

	// 店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}
}

// ==========================================
// 機能概要: 予実検索切り換え処理
// ==========================================
function asjYojituChange(vFlg){

	switch (vFlg){
	// 全て
	case 0:
	// 差異有り
	case 3:
	  // 予実検索(分検索)入力不可
	  document.getElementById("idWorkTimeDiff").className = "txtDisabled";
	  frmKensaku.txtWorkTimeDiff.disabled = true;
	  // 予実検索(出退勤時間差異対象)入力不可 
	  frmKensaku.chkWorkOn.disabled = true;
	  frmKensaku.chkWorkOut.disabled = true;
	  // 予実検索(合計勤務時間差異対象)入力不可 
	  frmKensaku.chkJitudoTimeChoka.disabled = true;
	  frmKensaku.chkJitudoTimeHusoku.disabled = true;
	  break;
	
	// 合計勤務時間差異
	case 1:
	  // 予実検索(分検索)入力可
	  document.getElementById("idWorkTimeDiff").className = "";
	  frmKensaku.txtWorkTimeDiff.disabled = false;
	  // 予実検索(出退勤時間差異対象)入力不可 
	  frmKensaku.chkWorkOn.disabled = true;
	  frmKensaku.chkWorkOut.disabled = true;
	  // 予実検索(合計勤務時間差異対象)入力可 
	  frmKensaku.chkJitudoTimeChoka.disabled = false;
	  frmKensaku.chkJitudoTimeHusoku.disabled = false;
	  break;
	
	// 出退勤時間差異
	case 2:
	  // 予実検索(分検索)入力可
	  document.getElementById("idWorkTimeDiff").className = "";
	  frmKensaku.txtWorkTimeDiff.disabled = false;
	  // 予実検索(出退勤時間差異対象)入力可 
	  frmKensaku.chkWorkOn.disabled = false;
	  frmKensaku.chkWorkOut.disabled = false;
	  // 予実検索(合計勤務時間差異対象)入力不可 
	  frmKensaku.chkJitudoTimeChoka.disabled = true;
	  frmKensaku.chkJitudoTimeHusoku.disabled = true;
	  break;
	  
	}

}



// ==========================================
// 機能概要: 従業員名切替処理
// ==========================================
function asjEmployeeChange(){
	//従業員名削除
	$("#idEmployeeNm").text("");
}

<%
'************************************************************************
'*  関数名　　: function asjCookieLoad() 
'*  機能概要　: ｸｯｷｰの読み込み
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function asjCookieLoad() {
	var xValue;
	
	if($("#hidKensakuPageMove").val() == 2){
	//(期間)シフト入力から遷移
		xValue = <%=apintHyojiJyoken %>;
		
		//表示条件
		$("input[name=rdoHyojiJoken]").val([xValue]);
		frmKensaku.rdoHyojiJoken[xValue].click();
	}else{
		//表示条件
		xValue = csGetCookie("HyojiJoken");
		if (xValue == "") {
			xValue = "0";
		}
		$("input[name=rdoHyojiJoken]").val([xValue]);
		frmKensaku.rdoHyojiJoken[xValue].click();
	}
	
	// 対象期間
	xValue = csGetCookie("KensakuJoken");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoSearch]").val([xValue]);
	frmKensaku.rdoSearch[xValue].click();
	
	//労働時間着地予測を表示する
	xValue = csGetCookie("Chakuchi");
	if (xValue == "1"){
		frmKensaku.chkChakuchi.checked = true;
	}else{
		frmKensaku.chkChakuchi.checked = false;
	}

	//予実の乖離時間を表示する
	xValue = csGetCookie("KairiTime");
	if (xValue == "1"){
		frmKensaku.chkKairiTime.checked = true;
	}else{
		frmKensaku.chkKairiTime.checked = false;
	}
	
	// 予実検索(分指定)
	xValue = csGetCookie("YojituHun");

	// 半角スペースを削除
	frmKensaku.txtWorkTimeDiff.value = xValue.replace(/^\s+|\s+$/g, "");

	// 予実検索(出退勤時間差異)
	xValue = csGetCookie("SaiOn");
	if (xValue == "0"){
		frmKensaku.chkWorkOn.checked = false;
	}else{
		frmKensaku.chkWorkOn.checked = true;
	}

	xValue = csGetCookie("SaiOut");
	if (xValue == "0"){
		frmKensaku.chkWorkOut.checked = false;
	}else{
		frmKensaku.chkWorkOut.checked = true;
	}

	// 予実検索(合計勤務時間差異)
	xValue = csGetCookie("JitudoTimeChoka");
	if (xValue == "1"){
		frmKensaku.chkJitudoTimeChoka.checked = true;
	}else{
		frmKensaku.chkJitudoTimeChoka.checked = false;
	}

	xValue = csGetCookie("JitudoTimeHusoku");
	if (xValue == "1"){
		frmKensaku.chkJitudoTimeHusoku.checked = true;
	}else{
		frmKensaku.chkJitudoTimeHusoku.checked = false;
	}
}

// ==========================================
// 機能概要: ｸｯｷｰに保存
// ==========================================
function asjSetCookie() {
	var xValue;
	
	//表示条件
	csSetCookie("HyojiJoken",$("input[name=rdoHyojiJoken]:checked").val());
	
	//労働時間着地予測を表示する
	if (frmKensaku.chkChakuchi.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("Chakuchi",xValue);
	
	//予実の乖離時間を表示する
	if (frmKensaku.chkKairiTime.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("KairiTime",xValue);
	
	// 対象期間
	csSetCookie("KensakuJoken",$("input[name=rdoSearch]:checked").val());

	// 予実検索(分指定)
	xValue = $("input[name=txtWorkTimeDiff]").val();
	if (xValue == ""){
		// 正常にGetCookieで取得できるため、半角スペースを付与
		csSetCookie("YojituHun"," ");
	} else {
		csSetCookie("YojituHun",$("input[name=txtWorkTimeDiff]").val());
	}

	// 予実検索(出退勤時間差異)
	if (frmKensaku.chkWorkOn.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("SaiOn",xValue);
	if (frmKensaku.chkWorkOut.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("SaiOut",xValue);
	
	// 予実検索(合計勤務時間差異)
	if (frmKensaku.chkJitudoTimeChoka.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("JitudoTimeChoka",xValue);
	if (frmKensaku.chkJitudoTimeHusoku.checked == false){
		xValue = "0";
	} else{
		xValue = "1";
	}
	csSetCookie("JitudoTimeHusoku",xValue);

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
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(vFlg){
	if (vFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(vFlg){
	if (vFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}


<%
'************************************************************************
'*  関数名　　: function asjPrepareExecute() 
'*  機能概要　: ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下
'*  引数　　　: vBtnMode：1：検索実行 2：プレビュー
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
 function asjPrepareExecute(vBtnMode){

	// 入力チェックを実施 
	if (!asjInputChk()){
		return false;
	}

	// 検索条件用隠し項目設定
	asjSethidItemsForSearch();
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);

    $("#hidKensakuPageMove").val(0);
    	
	// 処理開始
	// 店舗CDを検索条件に含めるか否か
	if(vBtnMode == 1){
		// 検索実行時、店舗CDを条件に含める
		asjExecute(vBtnMode, 1, 1);
	} else {
		// プレビュー押下時、店舗CDを条件に含めない
		asjExecute(vBtnMode, 1, 0);
	}

 }
 
// ==========================================
// 機能概要: 入力チェック
// ==========================================
function asjInputChk(){

	/*---------------------- */
	/* 年月日                */
	/*---------------------- */
	if (!asjDateChk()) {
		return false;
	}

	/*---------------------- */
	/* 店舗名                */
	/*---------------------- */
	if (!asjTenpoSelChk()) {
		return false;
	}
	
	/*---------------------- */
	/* 従業員                */
	/*---------------------- */
	//コードチェック(数字のみ許可)
	if (!cfValidateIsCode_ById("txtEmployeeKensaku",0)) {
		$("#txtEmployeeKensaku").focus();
		return false;
	}
	
	//桁数チェック(8桁)
	if (!cfValidateHankakuLength_ById("txtEmployeeKensaku", 8)) {
		$("#txtEmployeeKensaku").focus();
		return false;
	}
	
	/*----------------------*/
	/* 予実検索(分指定)     */
	/*----------------------*/
	//全角から半角へ変更
	cfConvertToHankaku_ById("idWorkTimeDiff");
	
	//数値、正数、整数チェック
	if (!cfValidateIsCode_ById("idWorkTimeDiff")) {
		return false;
	}
	
	/*----------------------*/
	/* 予実検索(差異対象)   */
	/*----------------------*/
	if ($("input[name=rdoBudRet]:checked").val() == 2){
		if (frmKensaku.chkWorkOn.checked == false){
			if (frmKensaku.chkWorkOut.checked == false){
				alert("出勤または退勤にチェックしてください");
				return false;		
			}
		}
	}
	
	
	return true;

}

// ==========================================
// 機能概要: 日付チェック
// ==========================================
function asjDateChk(){
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var xValue;

	/*----------------------- */
	/* 対象期間(FROM)         */
	/*----------------------- */
	//年の入力チェック
	if ($("input[name=rdoSearch]:checked").val() == "1") {
		//範囲指定を選択している場合
		xValue = '対象期間From';
	} else {
		xValue = '対象期間';
	}
	
	if ($("input[name=rdoHyojiJoken]:checked").val() == "1" && $("input[name=rdoSearch]:checked").val() == "0") {
		//【従業員別】月度指定を選択している場合
		if (!cfValidateIsBlank_ById("idGetudoYear", xValue)){ return false; }
		
		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idGetudoYear");
		
		//数値、正数、整数チェック
		if (!cfValidateIsCode_ById("idGetudoYear")) {
			return false;
		}
		
		//最小年のチェック
		if ($("#idGetudoYear").val() < J_MIN_YEAR) {
			$("#idGetudoYear").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		//最大年のチェック
		if (J_MAX_YEAR < $("#idGetudoYear").val()){
			$("#idGetudoYear").focus();
			alert(MSG_ERR012);
			return false;
		}
	} else {
		if (!cfValidateIsBlank_ById("idFromYear", xValue)){ return false; }

		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idFromYear");
		
		//最小年のチェック
		if ($("#idFromYear").val() < J_MIN_YEAR) {
			$("#idFromYear").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		//最大年のチェック
		if (J_MAX_YEAR < $("#idFromYear").val()){
			$("#idFromYear").focus();
			alert(MSG_ERR012);
			return false;
		}

		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}
	}
	
	/*---------------------- */
	/* 対象期間(TO)          */
	/*---------------------- */
	//範囲指定を選択している場合のみTOのチェック
	if ($("input[name=rdoSearch]:checked").val() == "1") {
	
		//年の入力チェック(ブランク)
		if (!cfValidateIsBlank_ById("idToYear", '対象期間To')){ return false; }

		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idToYear");
			
		//最小年のチェック
		if ($("#idToYear").val() < J_MIN_YEAR) {
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}
	
		//最大年のチェック
		if (J_MAX_YEAR < $("#idToYear").val()){
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}		
			
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idToYear","idToMonth","idToDay")) {return false;}
			
		//大小チェック
		if (!cfValidateDateCompare_ById("idFromYear","idFromMonth","idFromDay","idToYear","idToMonth","idToDay")) {
			return false;
		}	
		
		if($("input[name=rdoHyojiJoken]:checked").val() == "1"){
			jFrom = new Date(parseInt($("#idFromYear").val()), $("#idFromMonth").val(), $("#idFromDay").val());
			jTo = new Date(parseInt($("#idToYear").val()), $("#idToMonth").val()-1, $("#idToDay").val());
			if (jFrom <= jTo){
			    alert(MSG_ERR019);
			    $("#idFromYear").focus();
				return false;
			}
		}
	
	}

	return true;
}

// ==========================================
// 機能概要: 店舗未選択チェック
// ==========================================
function asjTenpoSelChk()
{
	var jstrSelTenpo;
	var jArray;
	var jDateFr;
	var jDateTo;
	
	//マルチボックスからの値取得
	jstrSelTenpo = asjGetMultipleValue(frmKensaku.selTenpo);
	
	if (jstrSelTenpo==''){
		alert(cfReplaceMessage(MSG_ERR001,"店舗"));
		return false;	
	}
	
	if($("input[name=rdoHyojiJoken]:checked").val() == "0"){
	//日別検索
		//範囲指定(FROM<>TO)を選択している場合、店舗は一つしか選択できない

		jDateFr = frmKensaku.selFromYear.value + frmKensaku.selFromMonth.value + frmKensaku.selFromDay.value;
		jDateTo = frmKensaku.selToYear.value  + frmKensaku.selToMonth.value +  frmKensaku.selToDay.value;
		
		if (jDateFr != jDateTo) {
			jArray = jstrSelTenpo.split(",");

			for (var jIdx=0; jIdx < jArray.length; jIdx++){
				if ($("input[name=rdoSearch]:checked").val() == "1") {
					//選択なしの場合はNG
					if (jArray[jIdx] == "0") {
						alert("期間指定の場合、複数の店舗データを出力する事は出来ません");
						return false;
					}
				}
			}

			//複数選択されている場合はNG
			if ($("input[name=rdoSearch]:checked").val() == "1") {
				if (jArray.length > 1) {
					alert("期間指定の場合、複数の店舗データを出力する事は出来ません");
					return false;
				}
			}

		}
	}else{
	//従業員別
		//範囲指定(FROM<>TO)を選択している場合、店舗は一つしか選択できない

		jArray = jstrSelTenpo.split(",");
		for (var jIdx=0; jIdx < jArray.length; jIdx++){
			//選択なしの場合はNG
			if (jArray[jIdx] == "0") {
				alert("従業員別の場合、複数の店舗データを出力する事は出来ません");
				return false;
			}
		}

		//複数選択されている場合はNG
		if (jArray.length > 1) {
			alert("従業員別の場合、複数の店舗データを出力する事は出来ません");
			return false;
		}

	}
	return true;
}
 
 
// ==========================================
// 機能概要: マルチボックスからの値取得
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
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);   // 選択店舗
	 	
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
		
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}



<%
'************************************************************************
'*	JS関数名    : asjExecute
'*	機能概要    : 明細表示処理実行
'*	引数        : vBtnMode     : 1 ････ 検索実行(明細表示)
'*              :              : 2 ････ PDFプレビュー
'*              : vWkCreateFlg : 0 ････ Wkを作成しない
'*              :              : 1 ････ Wkを作成する 
'*              : vAddTenpo    : 0 ････ 検索条件に店舗CDを含めない
'*              :              : 1 ････ 検索条件に店舗CDを含める
'*	備考        : 無し
'*  更新履歴    : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 新規作成 by 吉村
'*              : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'*            　: Rev15.9.7 【№15_035】店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
%>
function asjExecute(vBtnMode, vWkCreateFlg, vAddTenpo){
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jTenpoCd = '';			// 検索対象店舗CD
	var jTaisyobi = '';			// 検索対象対象日
	var jTaisyoEmployee = '';	// 検索対象従業員
	var jLinkEmployeeCD = '';   //リンク押下従業員
	var jBushoCd = '';			// 検索対象部署CD
	var jHyojiJoken = '';       // 表示条件
	var jChakuchi = '';			// 表示条件・労働時間着地予測を表示する
	var jKairiTime = '';		// 表示女権・予実の乖離時間を表示する
	
	var jDateFrom = '';			// 年月日From
	var jDateTo = '';			// 年月日To
	var jDateGatudo = '';		// 月度

	var jJitudoTimeChoka  = '';	// 予実検索(合計勤務時間差異)・実働時間超過データ
	var jJitudoTimeHusoku = '';	// 予実検索(合計勤務時間差異)・実働時間不足データ
	var jSaiOn = '';			// 予実検索(出退勤時間差異)・出勤
	var jSaiOut = '';			// 予実検索(出退勤時間差異)・退勤

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jOuenDisp = '';			// 応援元表示区分
	
	var jSeniSaki = '';			//遷移先(Ajaxファイル名)

	if (vWkCreateFlg == "0"){
	//PDF出力 AND WKを作成しない
		if($("input[name=hidTER10]").val() == "2"){
			jHyojiJoken = 0;  //日別
		}else{
			jHyojiJoken = 1;  //従業員別
		}
	}else{
		jHyojiJoken = $("input[name=rdoHyojiJoken]:checked").val()
		if(jHyojiJoken =="0"){
			$("input[name=hidTER10]").val("2");
		}else{
			$("input[name=hidTER10]").val("3");
		}
	}
	jSeniSaki = "../ter100/crw.asp";
	
	<%'店舗Index（CD）セット%>
	if (frmKensaku.hidTenpoKbn.value == "1"){
		if($("#hidKensakuPageMove").val() == 2){
		//ｼﾌﾄ入力・期間ｼﾌﾄ入力遷移時
			frmKensaku.hidSelTenpo.value = '<% =aplngDefaultTenpoCd %>';  // 遷移元店舗
			$("#hidYjtFcKigyo").val('<% = aplngYjtFcKigyo%>');
			jTaisyoEmployee = '<% = apstrTaisyoSyainCD%>';        //(明細ﾍｯﾀﾞｰ)従業員CD
			$("#hidYjtTenpoList").val('<% = aplngDefaultTenpoCd %>');
	 		$("#hidYjtSelectDate").val('<% = apstrTaisyoDate%>');
	 		jTaisyobi = $("#hidYjtSelectDate").val();
		}else{
		//検索実行時
	 		frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);
	 		jBushoCd = frmKensaku.selBushoList.value;
	 		$("#hidYjtTenpoList").val($("#idTenpoSelector").val().join());
	 		$("#hidYjtBusyo").val($("#idBushoSelector option:selected").val());
	 	}
	}else{
		// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ・店舗別店舗明細★
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
		if($("#hidKensakuPageMove").val() == 2){
		//ｼﾌﾄ入力・期間ｼﾌﾄ入力遷移時
			$("#hidYjtFcKigyo").val('<% = aplngYjtFcKigyo%>');
			jTaisyoEmployee = '<% = apstrTaisyoSyainCD%>';        //(明細ﾍｯﾀﾞｰ)従業員CD
			$("#hidYjtTenpoList").val('<% = aplngDefaultTenpoCd %>');
	 		$("#hidYjtSelectDate").val('<% = apstrTaisyoDate%>');
	 		jTaisyobi = $("#hidYjtSelectDate").val();
		}
 		jBushoCd = frmKensaku.selBushoList.value;
 		$("#hidYjtTenpoList").val('<% = aplngDefaultTenpoCd %>');
 		$("#hidYjtBusyo").val($("#idBushoSelector option:selected").val());
 		
	}
	jMeisaiTenpo = frmKensaku.hidSelTenpo.value;

	jOuenDisp = $("input[name=rdoOuenDisp]:checked").val();

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(vWkCreateFlg == 0){
		jTenpoCd = frmMeisai.hidselMeisaiTenpo.value;
		jTaisyobi = frmMeisai.hidselMeisaiDate.value;
		jTaisyoEmployee = frmMeisai.hidselMeisaiEmployee.value;
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jOuenDisp = frmMeisai.hidOoenDisp.value;
	//	$("#hidYjtSyainCd").val(jTaisyoEmployee) //今表示している従業員CDセット
	}else{
	//WK作成時
		//戻るボタン
		$("#hidYjReturnBtnFlg").val(0);
	}
	
	// 表示検索(着地予測・乖離時間表示制御)取得
	jChakuchi = csGetCookie("Chakuchi");
	jKairiTime = csGetCookie("KairiTime");

	// 日付の設定
	jDateFrom = frmKensaku.selFromYear.value + '/' + 
			    frmKensaku.selFromMonth.value + '/' + 
			    frmKensaku.selFromDay.value;
	jDateTo   = frmKensaku.selToYear.value + '/' + 
			    frmKensaku.selToMonth.value + '/' + 
			    frmKensaku.selToDay.value;
	jDateGatudo = frmKensaku.selGetudoYear.value + '/' + 
			      frmKensaku.selGetudoMonth.value;
	
	// 予実検索(合計勤務時間差異)取得
	jJitudoTimeChoka = csGetCookie("JitudoTimeChoka");
	jJitudoTimeHusoku = csGetCookie("JitudoTimeHusoku");
	
	// 予実検索(出退勤時間差異)取得
	jSaiOn = csGetCookie("SaiOn");
	jSaiOut = csGetCookie("SaiOut");
	
	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(vBtnMode != 2 || vWkCreateFlg != 0){
		//ｼﾌﾄ入力・期間ｼﾌﾄ入力リンク表示
		$("#hidYjShihutoLink").val(0);
	
		$("#divMeisai").html('');
		
		//検索条件部項目
		$("#hidYjtLogonKigyo").val();
		if($("#hidKensakuPageMove").val() != 2){
		<%'(期間)シフト入力からの遷移時以外%>
			<%If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then%>
				$("#hidYjtFcKigyo").val(<% = CLng(Trim(CStr(Session("Wk_ComCd"))))%>);
			<%Else%>
				$("#hidYjtFcKigyo").val(frmKensaku.selKigyoList.value);
			<%End If%>
		}else{
		<%'(期間)シフト入力からの遷移時%>
			jTenpoCd = '<% = apstrTaisyoTenpoCD%>';                 //店舗CD
			$("#hidYjtFcKigyo").val(<%=aplngDefaultKigyoCd%>);      //企業CD
			jBushoCd = '<% = aplngDefaultBusyoCd%>';                //遷移元部署CD
			$("#hidYjtBusyo").val(jBushoCd);                        //     〃
			//$("#hidSenimotoInfo").val("0")
		}
		$("#hidYjtEmployee").val($("input[name=rdoEmployee]:checked").val());
		$("#hidYjtJyugyoinCd").val($("#txtEmployeeKensaku").val());
		$("#hidYjtOuenDisp").val($("input[name=rdoOuenDisp]:checked").val());
		$("#hidYjtBudRet").val($("input[name=rdoBudRet]:checked").val());
		$("#hidYjtGatudo").val(jDateGatudo);
		$("#hidLinktGatudo").val(jDateGatudo);
		$("#hidYjtTaishoKikan").val($("input[name=rdoSearch]:checked").val());
		$("#hidYjtDateFrom").val(jDateFrom);
		$("#hidYjtDateTo").val(jDateTo);
		$("#hidLinkDateFrom").val(jDateFrom);
		$("#hidLinkDateTo").val(jDateTo);
	}
	
	$("#divMeisaiForPDF").html('');

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
        
	jLoad = "#divMeisai";
	
	if(vBtnMode == 2 && vWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	
	//検索条件非表示
    $("#divKensaku").hide();
	
	
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");

	var xDataMap = {
		 hyojiJoken 	: jHyojiJoken  //表示条件
		,chakuchi		: jChakuchi
		,kairiTime		: jKairiTime
		,taisyoKikan	: $("input[name=rdoSearch]:checked").val()
		,selFromDate	: jDateFrom
		,selToDate		: jDateTo
		,selGetudoDate	: jDateGatudo
		,selKigyoList	: $("#hidYjtFcKigyo").val()
		,selTenpoList	: jMeisaiTenpo
		,selBusyoList	: jBushoCd
		,employee		: $("input[name=rdoEmployee]:checked").val()
		,ouenDisp		: jOuenDisp
		,budRet			: $("input[name=rdoBudRet]:checked").val()
		,jitudoTimeChoka: jJitudoTimeChoka
		,jitudoTimeHusoku: jJitudoTimeHusoku
		,saiOn			: jSaiOn
		,saiOut			: jSaiOut
		,workTimeDiff	: $("input[name=txtWorkTimeDiff]").val()
		,tenpoKbn		: frmKensaku.hidTenpoKbn.value
		,kitenbi		: frmKensaku.hidKitenbi.value 
		,wkCreateFlg	: vWkCreateFlg
		,wkCreateDate	: jWkCreateDate
		,dispMode		: vBtnMode
		,addJyokenTenpo	: vAddTenpo
		,searchTenpoCd	: jTenpoCd
		,searchTaisyobi	: jTaisyobi
		,searchTaisyoEmployee : jTaisyoEmployee
		,hidPage		: csGetCookie('hidPage')
		,hidDate		: csGetCookie('hidDate')
		,hidTime		: csGetCookie('hidTime')
		,txtEmployeeCD	: $("#hidYjtJyugyoinCd").val()
		,KensakuFlg		: 1
		,ShihutoLinkFlg :$("#hidYjShihutoLink").val()
		,ReturnbtnFlg   :$("#hidYjReturnBtnFlg").val()
		,linkEmployeeCD :jLinkEmployeeCD
		,KensakuDateFrom:$("#hidYjtDateFrom").val()
		,KensakuDateTo  :$("#hidYjtDateTo").val()
		,YjtTenpoList   :$("#hidYjtTenpoList").val()
	}
	asDebugShowMap(xDataMap, "asjExecute")
	$(jLoad).load
		(  jSeniSaki
		  , xDataMap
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
			if($("#hidstrSyainNm").val() != "" ){
				$("#idEmployeeNm").text($("#hidstrSyainNm").val())
			}
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
			<%If apblnConst_DebugMode Then%>
			// エラー内容をHTML表示
			$("#divMeisai").html(text);
			$("#divMeisai").show();
			<%End If%>
		}
	}

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjAllCommandButtonDispChange(1);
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
	jHtml = jHtml + '			<span style="color:red;"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(vFlg)
{
	asjSetImgKensakuDisplay(vFlg);	// 検索実行ボタン
	asjSetImgPrevDisplay(vFlg);		// プレビューボタン
	asjSetImgPdfSetDisplay(vFlg);	// 帳票設定ボタン
}


// ==========================================
// 機能概要: リセットボタン押下時
// ==========================================
function asjClearSubWin() {

	// 検索条件をクリア
	frmKensaku.reset();
	afGetYoubi_F();
	afGetYoubi_T();

	// 予実検索切り換え処理(全て)
	asjYojituChange(0);
	
	asjCookieLoad();
	
	//従業員ﾗﾍﾞﾙ削除
	asjEmployeeChange();

}

function csGetCookie_test(key){
         tmp=document.cookie+";";
         alert('GetCookieのtmpは' + tmp);
         tmp1=tmp.indexOf(key,0);
         alert('GetCookieのtmp1は' + tmp1);
         if(tmp1 != -1){
            tmp = tmp.substring(tmp1,tmp.length);
			alert('GetCookieのif文の中のtmpは' + tmp);
            start=tmp.indexOf("=",0) + 1;
			alert('GetCookieのif文の中のstartは' + start);
            end  =tmp.indexOf(";",start);
			alert('GetCookieのif文の中のendは' + end);
            alert('GetCookieのreturnは' + unescape(tmp.substring(start,end)));
            return(unescape(tmp.substring(start,end)));
          }
          return("");
}

function csSetCookie_test(key,val){
         tmp = key+"="+escape(val)+ ";";
         alert('SetCookieのtmpは' + tmp);
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         alert('SetCookieのtmpその２は' + tmp);
         document.cookie=tmp;
}
<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.29 出勤時間＆休憩開始時間一致時バグの対応 新規作成 by 吉村
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
<% If apblnConst_DebugMode Then %>
	try{
		var xKey;
		var xMsg = cfNullToDefault(vTitle, "") +  "\n{\n  ";
		var xFlg = true;
		for (xKey in vMap) {
			if (xFlg) {
				xMsg += xKey + " : " + vMap[xKey]
				xFlg = false;
			} else {
				xMsg += "\n, " + xKey + " : " + vMap[xKey]
			}
		}
		xMsg += "\n}"
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}


<%
'************************************************************************
'*	JS関数名    : asClickNameLink
'*	機能概要    : 明細表示処理実行
'*	引数        : vBtnMode     : 1 ････ リンク(明細)
'*              :              : 2 ････ 戻るボタン
'*              : vWkCreateFlg : 0 ････ Wkを作成しない
'*              :              : 1 ････ Wkを作成する 
'*              : vAddTenpo    : 0 ････ 検索条件に店舗CDを含めない
'*              :              : 1 ････ 検索条件に店舗CDを含める
'*              : vEmployeeCD  : 従業員CD
'*              : vDateYMD     : 年月日
'*              : vTenpoCD	   : 所属店舗CD(従業員別→日別),店舗CD(日別→従業員別)
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function asClickNameLink(vBtnMode, vWkCreateFlg, vAddTenpo, vEmployeeCD, vDateYMD, vTenpoCD){
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jTenpoCd = '';			// 検索対象店舗CD
	var jTaisyobi = '';			// 検索対象対象日
	var jTaisyoEmployee = '';	// 検索対象従業員
	var jLinkEmployeeCD = '';   //リンク押下従業員
	
	var jChakuchi = '';			// 表示条件・労働時間着地予測を表示する
	var jKairiTime = '';		// 表示女権・予実の乖離時間を表示する
	
	var jDateFrom = '';			// 年月日From
	var jDateTo = '';			// 年月日To
	var jDateGatudo = '';		// 月度

	var jJitudoTimeChoka  = '';	// 予実検索(合計勤務時間差異)・実働時間超過データ
	var jJitudoTimeHusoku = '';	// 予実検索(合計勤務時間差異)・実働時間不足データ
	var jSaiOn = '';			// 予実検索(出退勤時間差異)・出勤
	var jSaiOut = '';			// 予実検索(出退勤時間差異)・退勤

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jOuenDisp = '';			// 応援元表示区分
	
	var jSeniSaki = '';			//遷移先(Ajaxファイル名)
	
	var jrdoSearch  = '';
	
	var jHyojiJoken = 0;		//表示条件(0:日別、1:従業員別)
	
	if(vBtnMode == "1"){
		if (frmKensaku.hidTenpoKbn.value == "1"){
	//		frmKensaku.hidSelTenpo.value = frmMeisai.hidselMeisaiTenpo.value.slice(8,12);
			frmKensaku.hidSelTenpo.value = vTenpoCD
		}else{
			// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ・店舗別店舗明細
			frmKensaku.hidSelTenpo.value = vTenpoCD;
		}
		jMeisaiTenpo = frmKensaku.hidSelTenpo.value;
	}
	
	jOuenDisp = $("#hidYjtOuenDisp").val()

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(vWkCreateFlg == 0){
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jOuenDisp = frmMeisai.hidOoenDisp.value;
	}
	
	// 表示検索(着地予測・乖離時間表示制御)取得
	jChakuchi = csGetCookie("Chakuchi");
	jKairiTime = csGetCookie("KairiTime");

	// 日付の設定
//	jDateFrom = frmKensaku.selFromYear.value + '/' + 
//			    frmKensaku.selFromMonth.value + '/' + 
//			    frmKensaku.selFromDay.value
//	jDateTo   = frmKensaku.selToYear.value + '/' + 
//			    frmKensaku.selToMonth.value + '/' + 
//			    frmKensaku.selToDay.value
//	jDateGatudo = frmKensaku.selGetudoYear.value + '/' + 
//			      frmKensaku.selGetudoMonth.value
	
	// 予実検索(合計勤務時間差異)取得
	jJitudoTimeChoka = csGetCookie("JitudoTimeChoka");
	jJitudoTimeHusoku = csGetCookie("JitudoTimeHusoku");
	
	// 予実検索(出退勤時間差異)取得
	jSaiOn = csGetCookie("SaiOn");
	jSaiOut = csGetCookie("SaiOut");
	
	jSeniSaki = "../ter100/crw.asp"
	
	if(vBtnMode == 2 && vWkCreateFlg == 0){
<%'【『戻る』押下時】%>
		//戻るボタン非表示
		$("#hidYjReturnBtnFlg").val(0);
		
		//(期間)シフト入力リンク表示制御
		$("#hidYjShihutoLink").val(Number($("#hidYjShihutoLink").val()) - 1);
		//以前の値をセット
		if($("input[name=hidTER10]").val()=="3"){
		<%'従業員別→日別に戻る%>
			$("input[name=hidTER10]").val("2")
			jHyojiJoken     = 0
			jTaisyoEmployee = $("#hidYjtSyainCd").val();
			jDateFrom       = $("#hidLinkDateFrom").val();
			jDateTo         = $("#hidLinkDateTo").val();
			jDateGatudo     = $("#hidLinktGatudo").val();
			jrdoSearch      = $("#hidYjtEX_TaishoKikan").val();
			jWkCreateDate   = $("#hidYjtEX_wkCreateDate").val();
			jTenpoCd        = $("#hidYjtTenpo").val();
			jTaisyobi   	= $("#hidYjtSelectDate").val()
		}else{
		<%'日別→従業員別に戻る%>
			$("input[name=hidTER10]").val("3")
			jHyojiJoken     = 1
			jTaisyoEmployee = $("#hidYjtSyainCd").val();
			jDateFrom       = $("#hidLinkDateFrom").val();
			jDateTo         = $("#hidLinkDateTo").val();
			jDateGatudo     = $("#hidLinktGatudo").val();
			jrdoSearch      = $("#hidYjtEX_TaishoKikan").val();
			jWkCreateDate   = $("#hidYjtEX_wkCreateDate").val();
		}
		$("#hidYjtLinkEmployeeCD").val(jTaisyoEmployee);
		$("#hidYjtTaishoKikan").val($("#hidYjtEX_TaishoKikan").val());
		$("#hidYjtEX_TaishoKikan").val("");
	}else{
<%'【リンク押下時】%>
		//戻るボタン表示
		$("#hidYjReturnBtnFlg").val(1)
		//(期間)シフト入力リンク表示制御
		$("#hidYjShihutoLink").val(Number($("#hidYjShihutoLink").val()) + 1);
		
		if (vDateYMD == "0"){
		<%'日別→従業員別%>
			jHyojiJoken = 1
			
			//選択された従業員CD(日別)を明細ヘッダー従業員セレクト(従業員別)の初期値に設定
			jTaisyoEmployee = vEmployeeCD;
			jLinkEmployeeCD = vEmployeeCD;
			jDateGatudo     = $("#selDate_meisai").val()
			jrdoSearch      = 0;
			jDateFrom       = $("#selDate_meisai").val()
			$("#hidYjtLinkEmployeeCD").val(jTaisyoEmployee);
			
			//今の値(日別)を設定
			$("#hidLinkDateFrom").val(jDateFrom);
			$("input[name=hidTER10]").val("3")
			$("#hidLinktGatudo").val("")
			$("#hidYjtSyainCd").val(vEmployeeCD)
			$("#hidYjtTenpo").val($("#selTenpo_meisai").val())
			$("#hidYjtEX_wkCreateDate").val($("input[name=hidWkCreateDate]").val());
			$("#hidYjtSelectDate").val($("#selDate_meisai").val());
			$("#hidYjtEX_TaishoKikan").val($("#hidYjtTaishoKikan").val());
			
			$("#hidYjtTaishoKikan").val("0");
		}else{
		<%'従業員別→日別%>
			jHyojiJoken = 0
			
			jTaisyoEmployee = '';
			jDateFrom       = String(vDateYMD).slice(0,4) + "/" + String(vDateYMD).slice(4,6) + "/" + String(vDateYMD).slice(6,8);
			jrdoSearch      = 0;
			$("#hidYjtLinkEmployeeCD").val(jTaisyoEmployee);
			
			//今の値(従業員別)を設定
			$("input[name=hidTER10]").val("2")
			$("#hidLinktGatudo").val($("#selDate_meisai").val())
			$("#hidYjtSyainCd").val($("#selEmployee_meisai").val())
			$("#hidYjtTenpo").val("")
			$("#hidYjtEX_wkCreateDate").val($("input[name=hidWkCreateDate]").val());
			$("#hidYjtSelectDate").val("");
			$("#hidYjtEX_TaishoKikan").val($("#hidYjtTaishoKikan").val());
	
			$("#hidYjtTaishoKikan").val("0");
		}
	}
	
	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	//if(vBtnMode != 2 || vWkCreateFlg != 0){
		$("#divMeisai").html('');
	//}
	
	$("#divMeisaiForPDF").html('');

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
        
	jLoad = "#divMeisai";
	
	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	var xDataMap = {
		 hyojiJoken 	: jHyojiJoken  //表示条件
		,chakuchi		: jChakuchi
		,kairiTime		: jKairiTime
		,taisyoKikan	: jrdoSearch
		,selFromDate	: jDateFrom
		,selToDate		: jDateTo
		,selGetudoDate	: jDateGatudo
		,selKigyoList	: frmKensaku.selKigyoList.value
		,selTenpoList	: jMeisaiTenpo
		,selBusyoList	: $("#hidYjtBusyo").val()
		,employee		: $("#hidYjtEmployee").val()
		,ouenDisp		: jOuenDisp
		,budRet			: $("#hidYjtBudRet").val()
		,jitudoTimeChoka	: jJitudoTimeChoka
		,jitudoTimeHusoku	: jJitudoTimeHusoku
		,saiOn			: jSaiOn
		,saiOut			: jSaiOut
		,workTimeDiff	: $("input[name=txtWorkTimeDiff]").val()
		,tenpoKbn		: frmKensaku.hidTenpoKbn.value
		,kitenbi		: frmKensaku.hidKitenbi.value 
		,wkCreateFlg	: vWkCreateFlg
		,wkCreateDate	: jWkCreateDate
		,dispMode		: 1	//検索時同様
		,addJyokenTenpo	: vAddTenpo
		,searchTenpoCd	: jTenpoCd
		,searchTaisyobi	: jTaisyobi
		,searchTaisyoEmployee : $("#hidYjtLinkEmployeeCD").val() //jTaisyoEmployee
		,hidPage		: csGetCookie('hidPage')
		,hidDate		: csGetCookie('hidDate')
		,hidTime		: csGetCookie('hidTime')
		,txtEmployeeCD	: $("#hidYjtJyugyoinCd").val()
		,KensakuFlg		: 0
		,ShihutoLinkFlg :$("#hidYjShihutoLink").val()
		,ReturnbtnFlg   :$("#hidYjReturnBtnFlg").val()
		,linkEmployeeCD	:jLinkEmployeeCD
		,KensakuDateFrom:$("#hidYjtDateFrom").val()
		,KensakuDateTo  :$("#hidYjtDateTo").val()
		,YjtTenpoList   :$("#hidYjtTenpoList").val()
	}
	asDebugShowMap(xDataMap, "asjExecute")
	$(jLoad).load
		(  jSeniSaki
		  , xDataMap
		  , function(text, status) {asClickNameLink_CallBack(text, status);}
		);
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asClickNameLink_CallBack(text, status) {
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
			<%If apblnConst_DebugMode Then%>
			// エラー内容をHTML表示
			$("#divMeisai").html(text);
			$("#divMeisai").show();
			<%End If%>
		}
	}

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjAllCommandButtonDispChange(1);
}

 <%
'************************************************************************
'*  関数名　　: function asClickShiftLink() 
'*  機能概要　: シフト入力へ遷移
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
%>
function asClickShiftLink(){
	$("#frmPageMove_TEF060").attr("action","../../te/tef06<%=CLng(Right(Trim(CStr(SESSION("PROCID"))), 1))%>/default.asp");
	asShiftLinkInf_tef060()
	frmPageMove_TEF060.submit();
}

 <%
'************************************************************************
'*  関数名　　: function asClickWeekShiftLink() 
'*  機能概要　: 期間シフト入力へ遷移
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'*            : Rev15.9.1 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
%>
function asClickWeekShiftLink(){
	$("#frmPageMove_TEF210").attr("action","../../te/tef21<%=CLng(Right(Trim(CStr(SESSION("PROCID"))), 1))%>/default.asp");
	asShiftLinkInf_tef210()
	frmPageMove_TEF210.submit();
}

<%
'************************************************************************
'*  関数名　　: function asShiftLinkInf_tef060() 
'*  機能概要　: 現在表示データ保持処理(シフト入力へ遷移)
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function asShiftLinkInf_tef060(){
	if($("input[name=hidTER10]").val()=="2"){
	    <%'日別%>
		$("input[name=radKensakuJyouken]").val("1");                            //表示条件
		$("input[name=hidselDate]").val($("#selDate_meisai").val());            //年月日
		$("input[name=intTargetDays]").val("1");                                //対象期間(日数)
		$("input[name=selKigyo]").val($("input[name=hidSelKigyoCD]").val());    //選択企業CD
		$("input[name=selTenpo]").val($("input[name=hidTenpoIndex]").val());    //選択店舗INDEX
		$("input[name=selBusyo]").val($("input[name=hidReqSelBusyoCd]").val()); //検索部署CD
		$("input[name=intJugyoinKubun]").val($("input[name=hidReqEmployee]").val());    //従業員区分
		$("input[name=txtSyainCd]").val($("input[name=hidselMeisaiEmployee]").val());   //選択従業員CD
		$("input[name=hidBackInfo]").val($("input[name=hidWkBackInfo]").val());   //選択従業員CD
	}else{
	    <%'従業員別%>
		$("input[name=radKensakuJyouken]").val("2");                            //表示条件
		$("input[name=hidselDate]").val($("#selDate_meisai").val());            //対象期間(From)
		$("input[name=intTargetDays]").val($("#selDate_meisaiFor").val());      //対象期間(日数)
		$("input[name=selKigyo]").val($("input[name=hidSelKigyoCD]").val());    //選択企業CD
		$("input[name=selTenpo]").val($("#selTenpo_meisaiIdx").val());          //選択店舗INDEX
		$("input[name=selBusyo]").val($("input[name=hidReqSelBusyoCd]").val()); //検索部署CD
		$("input[name=intJugyoinKubun]").val($("input[name=hidReqEmployee]").val());    //従業員区分
		$("input[name=txtSyainCd]").val($("input[name=hidselMeisaiEmployee]").val());   //選択従業員CD
		$("input[name=hidBackInfo]").val($("input[name=hidWkBackInfo]").val());   //選択従業員CD
	}
}

<%
'************************************************************************
'*  関数名　　: function asShiftLinkInf_tef210() 
'*  機能概要　: 現在表示データ保持処理(期間シフト入力へ遷移)
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
var apJugyoinKubunMapTEF210 = {
     "0" : 1
    ,"1" : 2
    ,"2" : 9
};

function asShiftLinkInf_tef210(){
    var jJugyoinKubun = apJugyoinKubunMapTEF210[$("input[name=hidReqEmployee]").val()];

	if($("input[name=hidTER10]").val()=="2"){
	    <%'日別%>
		$("input[name=intTargetKikanKubun]").val("4");                          //対象期間区分
		$("input[name=dateTargetGatsudo]").val($("input[name=hidGetdo_meisai]").val()); //対象期間(月度)
		$("input[name=dateTargetDate]").val($("#selDate_meisai").val());        //対象期間(年月日)
		$("input[name=intTargetDays]").val("1");                                //対象期間(日数)
		$("input[name=lngKigyo]").val($("input[name=hidSelKigyoCD]").val());    //選択企業CD
		$("input[name=intTenpo]").val($("input[name=hidTenpoIndex]").val());    //選択店舗INDEX
		$("input[name=intBusho]").val($("input[name=hidReqSelBusyoCd]").val()); //検索部署CD
		$("input[name=intJugyoinKubun]").val(jJugyoinKubun);                    //従業員区分
		$("input[name=strJugyoinCd]").val($("input[name=hidselMeisaiEmployee]").val()); //選択従業員CD
		$("input[name=hidBackInfo]").val($("input[name=hidWkBackInfo]").val()); //画面遷移情報
	}else{
	    <%'従業員別%>
		$("input[name=intTargetKikanKubun]").val("4");                          //対象期間区分
		$("input[name=dateTargetGatsudo]").val($("input[name=hidGetdo_meisai]").val()); //対象期間(月度)
		$("input[name=dateTargetDate]").val($("#selDate_meisai").val());        //対象期間(年月日)
		$("input[name=intTargetDays]").val($("#selDate_meisaiFor").val());      //対象期間(日数)
		$("input[name=lngKigyo]").val($("input[name=hidSelKigyoCD]").val());    //選択企業CD
		$("input[name=intTenpo]").val($("#selTenpo_meisaiIdx").val());          //選択店舗INDEX
		$("input[name=intBusho]").val($("input[name=hidReqSelBusyoCd]").val()); //検索部署CD
		$("input[name=intJugyoinKubun]").val(jJugyoinKubun);                    //従業員区分
		$("input[name=strJugyoinCd]").val($("input[name=hidselMeisaiEmployee]").val()); //選択従業員CD
		$("input[name=hidBackInfo]").val($("input[name=hidWkBackInfo]").val()); //画面遷移情報
	}
}

-->
</script>
<%
End Sub
%>