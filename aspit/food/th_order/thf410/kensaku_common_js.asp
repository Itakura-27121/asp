<!-- kensaku_common_js.asp -->

<%
'************************************************************************
'*  ファイル名  : kensaku_common_js.asp
'*  機能概要    : 共通JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、発注数不正チェック機能追加 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止) by 藤本
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*              : Rev 24.7.24  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

Sub asJavaScript_PC()
'************************************************************************
'*  関数名      : Sub asJavaScript_PC()
'*  機能概要    : PC時JavaScript関数
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
%>
<script Language="JavaScript">
<!--
/*
	画面ロード時
*/
$(function () {
	afInitialProcess();
})
//リセット処理
function afReset(){
	document.frmSearch.reset();

	//表示件数セット
	asSetKensu();
	if($("#hidBackFlg").val() == 1){
		$("#idHacchuBunruiSelector").val($("#syokiSelBunrui").val());
	}	
}
//初期処理
function afInitialProcess(){
	$("#imgMathYosoku").css("display", "block");
	$("#imgMathResult").css("display", "block");
	//日付セット処理
    asjSetImgUpdateDisplay(0);

	$("#idBumonSelector").change(function(){
		//部門リスト変更時、棚卸日を抽出
		afGetOldTanaoroshibi();
	})

	//表示件数セット
	asSetKensu();
	if($("#hidBackFlg").val() == 1){
		$("#idHacchuBunruiSelector").val($("#syokiSelBunrui").val());
	}	
}

//-->
</script>
<%

	call asJavaScript_common

end sub


Sub asJavaScript_iPadiPhone()
'************************************************************************
'*  関数名      : Sub asJavaScript_iPadiPhone() 
'*  機能概要    : iPhone/iPad時JavaScript関数
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止) by 藤本
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*              : Rev 24.7.24  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
%>
<script Language="JavaScript">
<!--

//リロードタイマーフラグ
var timer = false;

$(function () {
	asSetKensu();
		
	agHacchuBunruiSelect_LoadFlag = true;

	$("#idBumonSelector").change(function(){
		//部門リスト変更時、棚卸日を抽出
		afGetOldTanaoroshibi();
	})
	$(".tblPreviewBtn").addClass("nodisp");
	$("#idHacchuBunruiSelector").prop("disabled", true)
	afHattyuBunruiSyokiProcess();
	
	<%' ピンチイン/アウトの禁止'%>
    document.documentElement.addEventListener('touchstart', function (event) {
        if (event.touches.length > 1) {
            event.preventDefault();
        }
    }, false);
    
	<%' ダブルタップの禁止'%>
    var lastTouchEnd = 0;
	document.documentElement.addEventListener('touchend', function (event) {
	    var now = (new Date()).getTime();
	    if (now - lastTouchEnd <= 400) {
	        event.preventDefault();
	        $("#" + event.target.id).click();
	    }
	    lastTouchEnd = now;
	}, false);
})
function afiPadiPhoneReset(){
	if($("#hidBackFlg").val() == 1){
		$("#hidTanaoroshibiSetNG").val(1);
	}
	$("#idTenpoSelector").val($("#hidTenpo").val());
	document.frmSearch.reset();
	//初期表示ﾌﾗｸﾞがfalseとなっているので、再読み込みさせる。 ipadはなぜかtrueのままとなっている。
	agBumonSelect_InitFlag = true;
	agShiiresakiSelect_InitFlag = true;
	agHacchuBunruiSelect_InitFlag = true;
	
	//発注分類は、別途処理を行うため、ロード中フラグを立てる。
	agHacchuBunruiSelect_LoadFlag = true;
	asSetKensu();
	
	timer = false;
	$("#hidBumonSelectProcessEnd").val(false);
	$("#hidShiiresakiSelectProcessEnd").val(false);
	$("#idHacchuBunruiSelector").prop("disabled", true)
	afHattyuBunruiSyokiProcess();
	
	$("#idSelYearReferenceFrom").val($("#hidYearReferenceFrom").val());
	$("#idSelMonthReferenceFrom").val($("#hidMonthReferenceFrom").val());
	$("#idSelDayReferenceFrom").val($("#hidDayReferenceFrom").val());
	$("#idSelYearReferenceTo").val($("#hidYearReferenceTo").val());
	$("#idSelMonthReferenceTo").val($("#hidMonthReferenceTo").val());
	$("#idSelDayReferenceTo").val($("#hidDayReferenceTo").val());
	
	$("#idSelBumonSelectProcessEnd").val($("#hidYearCalculationFrom").val());
	$("#idSelMonthCalculationFrom").val($("#hidMonthCalculationFrom").val());
	$("#idSelDayCalculationFrom").val($("#hidDayCalculationFrom").val());
	$("#idSelYearCalculationTo").val($("#hidYearCalculationTo").val());
	$("#idSelMonthCalculationTo").val($("#hidMonthCalculationTo").val());
	$("#idSelDayCalculationTo").val($("#hidDayCalculationTo").val());
	
}

//発注分類初期表示処理
function afHattyuBunruiSyokiProcess() {	
	var xCount
	//部門のロードは終わった？
	//仕入先のロードは終わった？
	if(timer == false){
		if ($("#hidBumonSelectProcessEnd").val() == "true" && $("#hidShiiresakiSelectProcessEnd").val() == "true") {
		//部門リスト作成、仕入先リスト作成が終わった時の処理
			//店舗に因る予約は終了
			agHacchuBunruiSelect_LoadFlag = false;			
			timer = true;			
			//発注分類をロード
			$("#idHacchuBunruiSelector").prop("disabled", false)
			$(".tblPreviewBtn").removeClass("nodisp");
		} else {
			//300ミリ秒後に関数()を呼び出す。ただし5回まで。
			xCount = parseInt($("#hidCountHattyuBunruiSyokiProcess").val()) + 1;
			$("#hidCountHattyuBunruiSyokiProcess").val(xCount);
			if(xCount > 5 ){
				timer = true;
				agHacchuBunruiSelect_LoadFlag = false;
				//発注分類をロード
				$("#idHacchuBunruiSelector").prop("disabled", false)
				$(".tblPreviewBtn").removeClass("nodisp");
			} else {
				setTimeout( function() {
					afHattyuBunruiSyokiProcess();
				}, 500);
			}
		}
	}
}
//-->
</script>
<%
	call asJavaScript_common
end sub


Sub asJavaScript_common()
'************************************************************************
'*  関数名      : Sub asJavaScript_common() 
'*  機能概要    : PC/iPhone/iPad共通のJavaScript関数
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
	'店舗セレクトボックス・レイヤを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", False)
	Call csIncludeTenpoSearchHeader_Param(False, False)
	'発注用発注分類セレクトボックス・レイヤを利用
	Call csIncludeHacchuBunruiHacchuSelectHeader_Param("idHacchuBunruiSelector", False)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", False)
	'仕入先セレクトボックス・レイヤを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", False)
	Call csIncludeShiiresakiSearchHeader_Param(False,false)

%>
<script Language="JavaScript">
<!--
var apselTenpo					= ""; //選択店舗CD
var apselBumon					= ""; //選択部門CD
var apselYearReferenceFrom		= ""; //実績参照期間年From
var apselMonthReferenceFrom		= ""; //実績参照期間月From
var apselDayReferenceFrom		= ""; //実績参照期間日From
var apselYearReferenceTo		= ""; //実績参照期間年To
var apselMonthReferenceTo		= ""; //実績参照期間月To
var apselDayReferenceTo			= ""; //実績参照期間日To
var apselYearCalculationFrom	= ""; //予測納品期間年From
var apselMonthCalculationFrom	= ""; //予測納品期間月From
var apselDayCalculationFrom		= ""; //予測納品期間From
var apselYearCalculationTo		= ""; //予測納品期間To
var apselMonthCalculationTo		= ""; //予測納品期間To
var apselDayCalculationTo		= ""; //予測納品期間To
var apselBunrui					= ""; //発注分類
var apselShiire					= ""; //仕入先
var apselKensu					= ""; //表示件数
var aphidPhase					= ""; //処理フェーズ
var aphidMeisaiSearchKbn		= ""; //明細検索区分
var aphidCheckTankaTani			= ""; //単価単位表示
var apblnConst_DebugMode = false;


// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
});


// ajaxWait画像の表示
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").show();
    $("#idCommonMessageBlock").hide();
}


// ajaxWait画像の非表示
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}

//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	$("#selKensu").val(jchkNo);
}
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd P_CON_TITLE %>
	return true;
}

//一括曜日表示
function afGetYoubi()
{
	afGetYoubiReferenceFrom();
	afGetYoubiReferenceTo();
	afGetYoubiCalculationFrom();
	afGetYoubiCalculationTo();
	return true;
}

// 参照期間From曜日名表示
function afGetYoubiReferenceFrom()
{
	<% csGetDayname "document.frmSearch.selYearReferenceFrom", _
					"document.frmSearch.selMonthReferenceFrom", _
					"document.frmSearch.selDayReferenceFrom","idYobiReferenceFrom" %>
	return true;
}
// 参照期間To曜日名表示
function afGetYoubiReferenceTo()
{
	<% csGetDayname "document.frmSearch.selYearReferenceTo", _
					"document.frmSearch.selMonthReferenceTo", _
					"document.frmSearch.selDayReferenceTo","idYobiReferenceTo" %>
	return true;
}
// 予測期間From曜日名表示
function afGetYoubiCalculationFrom()
{
	<% csGetDayname "document.frmSearch.selYearCalculationFrom", _
					"document.frmSearch.selMonthCalculationFrom", _
					"document.frmSearch.selDayCalculationFrom","idYobiCalculationFrom" %>
	return true;
}
// 予測期間To曜日名表示
function afGetYoubiCalculationTo()
{
	<% csGetDayname "document.frmSearch.selYearCalculationTo", _
					"document.frmSearch.selMonthCalculationTo", _
					"document.frmSearch.selDayCalculationTo","idYobiCalculationTo" %>
	return true;
}

//メイン画面からのカレンダー表示前準備
function afCalSel(xCal, xFromTo, doubleCalUpFlg){
var selYear
var selMonth
var selDay

	if(xCal == 0){
	//参照期間
		if(xFromTo == 0){
		//From
			selYear = frmSearch.selYearReferenceFrom.value;
			selMonth = frmSearch.selMonthReferenceFrom.value;
			selDay = frmSearch.selDayReferenceFrom.value;
		}else{
		//To
			selYear = frmSearch.selYearReferenceTo.value;
			selMonth = frmSearch.selMonthReferenceTo.value;
			selDay = frmSearch.selDayReferenceTo.value;
		}
	}else{
	//予測期間
		if(xFromTo == 0){
		//From
			selYear = frmSearch.selYearCalculationFrom.value;
			selMonth = frmSearch.selMonthCalculationFrom.value;
			selDay = frmSearch.selDayCalculationFrom.value;
		}else{
		//To
			selYear = frmSearch.selYearCalculationTo.value;
			selMonth = frmSearch.selMonthCalculationTo.value;
			selDay = frmSearch.selDayCalculationTo.value;
		}
	}
	afCalenderSetExecute(xCal, xFromTo, selYear, selMonth, selDay, doubleCalUpFlg);
}
//カレンダー画面での前・次の月ボタン押下時処理
function asMonthSet(xCal, xFromTo, selYear, selMonth, selDay, xPhase, doubleCalUpFlg){


	if(xPhase == 0){
		//前の月
		if(selMonth == 1){
			selYear = selYear -1;
			selMonth = 12;
		}else{
			selMonth = selMonth -1;
		}
	}else{
		//次の月
		if(selMonth == 12){
			selYear = selYear +1;
			selMonth = 1;
		}else{
			selMonth = selMonth +1;
		}
	}
	
	afCalenderSetExecute(xCal, xFromTo, selYear, selMonth, selDay, doubleCalUpFlg);
}
//カレンダー表示処理
function afCalenderSetExecute(xCal, xFromTo, selYear, selMonth, selDay, doubleCalUpFlg){

	
	//リセット
	$("#divCalenderSet").html('');

	 //Ajax処理
	 $("#divCalenderSet").load("../thf410/calenderSet_ctrl.asp"
	, {

	//検索画面からの引継---------
	hidKigyo          : <%=Session("wk_ComCD")%>			//選択企業CD
	,selTenpo          : $("#idTenpoSelector").val()				//選択店舗
	,selBumon          : $("#idBumonSelector").val()					//選択部門CD
	,selCalender       : xCal										//カレンダー選択(0:参照期間 1:予測期間)
	,selFromTo         : xFromTo									//カレンダー選択(0:開始 1:終了)
	,selYear           : selYear									//選択年
	,selMonth          : selMonth									//選択月
	,selDay            : selDay										//選択日
	,hidDoubleCalUpFlg : doubleCalUpFlg								//カレンダー連続起動フラグ(0:単一 1:連続)
	}
	, function(text, status) {
	    if (afCalenderSetExecute_CallBack(text, status)){
		//処理正常
			//-- 画面表示
			cfOpenPopup('divCalenderSet');
		}
	})
}
//Ajax終了処理
function afCalenderSetExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	// Wait画像(ﾚｲﾔｰ)非表示
	$("#Ajax_divWait_Second").hide();
	
	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}
//From日付選択後To選択画面起動処理
function afCalSelTo(xCal, xFromTo, doubleCalUpFlg){
var selYear
var selMonth
var selDay

	if(xCal == 0){
	//参照期間 Fromで指定した日付でカレンダー表示
		selYear = frmSearch.selYearReferenceFrom.value;
		selMonth = frmSearch.selMonthReferenceFrom.value;
		selDay = frmSearch.selDayReferenceFrom.value;
	}else{
	//予測期間
		selYear = frmSearch.selYearCalculationFrom.value;
		selMonth = frmSearch.selMonthCalculationFrom.value;
		selDay = frmSearch.selDayCalculationFrom.value;
	}
		
	afCalenderSetExecute(xCal, xFromTo, selYear, selMonth, selDay, doubleCalUpFlg);
}
<%
'************************************************************************
'*  JS関数名    : asCheckTankatani
'*  機能概要    : 数量表示チェック押下時
'*  引数        : 無し
'************************************************************************
%>
function asCheckTankatani(){
	
    var xCheck;
    if ($("#idCheck_TankaTani").prop("checked")){
    	xCheck = 1;
    }else{
    	xCheck = 0;
    }
    $("#hidCheckTankaTani").val(xCheck);
}
<%
'************************************************************************
'*  JS関数名    : afMath
'*  機能概要    : 検索実行 or 発注数量計算ボタン押下時処理(PC用)
'*  引数        : vPhase : 0:予測結果表示、1:発注予測実行
'************************************************************************
%>
function afMathPC(vPhase){
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
	asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
	asjSetImgUpdateDisplay(0);		// 更新ボタン
	////明細画面をｸﾘｱ
	//$("#divMeisai").html('');
	//チェック処理
	if (!afCheck(vPhase)){
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
		if ($("#hidActionPhase").val() >= "<%= P_CON_PHASE_MATH_RESULT %>" || $("#hidActionPhase").val() <= "<%= P_CON_PHASE_MATH_EXE_SUCCESS %>") {
			asjSetImgUpdateDisplay(1);	// 更新ボタン
		}
		// Wait画像表示
		$("#Ajax_divWait").hide();
		return false;
	}
	$("#hidMeisaiSearchKbn").val(<%=P_CON_MEISAI_SEARCH_KBN_ALL%>)
	//vPhase 0:検索実行 1:発注数量計算  ←tanaoroshibiCheck.asp に記載
	//$("#hidPhase").val(1);
	//document.frmSearch.submit();
}
<%
'************************************************************************
'*  JS関数名    : afMath
'*  機能概要    : 検索実行 or 発注数量計算ボタン押下時処理(iPhone/iPad用)
'*  引数        : vPhase : 0:予測結果表示、1:発注予測実行
'************************************************************************
%>
function afMath(vPhase){
	
	asSetDispCnt($("#selKensu").val());
	//チェック処理
	if (!afCheck(vPhase)){return false};
	//vPhase 0:検索実行 1:発注数量計算  ←tanaoroshibiCheck.asp に記載
	//$("#hidPhase").val(1);
	//document.frmSearch.submit();
}
<%
'************************************************************************
'*  JS関数名    : afCheck
'*  機能概要    : 検索実行時チェック
'*  引数        : vPhase : 0:予測結果表示、1:発注予測実行
'************************************************************************
%>
function afCheck(vPhase){

	//部門チェック(部門が存在している時は、選択なしは選択できない)
	if ($("#idBumonSelector").children().length!=1){
		if ($("#idBumonSelector").val()==0){
			alert('部門を指定して入力してください');
			$("#idBumonSelector").focus();
			return false;
		}
	}
	

	//発注分類：セレクトボックスの中身なし→エラー
	if($("#idHacchuBunruiSelector").children().length == 0){
		alert("発注分類にデータが存在しないため、操作できません。");
		$("#idTenpoSelector").focus();
		return false;
	}

//日付妥当性チェック
	//参照期間From日付の妥当性チェック
	<%'日付の場合：年月日妥当性チェック・未来日チェック%>
	if (!cfValidateIsDate_ById("idSelYearReferenceFrom", "idSelMonthReferenceFrom", "idSelDayReferenceFrom")) {
		return false;
	}
	if (!cfValidateNotFutureDate_ById("idSelYearReferenceFrom", "idSelMonthReferenceFrom", "idSelDayReferenceFrom")) {
		return false;
	}	
	
	//参照期間To日付の妥当性チェック
	<%'日付の場合：年月日妥当性チェック・未来日チェック%>
	if (!cfValidateIsDate_ById("idSelYearReferenceTo", "idSelMonthReferenceTo", "idSelDayReferenceTo")) {
		return false;
	}
	if (!cfValidateNotFutureDate_ById("idSelYearReferenceTo", "idSelMonthReferenceTo", "idSelDayReferenceTo")) {
		return false;
	}
	
	//予測期間From日付の妥当性チェック
	<%'日付の場合：年月日妥当性チェック・過去日チェック%>
	if (!cfValidateIsDate_ById("idSelYearCalculationFrom", "idSelMonthCalculationFrom", "idSelDayCalculationFrom")) {
		return false;
	}		
	//過去日チェック
	if (($("#idSelYearCalculationFrom").val() + "/" + $("#idSelMonthCalculationFrom").val() + "/" + $("#idSelDayCalculationFrom").val()) < "<%=Format(now,"yyyy/mm/dd")%>"){
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearCalculationFrom").focus();
		<%end if%>
		alert("発注量計算期間に過去日は指定できません。");
		return false;
	}
			
	//予測期間To日付の妥当性チェック
	<%'日付の場合：年月日妥当性チェック・過去日チェック%>
	if (!cfValidateIsDate_ById("idSelYearCalculationTo", "idSelMonthCalculationTo", "idSelDayCalculationTo")) {
		return false;
	}	
	//過去日チェック
	if (($("#idSelYearCalculationTo").val() + "/" + $("#idSelMonthCalculationTo").val() + "/" + $("#idSelDayCalculationTo").val()) < "<%=Format(now,"yyyy/mm/dd")%>"){
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearCalculationTo").focus();
		<%end if%>
		alert("発注量計算期間に過去日は指定できません。");
		return false;
	}
	
	//参照期間(From,To)大小比較チェック
	var dayF
	var dayT

	
	dayF = frmSearch.selYearReferenceFrom.value + "/" + frmSearch.selMonthReferenceFrom.value + "/" + frmSearch.selDayReferenceFrom.value;
	dayT = frmSearch.selYearReferenceTo.value + "/" + frmSearch.selMonthReferenceTo.value + "/" + frmSearch.selDayReferenceTo.value;
	
	if(dayF > dayT){
		// 「実績参照期間の範囲指定が間違っています」
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearReferenceFrom").focus();
		<%end if%>
		alert(cfReplaceMessage(MSG_ERR002_1, '実績参照期間'));
		return false;
	}
	if(dayF == dayT){
		// 「同一日の指定はできません」
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearReferenceFrom").focus();
		<%end if%>
		alert('同一日の指定はできません。');
		return false;
	}
	
	//予測期間範囲チェック
	dayF = frmSearch.selYearCalculationFrom.value + "/" + frmSearch.selMonthCalculationFrom.value + "/" + frmSearch.selDayCalculationFrom.value;
	dayT = frmSearch.selYearCalculationTo.value + "/" + frmSearch.selMonthCalculationTo.value + "/" + frmSearch.selDayCalculationTo.value;
	
	if(dayF > dayT){
		// 「発注量計算期間の範囲指定が間違っています」
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearCalculationFrom").focus();
		<%end if%>
		alert(cfReplaceMessage(MSG_ERR002_1, '発注量計算期間'));
		return false;
	}
	if(dayF == dayT){
		// 「同一日の指定はできません」
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearCalculationFrom").focus();
		<%end if%>
		alert('同一日の指定はできません。');
		return false;
	}
	//予測期間最大１ヵ月までチェック
	var xNextMonth
	xNextMonth = (frmSearch.selMonthCalculationFrom.value -0) +1;
	if(xNextMonth<10){
		xNextMonth = "0" + xNextMonth;
	}
	var dayFNextMonth = frmSearch.selYearCalculationFrom.value + "/" + xNextMonth + "/" + frmSearch.selDayCalculationFrom.value;
	
	if(dayFNextMonth < dayT){
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearCalculationTo").focus();
		<%end if%>
		alert("発注量計算期間の範囲は１ヵ月以内で指定してください。");
		return false;
	}
	
	//実績参照期間 棚卸日チェック
	if(!afCheckTanaoroshi(vPhase)){
		return false
	}
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afCheckTanaoroshi
'*  機能概要    : 参照期間棚卸日チェック処理
'*  引数        : vPhase : 0:予測結果表示、1:発注予測実行
'************************************************************************
%>
function afCheckTanaoroshi(vPhase){
	//非表示にし、中身をクリアする
	$("#divCheckTanaoroshi").hide();
	$("#divCheckTanaoroshi").html('');
	//検索画面からの引継---------
	var xDataMap = {
		 hidKigyo				 : <%=Session("wk_ComCD")%>
		,selTenpo				 : $("#idTenpoSelector").val()				//選択店舗CD
		,selBumon				 : $("#idBumonSelector").val()				//選択部門CD
		,selYearFrom			 : $("#idSelYearReferenceFrom").val()		//選択年From
		,selMonthFrom			 : $("#idSelMonthReferenceFrom").val()		//選択月From
		,selDayFrom				 : $("#idSelDayReferenceFrom").val()		//選択日From
		,selYearTo				 : $("#idSelYearReferenceTo").val()			//選択年To
		,selMonthTo				 : $("#idSelMonthReferenceTo").val()		//選択月To
		,selDayTo				 : $("#idSelDayReferenceTo").val()			//選択日To
		,selYearCalculationFrom	 : $("#idSelYearCalculationFrom").val()		//予測納品期間年From
		,selMonthCalculationFrom : $("#idSelMonthCalculationFrom").val()	//予測納品期間月From
		,selDayCalculationFrom	 : $("#idSelDayCalculationFrom").val()		//予測納品期間日From
		,selYearCalculationTo	 : $("#idSelYearCalculationTo").val()		//予測納品期間年To
		,selMonthCalculationTo	 : $("#idSelMonthCalculationTo").val()		//予測納品期間月To
		,selDayCalculationTo	 :  $("#idSelDayCalculationTo").val()		//予測納品期間日To
		,hidPhase				 : vPhase									//処理フェーズ
		,hidKitenbi				 : $("#idSelect_Common_KitenDay").val()		//基点日
		,intConfirmFlg			 : (apselTenpo == "") ? 0 : 1		 		//確認フラグ
	}
	asDebugShowMap(xDataMap, "afCheckTanaoroshi");
	//Ajax処理
	$("#divCheckTanaoroshi").load
		(  "../thf410/tanaoroshibiCheck.asp"
		 , xDataMap
		  , function(text, status) {asCheckTanaoroshi_CallBack(text, status);}
		);
	return true;
}
//コールバック関数
function asCheckTanaoroshi_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status === "success") {
		// 通信成功
		// Wait画像表示
		$("#Ajax_divWait").show();
		
		var xResult = $.parseJSON(text);
		switch (xResult.strResultCode) {
		case "SUCCESSFUL":
			//処理続行
			if (xResult.hidPhase == <%= P_CON_PHASE_MATH_YOSOKU %>) {
				var xRequireConfirm = true;
				var xConfirmMessage = "";
				<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
				if ($("#hidActionPhase").val() >= "<%= P_CON_PHASE_MATH_RESULT %>" || $("#hidActionPhase").val() <= "<%= P_CON_PHASE_MATH_EXE_SUCCESS %>") {
					//予測結果表示画面の場合
					xConfirmMessage = "現在のデータが無効になりますがよろしいでしょうか？";
					if (apselTenpo				  == $("#idTenpoSelector").val()
					 && apselBumon				  == $("#idBumonSelector").val()
					 && apselYearReferenceFrom	  == $("#idSelYearReferenceFrom").val()
					 && apselMonthReferenceFrom	  == $("#idSelMonthReferenceFrom").val()
					 && apselDayReferenceFrom	  == $("#idSelDayReferenceFrom").val()
					 && apselYearReferenceTo	  == $("#idSelYearReferenceTo").val()
					 && apselMonthReferenceTo	  == $("#idSelMonthReferenceTo").val()
					 && apselDayReferenceTo		  == $("#idSelDayReferenceTo").val()
					 && apselYearCalculationFrom  == $("#idSelYearCalculationFrom").val()
					 && apselMonthCalculationFrom == $("#idSelMonthCalculationFrom").val()
					 && apselDayCalculationFrom	  == $("#idSelDayCalculationFrom").val()
					 && apselYearCalculationTo	  == $("#idSelYearCalculationTo").val()
					 && apselMonthCalculationTo	  == $("#idSelMonthCalculationTo").val()
					 && apselDayCalculationTo	  == $("#idSelDayCalculationTo").val()
					 && apselBunrui				  == $("#idHacchuBunruiSelector").val()
					 && apselShiire				  == $("#idShiiresakiSelector").val()) {
						xRequireConfirm = false;
					}
				}
				<%End If%>
				if (xRequireConfirm) {
					if (xResult.blnExistData) {
						xConfirmMessage = "前回データが存在します。\n"
										+ "前回のデータを確認する場合、キャンセルして予測結果表示ボタンを押下してください。\n"
										+ "発注予測を実行して前回データを上書きする場合、ＯＫを押下してください。";
					}
				}
				if (xConfirmMessage !== "") {
					if (!confirm(xConfirmMessage)) {
						break;
					}
				}
			}
			//明細画面表示処理
			$("#hidPhase").val(xResult.hidPhase);
			afMeisaiShow();
			return;
		case "NGDATE_FROM":
			//実績参照期間Fromが棚卸実施日でない
			alert("実績参照期間Fromの日付に棚卸実績はありません");
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearReferenceFrom").focus();
			<%end if%>
			break;
		case "NGDATE_TO":
			//実績参照期間Toが棚卸実施日でない
			alert("実績参照期間Toの日付に棚卸実績はありません");
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			$("#idSelYearReferenceTo").focus();
			<%end if%>
			break;
		default:
			//その他のエラー
			$("#divMeisai").html(xResult.strResultMsg);
			$("#divMeisai").show();
			$("#divKensaku").hide();
			$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
			$("#idSearchLayer").attr("alt","出力条件を表示します");
			break;
		}
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		$("#Ajax_divWait").hide();
		if (apblnConst_DebugMode) {
			//エラー内容を明細部に表示
			$("#divMeisai").html(text);
			$("#divMeisai").show();
			<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
			if (window.console) {
				window.console.log(text);
			}
		}
	}
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
	if ($("#hidActionPhase").val() >= "<%= P_CON_PHASE_MATH_RESULT %>" || $("#hidActionPhase").val() <= "<%= P_CON_PHASE_MATH_EXE_SUCCESS %>") {
		asjSetImgUpdateDisplay(1);	// 更新ボタン
	}
}

<%
'************************************************************************
'*  JS関数名    : afMeisaiShow
'*  機能概要    : 明細画面表示処理
'*  引数        : 無し
'************************************************************************
%>
function afMeisaiShow() {
	<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Or cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	//iPhone/iPadではsubmitして明細表示処理呼出
	document.frmSearch.submit();
	return;
	<%Else%>
	
	apselTenpo					= $("#idTenpoSelector").val();			//選択店舗CD
	apselBumon					= $("#idBumonSelector").val();			//選択部門CD
	apselYearReferenceFrom		= $("#idSelYearReferenceFrom").val();	//実績参照期間年From
	apselMonthReferenceFrom		= $("#idSelMonthReferenceFrom").val();	//実績参照期間月From
	apselDayReferenceFrom		= $("#idSelDayReferenceFrom").val();	//実績参照期間日From
	apselYearReferenceTo		= $("#idSelYearReferenceTo").val();		//実績参照期間年To
	apselMonthReferenceTo		= $("#idSelMonthReferenceTo").val();	//実績参照期間月To
	apselDayReferenceTo			= $("#idSelDayReferenceTo").val();		//実績参照期間日To
	apselYearCalculationFrom	= $("#idSelYearCalculationFrom").val();	//予測納品期間年From
	apselMonthCalculationFrom	= $("#idSelMonthCalculationFrom").val();//予測納品期間月From
	apselDayCalculationFrom		= $("#idSelDayCalculationFrom").val();	//予測納品期間From
	apselYearCalculationTo		= $("#idSelYearCalculationTo").val();	//予測納品期間To
	apselMonthCalculationTo		= $("#idSelMonthCalculationTo").val();	//予測納品期間To
	apselDayCalculationTo		= $("#idSelDayCalculationTo").val();	//予測納品期間To
	apselBunrui					= $("#idHacchuBunruiSelector").val();	//発注分類
	apselShiire					= $("#idShiiresakiSelector").val();		//仕入先
	apselKensu					= $("#selKensu").val();					//表示件数
	aphidPhase					= $("#hidPhase").val();					//処理フェーズ
	aphidMeisaiSearchKbn		= $("#hidMeisaiSearchKbn").val();		//明細検索区分
	aphidCheckTankaTani			= $("#hidCheckTankaTani").val();		//単価単位表示
	
	// Wait画像表示
	$("#Ajax_divWait").show();	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	//検索条件非表示
	$("#divKensaku").hide();
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
	//明細画面クリア＆非表示
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	$("#divMeisai").load
		(  "../thf410/meisai_ctrl.asp"
		 , {
			 selTenpo					: apselTenpo
			,selBumon					: apselBumon
			,selYearReferenceFrom		: apselYearReferenceFrom
			,selMonthReferenceFrom		: apselMonthReferenceFrom
			,selDayReferenceFrom		: apselDayReferenceFrom
			,selYearReferenceTo			: apselYearReferenceTo
			,selMonthReferenceTo		: apselMonthReferenceTo
			,selDayReferenceTo			: apselDayReferenceTo
			,selYearCalculationFrom		: apselYearCalculationFrom
			,selMonthCalculationFrom	: apselMonthCalculationFrom
			,selDayCalculationFrom		: apselDayCalculationFrom
			,selYearCalculationTo		: apselYearCalculationTo
			,selMonthCalculationTo		: apselMonthCalculationTo
			,selDayCalculationTo		: apselDayCalculationTo
			,selBunrui					: apselBunrui
			,selShiire					: apselShiire
			,selKensu					: apselKensu
			,hidPhase					: aphidPhase
			,hidMeisaiSearchKbn			: aphidMeisaiSearchKbn
			,hidCheckTankaTani			: aphidCheckTankaTani
            ,Select_Common_KitenDay     : '<% = apstrKitenDay %>'
           }
         , function(text, status) {asjExecute_CallBack(text, status);}
        );
	<%End If%>
}
//コールバック関数
function asjExecute_CallBack(text, status) {

	// Wait画像非表示
	//$("#Ajax_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
	    return;
	} else {
	
		if (status == "success") {
			// 通信成功
			//明細画面非表示
			$("#divMeisai").show();	
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert(MSG_ERR010);
		}		
	}
}
<%
'************************************************************************
'*  JS関数名    : afGetOldTanaoroshibi
'*  機能概要    : 前棚卸日セット処理
'*  引数        : 無し
'************************************************************************
%>
function afGetOldTanaoroshibi(){
	 //Ajax処理
	 $("#divZenTanaoroshiSet").load("../thf410/tanaoroshibiOldSet.asp"
	, {

	//検索画面からの引継---------
	hidKigyo				     : <%=Session("wk_ComCD")%>					//選択企業CD
	,selTenpo				     : $("#idTenpoSelector").val()				//選択店舗
	,selBumon				     : $("#idBumonSelector").val()				//選択部門
	,hidTanaoroshibiSetNG        : $("#hidTanaoroshibiSetNG").val()			//棚卸日セットNG(戻り時対応)
	,hidTanaoroshiCalenderKbn    : $("#hidTanaoroshiCalenderKbn").val()		//棚卸ｶﾚﾝﾀﾞｰ区分
	}
	, function(text, status) {
	    if (afGetOldTanaoroshibi_CallBack(text, status)){
		//処理正常
		}
	})
}
//コールバック関数
function afGetOldTanaoroshibi_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
	    return;
	}
	
	if (status == "success") {
		// 通信成功
		afGetYoubi();
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}

<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(JavaScript変数:apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.2   新規作成 by 吉村
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
	var xMsg = "";
	var _makeMessage = function() {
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
			return xMsg;
		} catch(e) {
		}
		return "";
	};
	if (apblnConst_DebugMode) {
		xMsg = _makeMessage();
		if (xMsg) {
			alert(xMsg);
		}
	}
	<%'F12開発者ツールのコンソールに内容を出力 %>
	if (window.console) {
		if (!xMsg) {
			xMsg = _makeMessage();
		}
		if (xMsg) {
			window.console.log(xMsg);
		}
	}
}
//-->
</script>
<%
End Sub
%>
