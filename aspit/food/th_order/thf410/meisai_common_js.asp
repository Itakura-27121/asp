<!-- meisai_common_js.asp -->

<%
'************************************************************************
'*  ファイル名  : meisai_common_js.asp
'*  機能概要    : 共通JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   金額計算結果表示にカンマ処理を追加、前回実行時刻の取得を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止・ソフトウェアキーボード導入) by 藤本
'************************************************************************

Sub asMeisaiJavaScript_PC()
'************************************************************************
'*  関数名      : Sub asJavaScript_PC() 
'*  機能概要    : PC時JavaScript関数
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   金額計算結果表示にカンマ処理を追加 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

/*
	画面ロード時
*/
$(function () {
	//--- 前のページ押下
	$("#btnSearchCopyDestPrev").click(function(){
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
		asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(0);		// 更新ボタン
		//チェック処理
		if(afChkKoushin() == false){			
			asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
			asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
			asjSetImgUpdateDisplay(1);		// 更新ボタン
			return false;
		}
		
		asjMovePrevPage();
	});

	//--- 次のページ押下
	$("#btnSearchCopyDestNext").click(function(){
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
		asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(0);		// 更新ボタン
		//チェック処理
		if(afChkKoushin() == false){			
			asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
			asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
			asjSetImgUpdateDisplay(1);		// 更新ボタン
			return false;
		}
		asjMoveNextPage();
	});
	
	//--- ページセレクト変更時
	$("#selPage").change(function(){
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
		asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(0);		// 更新ボタン
		//チェック処理
		if(afChkKoushin() == false){			
			asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
			asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
			asjSetImgUpdateDisplay(1);		// 更新ボタン
			$("#selPage").val($("#hidSelPage").val());
			return false;
		}
		asjMovePage($(this).val());
	});
})
// 画像配置判断
function asSetErrorImage(vVal,vIdx)
{	
/*
	if(vVal -0 < 0){
		//発注数不正
        $("#spanErrorImage_" + vIdx).html("<span style='color:red;font-weight:bold;'>E</span>");
	}else{
		//棚卸未実施判断
		if($("#hidTanaorosiMijissiFlag" + vIdx).val() == 1){
			$("#spanErrorImage_" + vIdx).html("<span style='color:blue;font-weight:bold;'>W</span>");
		}else{
			$("#spanErrorImage_" + vIdx).html("&nbsp;");
		}
	}
*/
}
// 金額計算
function asKingakuKeisan(xAmountObject,xIrisu,xTanka,xhidKingakuId,xDispKingakuId)
{	
	var xKingaku;
	var xAmountValue;
	var xFugou;
	var xDotChk;

	xAmountValue = $(xAmountObject).val();
	xDotChk = 0;
	
	if(xAmountValue == ""){}
	// 半角全角スペースを削除
	while(xAmountValue.search("[ 　]")!=-1){
		xAmountValue=xAmountValue.replace(" ", "").replace("　", "");
	}
	// 先頭に符号があるなら一時退避させる
	if (xAmountValue.charAt(0)=="+"||xAmountValue.charAt(0)=="-"){
		xFugou = xAmountValue.charAt(0);
		xAmountValue = xAmountValue.slice(1,99);
	}
	// 先頭が"."なら0を先頭に加える
	if (xAmountValue.charAt(0)=="."){
		xAmountValue = "0" + xAmountValue;
	}
	
	for (i=0; i<xAmountValue.length; i++){
		if ("0123456789.".indexOf(xAmountValue.charAt(i),0) < 0){
			$(xAmountValue).val(0);
			return;
		}
		if (xAmountValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			$(xhidKingakuId).val(0);
			return;
		}
	}
	if (xFugou=="-"){
		xAmountValue = xFugou + xAmountValue;
	}else{
		xAmountValue = xAmountValue;
	}
	if (xIrisu==""){
		$(xAmountObject).val(0);
		return;
	}
	if (xTanka==""){
		$(xAmountObject).val(0);
		return;
	}
	xKingaku = csRoundNumber(xIrisu * xTanka * xAmountValue, 1, 1);

	$(xhidKingakuId).val(xKingaku);
	var xKingakuText = cfNumericToCommaString(xKingaku, 0);
	if (xKingakuText == "NaN") {
		xKingakuText = xKingaku;
	}
	$(xDispKingakuId).html(xKingakuText);
	
}
// 明細検索区分変更
function afChangeMeisaiSearch(vKbn){
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
	asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
	asjSetImgUpdateDisplay(0);		// 更新ボタン
	//チェック処理
	if(afChkKoushin() == false){			
		asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(1);		// 更新ボタン
		return false;
	}
	$("#hidMeisaiSearchKbn").val(vKbn);
	var xDispMaxCnt = $("#selKensu").val();
	var xSelPage = $("#selPage").val() -0;
	$("#hidSelPage").val(xSelPage);
	asjSearch(1, xDispMaxCnt * (1 - 2) );
}
//-->
</script>
<%

	call asMeisaiJavaScript

end sub


Sub asMeisaiJavaScript_iPadiPhone()
'************************************************************************
'*	関数名		: Sub asJavaScript_iPadiPhone() 
'*	機能概要	: iPhone/iPad時JavaScript関数
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*  更新履歴　  : Rev 12.10.22  新規作成 by tamura
'*	            : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止・ソフトウェアキーボード導入) by 藤本
'************************************************************************
%>
<script Language="JavaScript">
<!--

/*
	画面ロード時
*/
var apInputNumber;

$(function () {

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
    if (now - lastTouchEnd <= 500) {
        event.preventDefault();
    }
    lastTouchEnd = now;
}, false);

apInputNumber = new InputNumber();

for (xIdx = 0; xIdx < $("#hidKensu").val(); xIdx++) {
    apInputNumber.addInput("lblFoodAmount_" + "00" + xIdx, {"fieldId": "inputFoodAmount_" + "00" + xIdx, "intlength":9, "declength":3, "AllowNegative":false, "name":"発注数"});
}

})
// 明細検索区分変更
function afChangeMeisaiSearch(vKbn){
	// 入力チェック
	if (afChkKoushin() == true){
		// ページ遷移
		frmKoushin.hidPageHoukou.value = 0;
		frmKoushin.action = 'meisai_ctrl.asp';
		frmKoushin.hidPhase.value = 2;
		frmKoushin.hidSelPage.value = 1;
		<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
			//Android Tabletの場合
			scrollTo(0,0);
		<%End If%>
		//frmKoushin.submit();	
		//明細検索区分セット
		$("#hidMeisaiSearchKbn").val(vKbn);
	
		//一つのhiddenにまとめ処理
		afMeisaiTogether();	
		//明細処理
		afMeisaiProcess(<%= P_CON_PHASE_MATH_TRANSITION %>);
	}
}
//-->
</script>
<%

	call asMeisaiJavaScript

end sub

Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名      : Sub asMeisaiJavaScript() 
'*  機能概要    : 明細画面JavaScript関数
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'************************************************************************

%>
<script Language="JavaScript">
<!--


//==================
//	ページ遷移関連
//==================
/*
 * 前のページ
 */
function asjMovePrevPage(){
	var xRcdNumber = $("#hidRecNum").val();
	var xSelPage = $("#selPage").val() -0;
	$("#hidSelPage").val((xSelPage - 1));
	asjSearch(2, xRcdNumber);
}
/*
 * 次のページ
 */
function asjMoveNextPage(){
	var xRcdNumber = $("#hidRecNum").val();
	var xSelPage = $("#selPage").val() -0;
	$("#hidSelPage").val((xSelPage + 1));
	asjSearch(1, xRcdNumber);
}
/*
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#selKensu").val();
	var xSelPage = $("#selPage").val() -0;
	$("#hidSelPage").val(xSelPage);
	asjSearch(1, xDispMaxCnt * (xPage - 2) );
}
//================
//	一覧表示処理
//================
/*
 * 一覧表示処理
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch(xHoukou, xRcdNumber) {

	afMeisaiTogether();
	
	//--- 検索方向、開始位置ﾚｺｰﾄﾞ位置のｾｯﾄ
	// Wait画像表示
	$("#divMeisai").hide();

	// Wait画像表示
	$("#Ajax_divWait").show();	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	$("#hidPageHoukou").val(xHoukou);
	$("#hidRecNum").val(xRcdNumber);
	afMeisaiProcess(<%= P_CON_PHASE_MATH_TRANSITION %>);

}
// コールバック処理
function afMeisaiTransitionHyoji_CallBack(text, status) {

	if (status == "success") {
		// 処理終了
		$("#Ajax_divWait").hide();	
		$("#divMeisai").show();	
	}
}

// 明細処理
function afMeisaiProcess(vPhase) {
	
	var noHeaderFlg
	// Wait画像表示
	$("#Ajax_divWait").show();	
	// Ajax処理実施
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai").hide();	
	var divObject
	if(vPhase!=3){
		divObject = "divMeisai";
		noHeaderFlg = 0;
	}else{
		divObject = "divUpdate";
		noHeaderFlg = 1;
	}
	$("#" + divObject).load
		(  "../thf410/meisai_ctrl.asp"
		 , {  hidPhase					: vPhase
			, hidID						: '<%= apstrID %>'
		    , hidPageHoukou				: $("#hidPageHoukou").val()
			, hidRecNum					: $("#hidRecNum").val()
		    , hidSelPage				: '<%= request("hidSelPage") %>'
		    , hidChkTime				: '<%= agstrChkTime %>'
		    , hidDateTime				: '<%= apstrSysDate %>'
		    , selTenpo					: '<%= aplngTenpoCd %>'
		    , selBumon					: '<%= request("selBumon") %>'
		    , selYearReferenceFrom		: '<%= request("selYearReferenceFrom") %>'
		    , selMonthReferenceFrom		: '<%= request("selMonthReferenceFrom") %>'
		    , selDayReferenceFrom		: '<%= request("selDayReferenceFrom") %>'
		    , selYearReferenceTo		: '<%= request("selYearReferenceTo") %>'
		    , selMonthReferenceTo		: '<%= request("selMonthReferenceTo") %>'
		    , selDayReferenceTo			: '<%= request("selDayReferenceTo") %>'
		    , selYearCalculationFrom	: '<%= request("selYearCalculationFrom") %>'
		    , selMonthCalculationFrom	: '<%= request("selMonthCalculationFrom") %>'
		    , selDayCalculationFrom		: '<%= request("selDayCalculationFrom") %>'
		    , selYearCalculationTo		: '<%= request("selYearCalculationTo") %>'
		    , selMonthCalculationTo		: '<%= request("selMonthCalculationTo") %>'
		    , selDayCalculationTo		: '<%= request("selDayCalculationTo") %>'
		    , selBunrui					: '<%= request("selBunrui") %>'
		    , selShiire					: '<%= request("selShiire") %>'
		    , selKensu					: '<%=request("selKensu") %>'
		    , hidKensu					: $("#hidKensu").val()	    
		    , hidAllSyokuzaiCds			: $("#hidAllSyokuzaiCds").val()
		    , hidAllHattyuryos			: $("#hidAllHattyuryos").val()
		    , syokiSelBumon				: '<%=apintSyokiSelBumon %>'
		    , syokiSelBunrui			: '<%=apintSyokiSelBunrui %>'
		    , syokiSelShiire			: '<%=apintSyokiSelShire %>'
		    , hidSelPage				: $("#hidSelPage").val()
		    , hidDispNoHeaderFlg		: noHeaderFlg
			, hidMeisaiSearchKbn		: $("#hidMeisaiSearchKbn").val()
			, hidCheckTankaTani			: $("#hidMeisaiTankaTaniHyojiFlag").val()
			, hidUriageJissekiDataNoneDayExsistFlag	: $("#hidUriageJissekiDataNoneDayExsistFlag").val()
			, hidSansyoUriageYosanFromDate			: $("#hidSansyoUriageYosanFromDate").val()
			, hidSansyoUriageYosanToDate			: $("#hidSansyoUriageYosanToDate").val()
			, hidUriageYosanDataNoneDayExsistFlag	: $("#hidUriageYosanDataNoneDayExsistFlag").val()
			, hidYosokuUriageYosanFromDate			: $("#hidYosokuUriageYosanFromDate").val()
			, hidYosokuUriageYosanToDate			: $("#hidYosokuUriageYosanToDate").val()
			, hidActionPhase						: <%=apintActionPhase %>
           }
         , function(text, status) {afMeisaiProcess_CallBack(text, status);}
        );
}
//食材CD、発注数をそれぞれカンマ区切りにして一つのhiddenとする
function afMeisaiTogether(){
	var loopSu = $("#hidKensu").val();
	var xIdx
	var xSyokuzaiCd
	var xSyokuzaiAll
	var	xHattyusuAll

	for (xIdx = 0; xIdx < loopSu; xIdx++) {
				
		if(xIdx == 0){
			xSyokuzaiAll = $("#hidSyokuzaiCd" + "00" + xIdx).val();
			xHattyusuAll = $("#inputFoodAmount_" + "00" + xIdx).val();
		}else if(xIdx < 10){
			xSyokuzaiAll = xSyokuzaiAll + "," +  $("#hidSyokuzaiCd00" + xIdx).val();
			xHattyusuAll = xHattyusuAll + "," +  $("#inputFoodAmount_00" + xIdx).val();
		}else if(xIdx >= 10 && xIdx < 100){
			xSyokuzaiAll = xSyokuzaiAll + "," +  $("#hidSyokuzaiCd0" + xIdx).val();
			xHattyusuAll = xHattyusuAll + "," +  $("#inputFoodAmount_0" + xIdx).val();
		}else{
			xSyokuzaiAll = xSyokuzaiAll + "," +  $("#hidSyokuzaiCd" + xIdx).val();
			xHattyusuAll = xHattyusuAll + "," +  $("#inputFoodAmount_" + xIdx).val();
		}
	}
	$("#hidAllSyokuzaiCds").val(xSyokuzaiAll);
	$("#hidAllHattyuryos").val(xHattyusuAll);
}

// コールバック処理
function afMeisaiProcess_CallBack(text, status) {
	asCallBack_CommentSet(text, status);
	if (status == "success") {
		// 処理終了		
	}
}
// 更新前チェック
function afChkKoushin()
{
	var result;
	result = true;
	
	var loopSu = $("#hidKensu").val();
	var xIdx
	var xIndex
	var xKingaku;
	
	for (xIdx = 0; xIdx < loopSu; xIdx++) {
		if(xIdx < 10){
			xIndex = ("00" + xIdx);
		}else if(xIdx >= 10 && xIdx < 100){
			xIndex = ("0" + xIdx);
		}else{
			xIndex = (xIdx);
		}
		if ($("#inputFoodAmount_" + xIndex).val() == ""){
			$("#inputFoodAmount_" + xIndex).val(0);
		}else{
			// 発注数値チェック
			if (csIsNumeric2("inputFoodAmount_" + xIndex, 7, 0) == false) {
				$("#inputFoodAmount_" + xIndex).focus();
				result = false;
				return false;
			}
			// 発注数量上限チェック
			var xLimit = $("#hidAmountLimit_" + xIndex).val() - 0;
			if (xLimit > 0) {
				if ($("#inputFoodAmount_" + xIndex).val() > xLimit) {
					alert("発注量制限数を超えています");
					$("#inputFoodAmount_" + xIndex).focus();
					result = false;
					return false;
				}
			}
			// 発注数量桁チェック
			// 棚卸未実施・発注数不正対応にてコメント化 チェックは、登録時
			//if ($("#inputFoodAmount_" + xIndex).val() < 0){
			//	alert("発注量はマイナス入力できません");
			//	$("#inputFoodAmount_" + xIndex).focus();
			//	result = false;
			//	return false;
			//}	
			// 金額桁数チェック
			xKingaku = csRoundNumber($("#hidIrisu" + xIndex).val() * $("#hidTenpoBaika" + xIndex).val() * $("#inputFoodAmount_" + xIndex).val(), 1, 1);
			if (xKingaku > 9999999) {
				alert("金額桁数が制限を超えています");
				$("#inputFoodAmount_" + xIndex).focus();
				result = false;
				return false;
			}
		}
	}		
	return result;
}

//-->
</script>
<%
End Sub
%>
<%
Sub asJavascriptMeisai_Webkit()
'************************************************************************
'*  関数名		: Sub asJavascriptMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面のJavascript(Webkit向け ipad、iphone用)
'*  引数		: 無し
'*  備考		:
'*	更新履歴    : Rev 12.10.22  新規作成 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--    
// 開いている食材詳細インデックス
var openedIndex = ""

// 食材詳細の表示切替処理
function afFoodDetailToggle(index) {
	// 既に開いている食材詳細を閉じる
    if ((openedIndex != "") && (openedIndex != index)) {
         afFoodDetailToggle(openedIndex);
    }
    // 指定インデックスの食材詳細の表示切替
    if (document.getElementById("divFoodDetail_" + index).style.display == "none") {
		//document.getElementById("fontDispSwitch_" + index).style.-webkit-transform = "rotate(0deg)";
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(0deg)");
		$("#fontDispSwitch_" + index).css("display","inline-block");
		document.getElementById("divFoodDetail_" + index).style.display = "block";
		openedIndex = index;
    } else {
		//document.getElementById("fontDispSwitch_" + index).style.-webkit-transform = "rotate(-90deg)";
		$("#fontDispSwitch_" + index).css("-webkit-transform", "rotate(-90deg)");
		$("#fontDispSwitch_" + index).css("display","inline-block");
		document.getElementById("divFoodDetail_" + index).style.display = "none";
		openedIndex = "";
    }
}

// 画面遷移時の確認
function afConfirmChangePage()
{
	if(confirm("更新されていないデータは破棄されます。<%=P_CON_TITLE%>を続けますか？") == true) {
		return false;
	}
	return true;
}

//次(前)ページへ移動
function NextPage(xNum)
{
	// 入力チェック
	if (afChkKoushin() == true){
		// ページ遷移
		frmKoushin.hidPageHoukou.value = xNum;
		frmKoushin.action = 'meisai_ctrl.asp';
		frmKoushin.hidPhase.value = 2;
		if (xNum == 1) {
			frmKoushin.hidSelPage.value = parseInt(frmKoushin.hidSelPage.value) + 1;
		} else {
			frmKoushin.hidSelPage.value = parseInt(frmKoushin.hidSelPage.value) - 1;
		}
		<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
			//Android Tabletの場合
			scrollTo(0,0);
		<%End If%>
		//frmKoushin.submit();	
		
		//一つのhiddenにまとめ処理
		afMeisaiTogether();	
		//明細処理
		afMeisaiProcess(<%= P_CON_PHASE_MATH_TRANSITION %>);
	}
}

// 更新処理実行(ipad/iphone用)
function Update()
{	
	// Wait画像表示
	$("#Ajax_divWait").show();
	$("#commandHead").hide()
	$("#imgUpdate").hide()
	$("#btnSearchCopyDestPrev").hide();
	$("#btnSearchCopyDestNext").hide();
	// 入力チェック
	if (afChkKoushin() == true) {
		if (confirm("更新します。よろしいですか？") == true) {
			// ボタンを使用不可に
			//frmKoushin.action = 'meisai_ctrl.asp';
			//frmKoushin.hidPhase.value = 3;
			//frmKoushin.submit();
			//一つのhiddenにまとめ処理
			afMeisaiTogether();
			//更新処理
			afMeisaiProcess(<%= P_CON_PHASE_MATH_UPDATE %>);
			return true;
		}
	}
	$("#commandHead").show();
	$("#imgUpdate").show()
	$("#Ajax_divWait").hide();	
	$("#btnSearchCopyDestPrev").show();
	$("#btnSearchCopyDestNext").show();
}
// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asCallBack_CommentSet(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
	    return;
	}
	
	if (status == "success") {
		// 通信成功
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}
-->
</script>
<%
End Sub
%>