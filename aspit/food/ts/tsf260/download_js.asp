<!-- download_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_js.asp
'*	機能概要		: 入荷予定・実績ダウンロード：ダウンロード画面JavaScript
'*	備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript
'*	機能概要		: 入荷予定・実績ダウンロード画面のJavaScript定義
'*	引数			: ByVal vStep：1:ダウンロード条件画面、2:ダウンロード実行画面
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13   複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************
Sub asCreateDownloadJavascript(ByVal vStep)
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader()
	'デバッグモード向け共通処理呼出
    Call csWriteJavaScriptDebugInformation(apblnDebugMode, apDebugInformation)
	
	If vStep = 1 Then
		'Cookie使用
		Call csSetCookie()
		Call csGetCookie()
		
		If Not(apblnIsTenpo) Then
			If apintFcMode = 2 Then
				'企業セレクトを使用
				Call csIncludeKigyoSelectHeader()
			End If
			'店舗セレクトボックスを利用
			Call csIncludeTenpoSelectHeader()
			'地区セレクトボックスを利用
			Call csIncludeChikuSelectHeader()
			'業態セレクトボックスを利用
			Call csIncludeGyotaiSelectHeader()
		End If
' Add -S- Rev 14.5.15
		If apblnBumonDispFlg = True Then
' Add -E- Rev 14.5.15
		    '部門セレクトボックスを利用
		    Call asIncludeBumonSelectHeader()
' Add -S- Rev 14.5.15
		End If
' Add -E- Rev 14.5.15
		'仕入先セレクトボックスを利用
		Call asIncludeShiiresakiSelectHeader()
		'科目セレクトボックスを利用
		Call asIncludeKamokuSelectHeader()
		'食材分類セレクトボックスを利用
		Call asIncludeDaiChuBunruiSelectHeader()
		If apblnHaisouPatternDispFlg = True Then
		    '配送パターンセレクトボックスを利用
		    Call csIncludeShiiresakiHaisouPatternSelectHeader_Param("idShiiresakiHaisouPatternSelector",apblnDebugMode)
		End If
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader()
		'仕入先検索レイヤーを利用
		Call asIncludeShiiresakiSearchHeader()
	End If
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
<%
	If Not(apblnIsError) Then
		'JavaScript関数定義
		Select Case vStep
		Case 1
			Call asCreateDownloadJavascript_Sub_1()
		Case 2
			Call asCreateDownloadJavascript_Sub_2()
		End Select
	End If
%>
//-->
</script>
<%
End Sub

'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript_Sub_1
'*	機能概要		: 入荷予定・実績ダウンロード(ダウンロード条件画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreateDownloadJavascript_Sub_1()
%>

$(function(){
	
	<%'定義処理 %>
	asjDefine();
	
	<%'初期読み込み処理 %>
	asjInitLoadMain();
})
<%
'************************************************************************
'*	Javascript関数名: asjDefine
'*	機能概要		: 定義処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjDefine() {
	<%'ダウンロードボタン押下時処理 %>
	$("#imgDownload").click(function(){
		asjDownload();
	});
	<%'リセットボタン押下時処理 %>
	$("#imgReset").click(function(){
		asjReset();
	});
	<%'DLパターン変更時処理 %>
	$("#selDLPattern").change(function(){
		asjChangeDLFileName();
	});
	<%'対象期間（選択）変更時処理 %>
	$("input[name=rdoKikanType]").click(function(){
		asjChangeDateType();
	});
	<%'対象期間（年月日）変更時処理 %>
	$("#idKikanArea_F select, #idKikanArea_F input").change(function(){
		afGetWeekdayName_F();
	});
	$("#idKikanArea_T select, #idKikanArea_T input").change(function(){
		afGetWeekdayName_T();
	});
}
<%
'************************************************************************
'*	Javascript関数名: asjInitLoadMain
'*	機能概要		: 初期読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'************************************************************************
%>
function asjInitLoadMain() {
	asjReset();
	<%If apblnHaisouPatternDispFlg Then %>
	<%'配送ﾊﾟﾀｰﾝセレクトの値のセット %>
	    asSetHaisouPattern();
	<%End If %>
	$("#imgDownload").show();
}
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'************************************************************************
%>
function asjReset() {
	document.frmJyoken.reset();
	<%If apblnHaisouPatternDispFlg Then %>
	    <%'配送ﾊﾟﾀｰﾝセレクトの初期化 %>
	    ag_idShiiresakiHaisouPatternSelector_SetValue = "<%=apstrHaisouPattern %>";
	    ag_idShiiresakiHaisouPatternSelector_InitFlag = true;
	    cfLoadSelect_idShiiresakiHaisouPatternSelector();
	<%End If %>
	asjChangeDLFileName();
	asjChangeDateType();
	afGetWeekdayName_F();
	afGetWeekdayName_T();
}
<%
'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ダウンロードボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjDownload() {
	if (!asjValidate()) {
		return;
	}
	<%'クッキー保存 %>
	csSetCookie("rdoArchiveType", $("input[name=rdoArchiveType]:checked").val());
	csSetCookie("rdoDateType", $("input[name=rdoDateType]:checked").val());
	csSetCookie("rdoKenpin", $("input[name=rdoKenpin]:checked").val());
	csSetCookie("rdoShukkaKakutei", $("input[name=rdoShukkaKakutei]:checked").val());
	csSetCookie("rdoDenpyo", $("input[name=rdoDenpyo]:checked").val());
	
	<%'フォームの送信 %>
	document.frmJyoken.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: 正常時true、エラー時false
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13 複数便対応 by 森川
'************************************************************************
%>
function asjValidate() {
	var xValues;
	<%'DLファイル名：禁則文字チェック・長さチェック%>
	if (!cfValidateSQL(frmJyoken.txtDLFileName)) {
		return false;
	}
	if (!cfValidateBracket(frmJyoken.txtDLFileName)) {
		return false;
	}
	if (!cfValidateFileName(frmJyoken.txtDLFileName)) {
		return false;
	}
	if ($("#lblDLFileNameDefault").html() == "") {
		<%'必須チェック%>
		if (!cfValidateIsBlank(frmJyoken.txtDLFileName, "DLファイル名")) {
			return false;
		}
	}
	if (!cfValidateLength(frmJyoken.txtDLFileName, 30)) {
		return false;
	}
	<% If apstrComType = CON_ASPIT Then %>
	<%'対象期間：必須チェック・入力チェック・妥当性チェック・範囲チェック%>
	if (!cfValidateIsBlank_ById("selKikanF_Y", "対象期間(開始)")) {
		return false;
	}
	if (!cfValidateIsNumeric2_ById("selKikanF_Y", 4, 0)) {
		return false;
	}
	if (($("#selKikanF_Y").val() - 0) < 1900 || ($("#selKikanF_Y").val() - 0) > 2999){
		alert("対象期間(開始)の設定が誤っています");
		if (!$("#selKikanF_Y").attr("disabled")) {
			if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
				setTimeout(function(){$("#selKikanF_Y").focus();}, 600);
			}else{
				$("#selKikanF_Y").focus();
			}
		}
		return false;
	}
	<% End If %>
	if (!cfValidateIsDate_ById("selKikanF_Y", "selKikanF_M", "selKikanF_D")) {
		return false;
	}
	if ($("*[name=rdoKikanType]:checked").val() == "2") {
		<% If apstrComType = CON_ASPIT Then %>
		if (!cfValidateIsBlank_ById("selKikanT_Y", "対象期間(終了)")) {
			return false;
		}
		if (!cfValidateIsNumeric2_ById("selKikanT_Y", 4, 0)) {
			return false;
		}
		if (($("#selKikanT_Y").val() - 0) < 1900 || ($("#selKikanT_Y").val() - 0) > 2999){
			alert("対象期間(終了)の設定が誤っています");
			if (!$("#selKikanT_Y").attr("disabled")) {
				if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
					setTimeout(function(){$("#selKikanT_Y").focus();}, 600);
				}else{
					$("#selKikanT_Y").focus();
				}
			}
			return false;
		}
		<% End If %>
		if (!cfValidateIsDate_ById("selKikanT_Y", "selKikanT_M", "selKikanT_D")) {
			return false;
		}
		if (!cfValidateDateCompare_ById("selKikanF_Y", "selKikanF_M", "selKikanF_D", "selKikanT_Y", "selKikanT_M", "selKikanT_D")) {
			return false;
		}
	}
	<%	If Not(apblnIsTenpo) Then %>
	<%'地区：必須チェック%>
	xValues = $("#idChikuSelector").val() || [];
	if (xValues.length == 0) {
		<%'地区を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "地区"));
		$("#idChikuSelector").focus();
		return false;
	}
	<%'業態：必須チェック%>
	xValues = $("#idGyotaiSelector").val() || [];
	if (xValues.length == 0) {
		<%'業態を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "業態"));
		$("#idGyotaiSelector").focus();
		return false;
	}
	<%'店舗：必須チェック%>
	xValues = $("#idTenpoSelector").val() || [];
	if (xValues.length == 0) {
		<%'店舗を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗"));
		$("#idTenpoSelector").focus();
		return false;
	}
	<% End If %>
	<%If apblnBumonDispFlg = True Then %>
	<%'部門：必須チェック%>
	xValues = $("#idBumonSelector").val() || [];
	if (xValues.length == 0) {
		<%'部門を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "部門"));
		$("#idBumonSelector").focus();
		return false;
	}
	<%End If %>
	<%'仕入先：必須チェック%>
	xValues = $("#idShiiresakiSelector").val() || [];
	if (xValues.length == 0) {
		<%'仕入先を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "仕入先"));
		$("#idShiiresakiSelector").focus();
		return false;
	}
	<%'科目：必須チェック%>
	xValues = $("#idKamokuSelector").val() || [];
	if (xValues.length == 0) {
		<%'科目を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "科目"));
		$("#idKamokuSelector").focus();
		return false;
	}
	<%'食材分類【】中分類：必須チェック%>
	xValues = $("#idDaiChuBunruiSelector").val() || [];
	if (xValues.length == 0) {
		<%'食材分類を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "食材分類"));
		$("#idDaiChuBunruiSelector").focus();
		return false;
	}
	<%If apblnHaisouPatternDispFlg = True Then %>
	<%'配送ﾊﾟﾀｰﾝ：必須チェック%>
	xValues = $("#idShiiresakiHaisouPatternSelector").val() || [];
	if (xValues.length == 0) {
		<%'配送ﾊﾟﾀｰﾝを選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "配送ﾊﾟﾀｰﾝ"));
		$("#idShiiresakiHaisouPatternSelector").focus();
		return false;
	}
	<%End If %>
	<%'食材コード：コードチェック・範囲チェック%>
	if (!cfValidateIsSyokuzaiCd(frmJyoken.txtCodeFrom, "食材コード(開始)", true)) {
		return false;
	}
	if (!cfValidateLength(frmJyoken.txtCodeFrom, 13)) {
		return false;
	}
	if (!cfValidateIsSyokuzaiCd(frmJyoken.txtCodeTo, "食材コード(終了)", true)) {
		return false;
	}
	if (!cfValidateLength(frmJyoken.txtCodeTo, 13)) {
		return false;
	}
	if (frmJyoken.txtCodeFrom.value != "" && frmJyoken.txtCodeTo.value != "") {
		if (frmJyoken.txtCodeFrom.value > frmJyoken.txtCodeTo.value) {
			alert("範囲指定が誤っています");
			if (!frmJyoken.txtCodeFrom.disabled){
				if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
					setTimeout(function(){$(frmJyoken.txtCodeFrom).focus();}, 600);
				}else{
					$(frmJyoken.txtCodeFrom).focus();
				}
			}
			return false;
		}
	}
	<%'食材名：禁則チェック・長さチェック%>
	if (!cfValidateSQL(frmJyoken.txtName)) {
		return false;
	}
	if (!cfValidateLength(frmJyoken.txtName, 50)) {
		return false;
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeDLFileName
'*	機能概要		: DLパターン変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjChangeDLFileName() {
	var xDLFileName = $("#hidDLFileName_" + $("#selDLPattern").val()).val();
	if (xDLFileName != "") {
		$("#lblDLFileNameDefault").html("(" + xDLFileName + ")");
	} else {
		$("#lblDLFileNameDefault").html("");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeDateType
'*	機能概要		: 対象期間（選択）変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjChangeDateType() {
	if ($("input[name=rdoKikanType]:checked").val() == "1") {
		$("#idKikanArea_T").hide();
	} else {
		$("#idKikanArea_T").show();
	}

}
<%
'************************************************************************
'*	Javascript関数名: afGetWeekdayName_F
'*	機能概要		: 対象期間Fromの曜日取得
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function afGetWeekdayName_F() {
	cfSetWeekdayName_ById("selKikanF_Y","selKikanF_M","selKikanF_D","idKikanF_WeekdayName")
}
<%
'************************************************************************
'*	Javascript関数名: afGetWeekdayName_T
'*	機能概要		: 対象期間Toの曜日取得
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function afGetWeekdayName_T() {
	cfSetWeekdayName_ById("selKikanT_Y","selKikanT_M","selKikanT_D","idKikanT_WeekdayName")
}
<%
'************************************************************************
'*	Javascript関数名: asSetHaisouPattern
'*	機能概要		: 配送パターンセレクトを初期値でセットする
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.2.13 複数便対応 by 森川
'************************************************************************
%>
function asSetHaisouPattern(){
    var xAllLoaded = true;
    <%'仕入先セレクトの読み込み待ち %>
	if ($("#idShiiresakiSelector").attr("disabled")){
        xAllLoaded = false;
	}
    
	<%'配送パターンセレクトの読み込み待ち %>
	if ($("#idShiiresakiHaisouPatternSelector").attr("disabled")){
        xAllLoaded = false;
	}
	
    if (!xAllLoaded) {
        setTimeout('asSetHaisouPattern()',100);
	    return;
    }
    
    ag_idShiiresakiHaisouPatternSelector_SetValue = "<%=apstrHaisouPattern %>";
	ag_idShiiresakiHaisouPatternSelector_InitFlag = true;
	cfLoadSelect_idShiiresakiHaisouPatternSelector();
}
<%
End Sub


'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript_Sub_2
'*	機能概要		: 入荷予定・実績ダウンロード(ダウンロード実行画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Sub asCreateDownloadJavascript_Sub_2()
%>
var apIntervalTimer;
var apAjaxFlag = false;

$(function(){
	apIntervalTimer = setInterval("asjCheckDownloadProcess()", 5000);
	asjCheckDownloadProcess();
	$("#idBackToSelect").hide();
})
<%
'************************************************************************
'*	Javascript関数名: asjCheckDownloadProcess
'*	機能概要		: ダウンロード処理進行のチェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjCheckDownloadProcess() {
	<%'Ajax処理中の場合処理を行わない%>
	if (apAjaxFlag) {
		return;
	}
	apAjaxFlag = true;
	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strSessionID		: "<% = apstrSessionId %>"
		,strCreateDate		: "<% = apstrCreateDate %>"
	}
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#idDownloadFile").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#idDownloadFile").load("../tsf260/download_Check_Ajax.asp", dataMap, function(text, status) {asjCheckDownloadProcess_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckDownloadProcess_CallBack
'*	機能概要		: ダウンロード処理進行のチェック後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
function asjCheckDownloadProcess_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		if ($("#download_Check_Status").val() == "0") {
			<%'処理中 %>
		} else {
			<%'処理終了 %>
			clearInterval(apIntervalTimer);
			$("#status_0").hide();
			$("#status_" + $("#download_Check_Status").val()).show();
			if ($("#download_Check_Status").val() == "100") {
				$("#idTrDownloadFile").show();
			}
			$("#idBackToSelect").show();
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		clearInterval(apIntervalTimer);
		$("#status_0").hide();
		$("#status_999").show();
		$("#idBackToSelect").show();
	} else {
		<%'通信失敗 %>
		clearInterval(apIntervalTimer);
		$("#status_0").hide();
		$("#status_9999").show();
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
		$("#idBackToSelect").show();
	}
	apAjaxFlag = false;
}
<%
End Sub
%>
