<!-- configWarningDetails_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetails_js.asp
'*  機能概要	: 勤怠ポータル（警告詳細設定）
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
%>

<%
Sub asConfigWarningDetailsJavascript()
'************************************************************************
'*  関数名		: Sub asConfigWarningDetailsJavascript() 
'*  機能概要	: 警告詳細設定画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*              : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************

	' 労働時間レイヤーJavascript読み込み
	Call asCreateJavascriptHtml_WorkTime

	'共通のJavascriptを読み込み
	Call csSetCookie()
	Call csGetCookie()
%>
<script type="text/javascript">
<!--

<%
Call csFuncIsBlank()
Call csFuncIsCode()
Call csFuncToHankaku()
Call csFuncChkLength()
Call csFuncIsNumeric2()
%>

$(function(){

	//-- テキスト空白の場合
	$(".txtValue").change(function(){
		if ($(this).val() == "") {
			$(this).val([0]);
		}
	});
	
    //-- 企業設定選択時
	$("#intSettei_<%=P_CON_KIGYOKIHON%>").click(function(){
   		$(".line_patterncd").css("display","none");
   		$(".line_kigyoset").css("display","block");
	});
	
	//-- パターンCD設定選択時
	$("#intSettei_<%=P_CON_PATTERN%>").click(function(){
		$(".line_patterncd").css("display","block");
   		$(".line_kigyoset").css("display","none");
	});
	
    //-- 初期表示処理実行
    afInitialDisplay();
})

/*
	画面の初期表示処理
*/	
function afInitialDisplay() {
	
	//-- 警告条件設定ボタン表示制御
	<% if Trim(CStr(request("hidConfig_WarningFlg"))) = "1" then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>);
	<% end if %>
	
	//-- 削除ボタン表示制御
	if (<%= apintConfigFlg %> == 0) {
		$("#imgDelete").toggle(false)
	}
	
	//-- 全ボタン表示制御(警告詳細選択から遷移時)
	if (<%= apintWarningDetailsSelectFlg%> =="1") {
		$("#imgConfigBase").toggle(false)
		$("#imgConfigSecurity").toggle(false)
		$("#imgConfigWarning").toggle(false)
		$("#imgConfigWarningDetails").toggle(false)
		$("#imgConfigWarningDetailsSelect").toggle(false)
	}
	
	<%If apintKigyoSetFlg = 0 And apintConfigFlg = 0 Then%>
		//-- Cookie読込
		asjLoadCookie();
	<%ElseIf apintConfigFlg = 0 Then%>
		$(".line_patterncd").css("display","block");
   		$(".line_kigyoset").css("display","none");
   	<%Else%>
   		if($("input[name=hidPatternCd_Warn]").val() == "0"){
   			$(".line_patterncd").css("display","none");
   			$(".line_kigyoset").css("display","block");
   		}else{
   			$(".line_patterncd").css("display","block");
   			$(".line_kigyoset").css("display","none");
   		}
   	<%End If%>
}

/*
	入力リセットボタン押下時処理
*/
function afClickResetButton() {
	// フォーム値のリセット
	idfrmConfigWaningDetails.reset();
	//-- 初期表示処理実行
    afInitialDisplay();
}

/*
	更新ボタン押下時処理
*/
function afClickUpdate() {

	// チェック実行
	if (afInputCheckWarningDetails() == true) {
		
		
		<%If apintKigyoSetFlg = 0 And apintConfigFlg = 0 Then%>
			//クッキー保存
			asjSetCookie();
			
			//企業基本設定チェック
			if($("input[name=intSettei]:checked").val() == "<% = P_CON_KIGYOKIHON%>"){
				$("input[name=hidPatternCd_Warn]").val("0")
			}
		<%End If%>
		
		<%If apintConfigFlg = 0 Then%>
			$("#hidSubPhase").val(2);	//-- 処理ﾌｪｰｽﾞ（新規登録処理）
		<%Else%>
			$("#hidSubPhase").val(0);	//-- 処理ﾌｪｰｽﾞ（更新処理）
		<%End If%>
		idfrmConfigWaningDetails.submit();
	}
}

/*
	削除ボタン押下時処理
*/
function afClickDelete() {

	if (confirm(MSG_COMF004)==false){
		return false;
	}
	
	$("#hidSubPhase").val(1);	//-- 処理ﾌｪｰｽﾞ（削除処理）

	idfrmConfigWaningDetails.submit();
}

/*
	入力チェック
*/
function afInputCheckWarningDetails() {

var jMaxlength;

	
	<%If apintConfigFlg = 0 Then '新規作成%>
		//パターンCDチェック
		if($("input[name=intSettei]:checked").val() == "<% = P_CON_PATTERN%>" || $("#hidKigyoSetFlg").val() != "0"){
			if (!csFuncIsBlank($("#hidPatternCd_Warn")[0],'パターンCD')) {return false;}	// ブランクチェック
			if (!csFuncIsCode($("#hidPatternCd_Warn")[0])) {return false;}					// コードチェック
			if (!csFuncIsNumeric2($("#hidPatternCd_Warn")[0], 4, 0)) {return false;}	// 数値、小数点以下チェック
		}
	<%End If%>

	//パターン名称チェック
	if (!csFuncIsBlank($("#hidPatternName_Warn")[0],'パターン名称')) {return false;}	// ブランクチェック
	if (!csFuncChkLength($("#hidPatternName_Warn")[0],50)) {return false;}				// 桁数チェック

	// 各設定値のﾁｪｯｸ
	for (var i=0; i<=<%= P_CON_WARNINGDETAILS_MAX %>; i=i+1){
		
		if (i==0 || i==3 || i==8 || i==11 || i==16 || i==19 || i==24 || i==26 || i==28){
			jMaxlength = 2
		}else if (i==33 || i==34 || i==35 || i==36 || i==40 || i==41 || i==42 || i==43){
			jMaxlength = 4
		}else{
			jMaxlength = 3
		}

		if (csFuncToHankaku($("#txtValue_" + i)[0]) == false) {return false;}					// 全角⇒半角
		if (csFuncIsNumeric2($("#txtValue_" + i)[0], jMaxlength, 0) == false) {return false;}	// 数値、小数点以下チェック
		if (csFuncChkLength($("#txtValue_" + i)[0], jMaxlength) == false) {return false;}		// 最大桁数
		if (parseInt($("#txtValue_" + i).val()) < 0) {											// 正数チェック
			alert(MSG_ERR003_1);
			$("#txtValue_" + i).focus();
			return false;
		}
	}
	// チェックOK
	return true;
}

/*
	Cookie保存
*/
function asjSetCookie(){
	csSetCookie("tbf000Settei", $("input[name=intSettei]:checked").val());	//設定
}

/*
	Cookie読込
*/
function asjLoadCookie(){
	var xValue;
	
	//企業基本設定/パターン設定(ラジオボタン)	
	xValue = csGetCookie("tbf000Settei");
	if (xValue == "" || xValue == "undefined") {
		xValue = "<% = P_CON_KIGYOKIHON%>";
	}
	$("#intSettei_" + xValue).click();
}

/**
 *機能概要：設定パターン検索画面の選択処理
 *
 * @param xKigyoCd		企業CD
 * @param xPatternCD	ﾊﾟﾀｰﾝCD
 * @param xName			名称
 * @param xSearchMode	表示モード
 * @param xShoriMode	処理モード(0:新規作成、1:更新)
 */
function asjChoicePattern(xKigyoCd, xPatternCD, xName, xSearchMode, xShoriMode) {

	$("#hidDispMode").val(xSearchMode);
	$("#hidKigyoCd").val(xKigyoCd);
	$("#hidPatternCD").val(xPatternCD);
	$("#hidName").val(xName);
	$("#hidShoriMode").val(xShoriMode);

	frmReload.submit()
}

/*
 機能概要：労働時間設定を行う
 */
function afPopupSetWorkTime() {

	// 明細Divをクリア
	$("#idSetWorkTimeLayerKensaku").html("");
	$("#idSetWorkTimeLayer").hide();
	// Wait画像表示
	$("#Ajax_divWait").show();
	// Ajax実行
	$.ajaxSetup({timeout:100000, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  intHenkeiWork     : "<%= apintHenkeiWork %>"
		, strYearStartDate	: "<%= apstrYearStartDate %>"
		, strCreateDate		: "<%= apstrCreateDate %>"
		, intPatternCD		: $("#hidPatternCd_Warn_Syokichi").val()
		, intPortal_ErrorCd : "<%= apintPortal_ErrorCd %>"
		, intPortal_FcMode	 : "<%= apintPortal_FcMode %>"
		, strPortal_SessionID : "<%= apstrPortal_SessionID %>"
		, intWarningDetailsSelectFlg : "<%= apintWarningDetailsSelectFlg %>"
	}

	$("#idSetWorkTimeLayerKensaku").load
		(  "../tbf000/configWarningDetails_layer.asp"
		  , xDataMap
		  , function(text, status) {afPopupSetWorkTime_CallBack(text, status);}
		);
}

function afPopupSetWorkTime_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		if($("#hidintResultCode").val()== "<%=SQL_SUCCESS%>"){
			// レイヤーを表示
			afShowLayer("idSetWorkTimeLayer");

		}else{
			// 通信失敗
			alert(MSG_ERR010);
		}
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
}


/*
	レイヤーを表示する
    引数: vLayerId : レイヤーのID
*/
function afShowLayer(vLayerId) {
	cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
// -->
</script>
<%
End Sub
%>
