<!-- meisaiInsert_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'*  機能概要    : 新規登録レイヤのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	'--------------------------------------------------
	' 新規登録レイヤJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------

	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector_Layer", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_Layer", apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apInsertParameter;
var apSelectChangeCnt;

$(function(){
	<%'ParameterObj取得 '%>
	apInsertParameter = cfCreateParameterObj("frmInsert");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idInsertLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").attr("disabled", true);
		<%' レイヤメッセージDivを非表示 '%>
		$("#idMessageBlock_Insert").hide();
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgInsert":	<%'『登録』（コマンド） '%>
				
				<%'入力値を検証する '%>
				if (!afValidateInput_Insert()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行 '%>
				asInsert();
				break;
				
			case "imgUpdate":	<%'『更新』（コマンド） '%>
				
				<%'入力値を検証する '%>
				if (!afValidateInput_Insert()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行 '%>
				asUpdate();
				break;
				
			case "imgReset_Insert":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize_Insert(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").attr("disabled", false);
	});
	
	
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {		
		if (asCheck_ClosePopup()) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};

	<%'設定単位指定方法 '%>
	$("input[name=intSetteiTaniMethod]").click(asChangeSetteiTaniMethod);
	
	<%If apintWkComType <> CON_TENPO Then%>
		<%'開始時間取得%>
		$("input[name=intSetteiTaniMethod], #idGyotaiSelector_Layer, #idTenpoSelector_Layer").change(asCheck);
	<%Else%>
		<%'開始時間取得%>
		asCheck();
	<%End If%>
	
	<%'▼レイヤ表示初期化処理 ---------------'%>
	asInitialize_Insert(false)
	$("#idGyotaiSelector_Layer, #idTenpoSelector_Layer").change(function(){
		apSelectChangeCnt = apSelectChangeCnt + 1
	
		if(apSelectChangeCnt == 2){
			<%'設定単位変更処理%>
			asChangeSetteiTaniMethod();
			<%'比較用初期表示値%>
			asSyokiDisp();
		}
	});
	<%'▲レイヤ表示初期化処理 ---------------'%>
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asCheck_ClosePopup
'*  機能概要    : 閉じる前の値確認
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asCheck_ClosePopup() {
	
	<%'設定単位%>
	if ($("input[name=intSetteiTaniMethod]:checked").val() !== cfConfirmClosePopup.intSetteiTaniMethod) {
		return true;
	}
	<%'業態名%>
	if (cfConfirmClosePopup.intSetteiTaniMethod == <%=P_CON_GYOTAI_COMMON%>){
		if ($("#idGyotaiSelector_Layer option:selected").val() !== cfConfirmClosePopup.idGyotaiSelector_Layer) {
			return true;
		}
	}
	<%'店舗名%>
	if (cfConfirmClosePopup.intSetteiTaniMethod == <%=P_CON_TENPO_ONLY%>){
		if ($("#idTenpoSelector_Layer option:selected").val() !== cfConfirmClosePopup.idTenpoSelector_Layer) {
			return true;
		}
	}
	<%'パターン略称%>
	if ($("#idPatternRyakuName").val() !== cfConfirmClosePopup.idPatternRyakuName) {
		return true;
	}
	<%'パターン名称%>
	if ($("#idPatternName").val() !== cfConfirmClosePopup.idPatternName) {
		return true;
	}
	<%'ｼﾌﾄ時間(FROM時)%>
	if ($("#idSelPatternTimeFromHour").val() !== cfConfirmClosePopup.idSelPatternTimeFromHour) {
		return true;
	}
	<%'ｼﾌﾄ時間(FROM分)%>
	if ($("#idSelPatternTimeFromMinute").val() !== cfConfirmClosePopup.idSelPatternTimeFromMinute) {
		return true;
	}
	<%'ｼﾌﾄ時間(To時)%>
	if ($("#idSelPatternTimeToHour").val() !== cfConfirmClosePopup.idSelPatternTimeToHour) {
		return true;
	}
	<%'ｼﾌﾄ時間(To分)%>
	if ($("#idSelPatternTimeToMinute").val() !== cfConfirmClosePopup.idSelPatternTimeToMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM1時)%>
	if ($("#idSelShihutoKyukeiTime1FromHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime1FromHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM1分)%>
	if ($("#idSelShihutoKyukeiTime1FromMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime1FromMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To1時)%>
	if ($("#idSelShihutoKyukeiTime1ToHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime1ToHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To1分)%>
	if ($("#idSelShihutoKyukeiTime1ToMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime1ToMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM2時)%>
	if ($("#idSelShihutoKyukeiTime2FromHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime2FromHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM2分)%>
	if ($("#idSelShihutoKyukeiTime2FromMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime2FromMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To2時)%>
	if ($("#idSelShihutoKyukeiTime2ToHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime2ToHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To2分)%>
	if ($("#idSelShihutoKyukeiTime2ToMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime2ToMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM3時)%>
	if ($("#idSelShihutoKyukeiTime3FromHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime3FromHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(FROM3分)%>
	if ($("#idSelShihutoKyukeiTime3FromMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime3FromMinute) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To3時)%>
	if ($("#idSelShihutoKyukeiTime3ToHour").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime3ToHour) {
		return true;
	}
	<%'ｼﾌﾄ休憩時間(To3分)%>
	if ($("#idSelShihutoKyukeiTime3ToMinute").val() !== cfConfirmClosePopup.idSelShihutoKyukeiTime3ToMinute) {
		return true;
	}
	<%'表示順%>
	if ($("#idHyojijun").val() !== cfConfirmClosePopup.idHyojijun) {
		return true;
	}
	<%'表示制御%>
	if ($("#chkHyojiSeigyo:checked").val() !== cfConfirmClosePopup.chkHyojiSeigyo) {
		return true;
	}
	
	return false
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
	apSelectChangeCnt = 0
	
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化 '%>
		frmInsert.reset();
		<%'設定単位変更処理 & 比較用初期表示値%>
		$("#idGyotaiSelector_Layer, #idTenpoSelector_Layer").change()
	}
	
	$("#idMessageBlock_Insert").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeSetteiTaniMethod
'*  機能概要    : 設定単位の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asChangeSetteiTaniMethod() {
	var xSetteiTaniMethod = $("input[name=intSetteiTaniMethod]:checked").val();
	switch (xSetteiTaniMethod) {
	case "<%=P_CON_ALLTENPO_COMMON%>":
		//企業共通
		$("#idGyotaiSelector_Layer").attr("disabled", true);
		$("#idTenpoSelector_Layer").attr("disabled", true);
		$("#TenpoSearchlbl").removeClass("TenpoSearchAreaOpenerSecond");
		break;
	case "<%=P_CON_GYOTAI_COMMON%>":
		//業態共通
		$("#idGyotaiSelector_Layer").attr("disabled", false);
		$("#idTenpoSelector_Layer").attr("disabled", true);
		$("#TenpoSearchlbl").removeClass("TenpoSearchAreaOpenerSecond");
		break;
	case "<%=P_CON_TENPO_ONLY%>":
		//店舗個別
		$("#idGyotaiSelector_Layer").attr("disabled", true);
		$("#idTenpoSelector_Layer").attr("disabled", false);
		$("#TenpoSearchlbl").addClass("TenpoSearchAreaOpenerSecond");
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asSyokiDisp
'*  機能概要    : 初期表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asSyokiDisp() {
	cfConfirmClosePopup.intSetteiTaniMethod = $("input[name=intSetteiTaniMethod]:checked").val();
	cfConfirmClosePopup.idGyotaiSelector_Layer = $("#idGyotaiSelector_Layer option:selected").val();
	cfConfirmClosePopup.idTenpoSelector_Layer = $("#idTenpoSelector_Layer option:selected").val();
	cfConfirmClosePopup.idPatternRyakuName = $("#idPatternRyakuName").val();
	cfConfirmClosePopup.idPatternName = $("#idPatternName").val();
	cfConfirmClosePopup.idSelPatternTimeFromHour = $("#idSelPatternTimeFromHour").val();
	cfConfirmClosePopup.idSelPatternTimeFromMinute = $("#idSelPatternTimeFromMinute").val();
	cfConfirmClosePopup.idSelPatternTimeToHour = $("#idSelPatternTimeToHour").val();
	cfConfirmClosePopup.idSelPatternTimeToMinute = $("#idSelPatternTimeToMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime1FromHour = $("#idSelShihutoKyukeiTime1FromHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime1FromMinute = $("#idSelShihutoKyukeiTime1FromMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime1ToHour = $("#idSelShihutoKyukeiTime1ToHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime1ToMinute = $("#idSelShihutoKyukeiTime1ToMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime2FromHour = $("#idSelShihutoKyukeiTime2FromHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime2FromMinute = $("#idSelShihutoKyukeiTime2FromMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime2ToHour = $("#idSelShihutoKyukeiTime2ToHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime2ToMinute = $("#idSelShihutoKyukeiTime2ToMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime3FromHour = $("#idSelShihutoKyukeiTime3FromHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime3FromMinute = $("#idSelShihutoKyukeiTime3FromMinute").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime3ToHour = $("#idSelShihutoKyukeiTime3ToHour").val();
	cfConfirmClosePopup.idSelShihutoKyukeiTime3ToMinute = $("#idSelShihutoKyukeiTime3ToMinute").val();
	cfConfirmClosePopup.idHyojijun = $("#idHyojijun").val();
	cfConfirmClosePopup.chkHyojiSeigyo = $("#chkHyojiSeigyo:checked").val();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afValidateInput_Insert() {
	
	<%'ﾊﾟﾀｰﾝ略称：禁則チェック・ブランクチェック・全角文字数チェック(2) '%>
	$xObj = $("#idPatternRyakuName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateIsBlank_jQueryObj($xObj,"ﾊﾟﾀｰﾝ略称")) {
		return false;
	}
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 2)) {
		return false;
	}
	
	<%'ﾊﾟﾀｰﾝ名称：禁則チェック・ブランクチェック・全角文字数チェック(30) '%>
	$xObj = $("#idPatternName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateIsBlank_jQueryObj($xObj,"ﾊﾟﾀｰﾝ名称")) {
		return false;
	}
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
		return false;
	}

	<%'ｼﾌﾄ時間・ｼﾌﾄ休憩時間妥当性チェック%>	
	if(!(afRestChk())){
		return false;
	}
	
	
	<%'表示順：数値チェック(8,0) '%>
	$xObj = $("#idHyojijun");
	if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
		return false;
	}
	<%'表示順：マイナスチェック'%>
	if (!cfValidateMinus_jQueryObj($xObj, 8, 0)) {
		return false;
	}

	return true;
}


<%
'************************************************************************
'*  JS関数名    : afRestChk
'*  機能概要    : 入力項目妥当性ﾁｪｯｸ(ｼﾌﾄ時間・ｼﾌﾄ休憩時間)
'*  引数        : 
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afRestChk(){
	
	if($("#idSelPatternTimeFromHour").val()== "" && $("#idSelPatternTimeFromMinute").val()== ""){
		$("#strShihutoTime_F").val("")
	}else{
		$("#strShihutoTime_F").val($("#idSelPatternTimeFromHour").val() + ":" + $("#idSelPatternTimeFromMinute").val())
	}
	if($("#idSelPatternTimeToHour").val() == "" && $("#idSelPatternTimeToMinute").val() == ""){
		$("#strShihutoTime_T").val("")
	}else{
		$("#strShihutoTime_T").val($("#idSelPatternTimeToHour").val() + ":" + $("#idSelPatternTimeToMinute").val())
	}
	if( $("#idSelShihutoKyukeiTime1FromHour").val() == "" &&  $("#idSelShihutoKyukeiTime1FromMinute").val() == ""){
		$("#strShihutoRestTime1_F").val("")
	}else{
		$("#strShihutoRestTime1_F").val( $("#idSelShihutoKyukeiTime1FromHour").val() + ":" + $("#idSelShihutoKyukeiTime1FromMinute").val())
	}
	if($("#idSelShihutoKyukeiTime1ToHour").val() == "" && $("#idSelShihutoKyukeiTime1ToMinute").val() == ""){
		$("#strShihutoRestTime1_T").val("")
	}else{
		$("#strShihutoRestTime1_T").val($("#idSelShihutoKyukeiTime1ToHour").val() + ":" + $("#idSelShihutoKyukeiTime1ToMinute").val())
	}
	if( $("#idSelShihutoKyukeiTime2FromHour").val() == "" &&  $("#idSelShihutoKyukeiTime2FromMinute").val() == ""){
		$("#strShihutoRestTime2_F").val("")
	}else{
		$("#strShihutoRestTime2_F").val( $("#idSelShihutoKyukeiTime2FromHour").val() + ":" + $("#idSelShihutoKyukeiTime2FromMinute").val())
	}
	if($("#idSelShihutoKyukeiTime2ToHour").val() == "" &&  $("#idSelShihutoKyukeiTime2ToMinute").val() == ""){
		$("#strShihutoRestTime2_T").val("")
	}else{
		$("#strShihutoRestTime2_T").val($("#idSelShihutoKyukeiTime2ToHour").val() + ":" + $("#idSelShihutoKyukeiTime2ToMinute").val())
	}
	if( $("#idSelShihutoKyukeiTime3FromHour").val() == "" &&  $("#idSelShihutoKyukeiTime3FromMinute").val()== ""){
		$("#strShihutoRestTime3_F").val("")
	}else{
		$("#strShihutoRestTime3_F").val( $("#idSelShihutoKyukeiTime3FromHour").val() + ":" + $("#idSelShihutoKyukeiTime3FromMinute").val())
	}
	if($("#idSelShihutoKyukeiTime3ToHour").val() == "" && $("#idSelShihutoKyukeiTime3ToMinute").val() == ""){
		$("#strShihutoRestTime3_T").val("")
	}else{
		$("#strShihutoRestTime3_T").val($("#idSelShihutoKyukeiTime3ToHour").val() + ":" + $("#idSelShihutoKyukeiTime3ToMinute").val())
	}

	var $xStrObj;
	var $xINTimeObj	= $("#strShihutoTime_F");
	var $xOUTTimeObj = $("#strShihutoTime_T");
	var $xShiftTime	= $("#hidstrKaishiTime").val();

	//-- ■出退勤時間
	//-- 出勤の場合
	if ($xINTimeObj.val() == "" || $xOUTTimeObj.val() == "") {
		//-- 必須ﾁｪｯｸ
		alert('<%= MSG_ERR_TIMEINPUT%>');
		if ($xINTimeObj.val() == "" ) {
			$xINTimeObj.focus();
		}else{
			$xOUTTimeObj.focus();
		}
		return false;
	}

	//-- シフト開始時間を跨いでないかチェック
	if (afCheckShiftStartOver($xINTimeObj.val(), $xOUTTimeObj.val(), $xShiftTime)==false){
		var xMsg = '<% = MSG_ERR_TIMESETHANI%>'
		alert(xMsg.replace("{0}",$xShiftTime));
		$xINTimeObj.focus();
		return false;
	}

	var xMaxTrRow = 3
	var xTrRow;
	var xJissekiFlg = false;
	var $xSTimeObj;
	var $xETimeObj;
	var $xSTime_bkObj;
	var $xETime_bkObj;
	var xBreakTimeCnt = 0;
	
	//-- ■休憩時間
	//-- 休憩入力不可でなければﾁｪｯｸ	
		//実績が入力されているか判別＆入力必須ﾁｪｯｸ
		for (xTrRow = 1; xTrRow <= xMaxTrRow; xTrRow++){
			$xSTimeObj = $('#strShihutoRestTime' + xTrRow + '_F');
			$xETimeObj = $('#strShihutoRestTime' + xTrRow + '_T');

			if ($xSTimeObj.length){
				//textboxの場合
				if ($xSTimeObj.val() != '' && $xETimeObj.val() != '') {
					//FromTo入力済
					if ($xSTimeObj.val().length != '5'){
						alert('<%= MSG_ERR_TIMEINPUT%>');
						$xSTimeObj.focus();
						return false;
					}else if ($xETimeObj.val().length != '5'){
						alert('<%= MSG_ERR_TIMEINPUT%>');
						$xETimeObj.focus();
						return false;
					}
					
				}else if ($xSTimeObj.val() == '' && $xETimeObj.val() == ''){
					//FromTo未入力
				}else{
					//片方のみ入力
					alert('<%= MSG_ERR_TIMEINPUT%>');
					if ($xSTimeObj.val() == ''){
						$xSTimeObj.focus();
					}else{
						$xETimeObj.focus();
					}
					return false;
				}
				if ($xSTimeObj.val() != ''){
					//入力されている
					xJissekiFlg = true;

					if (afCheckShiftStartOver($xSTimeObj.val(), $xETimeObj.val(), $xShiftTime)==false){
						var xMsg = '<% = MSG_ERR_TIMESETHANI%>'
						alert(xMsg.replace("{0}",$xShiftTime));
						$xSTimeObj.focus();
						return false;
					}

					//-- ■範囲ﾁｪｯｸ
					var $xShiftTime2	= Number($xShiftTime + "00");
					var $xWKINTime	= Number(($xINTimeObj.val()).substr(0, 2) + ($xINTimeObj.val()).substr(3));
					var $xWKOUTTime	= Number(($xOUTTimeObj.val()).substr(0, 2) + ($xOUTTimeObj.val()).substr(3));
					var $xWKBreakS	= Number(($xSTimeObj.val()).substr(0, 2) + ($xSTimeObj.val()).substr(3));
					var $xWKBreakE	= Number(($xETimeObj.val()).substr(0, 2) + ($xETimeObj.val()).substr(3));
					
					//-- ｼﾌﾄ開始時間を考慮
					if ($xShiftTime2 > $xWKINTime){$xWKINTime	= $xWKINTime	+ 2400;}
					if ($xShiftTime2 >= $xWKOUTTime){$xWKOUTTime	= $xWKOUTTime	+ 2400;}
					if ($xShiftTime2 > $xWKBreakS){$xWKBreakS	= $xWKBreakS	+ 2400;}
					if ($xShiftTime2 >= $xWKBreakE){$xWKBreakE	= $xWKBreakE	+ 2400;}
					
					//-- ﾁｪｯｸ
					if (!($xWKINTime < $xWKBreakS && $xWKOUTTime > $xWKBreakE)){
						alert("<%= MSG_ERR_SYUTAIKIN%>");
						$xSTimeObj.focus();
						return false;
					}

					
					//休憩時間が重複していないかチェック
					if ($xSTimeObj.val() == $xETimeObj.val()){
						//開始時間 = 終了時間 の場合、24時間と見なすため必ずエラー
							alert('<% = MSG_ERR_JUHUKU%>');
							$xSTimeObj.focus();
						return false;
					}
					
					// 休憩時間入力ｶｳﾝﾄ
					xBreakTimeCnt = xBreakTimeCnt + 1;
				}
			}

			if (xTrRow > 1){

				if ($xSTimeObj.val() != "" && $xETimeObj.val() != ""){

					if ($xSTime_bkObj.val() == "" && $xETime_bkObj.val() == ""){
						alert('<% = MSG_ERR_RESTTIME_INPURNUM%>');
						$xSTimeObj.focus();
						return false;
					}
					
					// 休憩～休憩でｼﾌﾄ開始時間を跨いでないかﾁｪｯｸ
					if (afCheckShiftStartOver($xETime_bkObj.val(), $xSTimeObj.val(), $xShiftTime)==false){
						alert('<% = MSG_ERR_RESTTIME_INPURNUM%>');
						$xSTimeObj.focus();
						return false;
					}

					if (afInTime2($xINTimeObj.val(),$xOUTTimeObj.val(),$xSTime_bkObj.val(),$xETime_bkObj.val(),$xSTimeObj.val(),$xETimeObj.val()) == false){
						alert('<% = MSG_ERR_INPURNUM_CHECK%>');
						$xSTimeObj.focus();
						return false;
					}
				}
			}
			$xSTime_bkObj = $xSTimeObj;
			$xETime_bkObj = $xETimeObj;
		}

		// 24時間ﾁｪｯｸ
		// -- 休憩の入力が無く24時間ｼﾌﾄとなる場合
		if (xBreakTimeCnt == 0){
			if ($xINTimeObj.val() != "" || $xOUTTimeObj.val() != ""){
				if ($xINTimeObj.val() == $xOUTTimeObj.val()){
					if (confirm("<% = MSG_ERR_24TIME_UPDATE%>")==false){
						$xINTimeObj.focus();
						return false;
					}
				}
			}
		}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : afCheckShiftStartOver
'*  機能概要    : ｼﾌﾄ開始時間をまたいでないかのﾁｪｯｸ処理
'*  引数        : vStartValue：開始時間、 vEndValue：終了時間、vStartTime：シフト開始時間
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afCheckShiftStartOver(vStartValue,vEndValue,vStartTime){

	if (vStartValue != '' && vEndValue != '' && vStartTime != ''){

		var jStart = afFormatTimeToMinute(vStartValue);
		var jEnd   = afFormatTimeToMinute(vEndValue);
		var jTime  = afFormatTimeToMinute(vStartTime);

		if (jStart < jEnd){
			if (jStart < jTime && jTime < jEnd){return false;}
		}else{
			var jDefault = afFormatTimeToMinute('23:59');
			if (jStart < jTime && jTime < jDefault){return false;}
			if (0 <= jTime && jTime < jEnd){return false;}
		}
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : afFormatTimeToMinute
'*  機能概要    : HH:MMを○分に変換
'*  引数        : vTime :時間（HH:MM形式であること）
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afFormatTimeToMinute(vTime){

	var jHour    = vTime.substr(0, 2);
	var jMinutes = vTime.substr(3, 2);
	var jReturn  = Number(jHour) * 60 + Number(jMinutes);
	
	return jReturn
}
<%
'************************************************************************
'*  JS関数名    : afInTime
'*  機能概要    : 時間の重複ﾁｪｯｸ(ｼﾌﾄ時間・ｼﾌﾄ休憩時間)
'*  引数        : xOutTime_Fr：出勤時間,xOutTime_To：退勤時間,
'*              : xInTime_Fr：休憩開始時間,xInTime_To：休憩終了時間
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>

function afInTime(xOutTime_Fr,xOutTime_To,xInTime_Fr,xInTime_To){	
	var HH;
	HH = 0;
	
	//出勤時間 > 退勤時間
	if (xOutTime_Fr > xOutTime_To){
		
		//退勤時間に24時間加算
		HH = Number(xOutTime_To.substr(0,2)) + 24;
		xOutTime_To = String(HH) + xOutTime_To.substr(2,3);
		
		//休憩開始時間 > 休憩終了時間
		if (xInTime_Fr > xInTime_To){
		
			//休憩終了時間に24時間加算
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
					
		}
		else {
		
			//休憩終了時間 < 出勤時間
			if (xInTime_To < xOutTime_Fr){
				
				//休憩開始時間24時間加算
				HH = Number(xInTime_Fr.substr(0,2)) + 24;
				xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
				
				//休憩終了時間に24時間加算
				HH = Number(xInTime_To.substr(0,2)) + 24;
				xInTime_To = String(HH) + xInTime_To.substr(2,3);
			}
			
		}
	}
	
	//出勤時間<=休憩開始時間<=休憩終了時間<=退勤時間
	if ((xInTime_Fr <= xInTime_To) && (xOutTime_Fr <= xInTime_Fr) && (xInTime_To <= xOutTime_To)){
		return true;
	}			
	else {
		return false;
	}
	
}

<%
'************************************************************************
'*  JS関数名    : 休憩時間の重複ﾁｪｯｸ
'*  機能概要    : 休憩時間の重複ﾁｪｯｸ(ｼﾌﾄ休憩時間)
'*  引数        : xStartTime_Fr：休憩開始時間①,xEndTime_To：休憩終了時間①,
'*              : xOutTime_Fr：休憩開始時間②,xOutTime_To：休憩終了時間②,
'*              : xInTime_Fr：休憩開始時間③,xInTime_To：休憩終了時間③
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>

function afInTime2(xStartTime_Fr,xEndTime_To,xOutTime_Fr,xOutTime_To,xInTime_Fr,xInTime_To){	
	var HH;
	HH = 0;	

	if (xOutTime_Fr == xOutTime_To || xInTime_Fr == xInTime_To){
		//休憩開始時間 = 休憩終了時間 の場合、24時間と見なすため必ずエラー
		return false;
	}

	// ﾁｪｯｸ処理（0時跨ぎの場合、24時間足してﾁｪｯｸ実行）
	if (xStartTime_Fr >= xEndTime_To) {
	// -- ｼﾌﾄ時間開始～終了が0時跨ぎの場合

		// -- 休憩時間①が0時跨ぎの場合、休憩終了時間①・休憩開始時間②・休憩終了時間②に24時間足す
		if (xOutTime_Fr > xOutTime_To) {
			HH = Number(xOutTime_To.substr(0,2)) + 24;
			xOutTime_To = String(HH) + xOutTime_To.substr(2,3);
			HH = Number(xInTime_Fr.substr(0,2)) + 24;
			xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
		}
		// -- 休憩終了時間①～休憩開始時間②が0時跨ぎの場合、休憩開始時間②・休憩終了時間②に24時間足す
		if (xOutTime_To > xInTime_Fr) {
			HH = Number(xInTime_Fr.substr(0,2)) + 24;
			xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
		}			
		// -- 休憩開始時間②～休憩終了時間②が0時跨ぎの場合、休憩終了時間②に24時間足す
		if (xInTime_Fr > xInTime_To) {
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
		}			
	}

	//休憩開始①<=休憩終了①<=休憩開始②<=休憩終了②であればﾁｪｯｸOK	
	if ((xOutTime_Fr <= xOutTime_To) && (xOutTime_To <= xInTime_Fr) && (xInTime_Fr <= xInTime_To)){
		return true;
	}else {
		return false;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asInsert
'*  機能概要    : 登録処理（新規登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asInsert() {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	xDataMap["strSourceId"] = "btnInsert";
	xDataMap["intOpenLayer"] = $("#hidOpenLayer").val();
	asDebugShowMap(xDataMap, "asInsert");
	
	$("#idInsertLayerMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_Insert").load
		(  "../tmff10/meisaiInsert_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Insert_CallBack(text, status);}
		);
}


<%'
'************************************************************************
'*  JS関数名    : asUpdate
'*  機能概要    : 更新処理（更新レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asUpdate() {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
		
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	xDataMap["strSourceId"] = "btnUpdate";
	xDataMap["intOpenLayer"] = $("#hidOpenLayer").val();
	asDebugShowMap(xDataMap, "asUpdate");
	
	$("#idInsertLayerMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_Insert").load
		(  "../tmff10/meisaiInsert_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Insert_CallBack(text, status);}
		);
}

function asUpdate_Insert_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.blnInsertFinished) {
				<%' レイヤ内Divをクリア '%>
				asConsoleLog("レイヤ内Divをクリア");
				$("#divInsert").html("");
				cfConfirmClosePopup = function() {return true};
			}
			afShowMessage_Insert(xResult.strResultMessage);
			if(xResult.intOpenLayer != 0){
				asReDisplay();
			}
		} catch (e) {
			afShowMessage_Insert("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage_Insert("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsert").html(text);
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asCheck
'*  機能概要    : 開始時間取得
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asCheck() {
	<%' ajaxWait画像を表示 '%>
	//asConsoleLog("ajaxWait画像を表示");
	//afAjaxWaitShow()
	
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	xDataMap["strSourceId"] = "KaishiTimeCheck";
	asDebugShowMap(xDataMap, "asCheck");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_Insert").load
		(  "../tmff10/meisaiInsert_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asCheck_Insert_CallBack(text, status);}
		);
}

function asCheck_Insert_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.blnInsertFinished) {
				<%' レイヤ内Divをクリア '%>
				asConsoleLog("レイヤ内Divをクリア");
				$("#divInsert").html("");
			}
			$("#hidstrKaishiTime").val(xResult.strKaishiTime)
		} catch (e) {
			afShowMessage_Insert("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage_Insert("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsert").html(text);
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	//afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function afShowMessage_Insert(vMessage) {
	$("#spanMessage_Insert").html(vMessage);
	$("#idMessageBlock_Insert").show();
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
%>
function asReDisplay() {

	$("#hidCurrentPage").val($("#intCurrentPage").val());
	if($("#hidMaxPage").val() == 1){
		$("#hidPageHoukou").val(0);
		$("#hidRcdNumber").val(0);
	}else{
		$("#hidPageHoukou").val(1);
		$("#hidRcdNumber").val(($("#intMeisaiDisplayCount").val() - 0) * ($("#intCurrentPage").val() - 2));
	}
	
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
	xDataMap["intCurrentPage"] = $("#hidCurrentPage").val();
	xDataMap["intPageHoukou"] = $("#hidPageHoukou").val();
	xDataMap["intRcdNumber"] = $("#hidRcdNumber").val();
	xDataMap["strSourceId"] = $("#strSourceId").val();
	
	xDataMap["blnAllTenpoCommon"]    = xDataMap["hidblnAllTenpoCommon"];
	xDataMap["blnGyoutaiCommon"]     = xDataMap["hidblnGyoutaiCommon"];
	xDataMap["blnTenpoOnly"]         = xDataMap["hidblnTenpoOnly"];
	xDataMap["idTenpoSelector"]      = xDataMap["hididTenpoSelector"];
	xDataMap["idGyotaiSelector"]     = xDataMap["hididGyotaiSelector"];
	xDataMap["strPatternName"]       = xDataMap["hidstrPatternName"];
	xDataMap["intPatternNameMethod"] = xDataMap["hidintPatternNameMethod"];
	xDataMap["intHyojiSeigyoMethod"] = xDataMap["hidintHyojiSeigyoMethod"];

	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmff10/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

// -->
</script>
<%
End Sub
%>
