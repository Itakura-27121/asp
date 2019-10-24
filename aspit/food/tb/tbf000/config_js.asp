<!-- config_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: config_js.asp
'*  機能概要	: 勤怠ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************
%>

<%
Sub asConfigJavascript()
'************************************************************************
'*  関数名		: Sub asConfigJavascript() 
'*  機能概要	: 設定画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'************************************************************************
	
	Call cfChgNumToStr
	
	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub

%>
<script type="text/javascript">
<!--

<%
Call csFuncChkSQL
Call csFuncChkLength()
%>

$(function(){
	
	// 『表示項目』ラジオ変更時処理
	$("*[name=rdoDispItem1]").click(function(){
		afDispItemChange($(this).val());
	})

    // 初期表示処理実行
    afInitialDisplay();
    
})

// 画面の初期表示処理
function afInitialDisplay() {
	
	//-- 警告ボタン表示制御
	<% if apstrConfig_WarningFlg = 1 then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= apstrConfig_WarningFlg %>);
	<% end if %>
	
	afDispItemChange($("*[name=rdoDispItem1]:checked").val())
}

/*
	表示項目(ﾗｼﾞｵ)による表示項目リストの切替

	**	jFlg	選択の表示項目（0：店舗単位、1：部署単位、2：従業員区分単位）
*/
function afDispItemChange(jFlg){

	//-- 店舗単位
	if (jFlg == 0) {
		//-- 表示項目1
		document.getElementById('selectTenpo1').style.display		= "block";
		document.getElementById('selectBusyo1').style.display		= "none";
		document.getElementById('selectSyainKbn1').style.display	= "none";
		//-- 表示項目2
		document.getElementById('selectTenpo2').style.display		= "block";
		document.getElementById('selectBusyo2').style.display		= "none";
		document.getElementById('selectSyainKbn2').style.display	= "none";
	
	//-- 部署単位
	}else if (jFlg == 1){
		//-- 表示項目1
		document.getElementById('selectTenpo1').style.display		= "none";
		document.getElementById('selectBusyo1').style.display		= "block";
		document.getElementById('selectSyainKbn1').style.display	= "none";
		//-- 表示項目2
		document.getElementById('selectTenpo2').style.display		= "none";
		document.getElementById('selectBusyo2').style.display		= "block";
		document.getElementById('selectSyainKbn2').style.display	= "none";
	
	//-- 従業員区分単位
	}else{
		//-- 表示項目1
		document.getElementById('selectTenpo1').style.display		= "none";
		document.getElementById('selectBusyo1').style.display		= "none";
		document.getElementById('selectSyainKbn1').style.display	= "block";
		//-- 表示項目2
		document.getElementById('selectTenpo2').style.display		= "none";
		document.getElementById('selectBusyo2').style.display		= "none";
		document.getElementById('selectSyainKbn2').style.display	= "block";
	}

	return true;
}



// 基準画像押下時処理
function afOnClickBaseImage(xIdx) {
	$("*[name=hidCurBaseImageIndex]").val(xIdx);
	$("*[name=txtBaseImageSettingName]").val($("*[name=hidImageName" + xIdx + "]").val());
	
	if (xIdx == 1){
		$("#idImgChangeTitle label").html("勤怠実績エラー画像変更");
	}else{
		$("#idImgChangeTitle label").html("労働時間警告画像変更");
	}
	cfOpenPopup("idBaseImageSettingWrapper", 250, 200);
}

// 基準画像設定押下時処理
function afOnClickBaseImageSetting() {
	// 入力チェック
	//-- 禁止文字ﾁｪｯｸ
	csFuncChkSQL($("*[name=txtBaseImageSettingName]")[0]);
	//-- 必須、不正文字ﾁｪｯｸ
	$("*[name=txtBaseImageSettingName]").val(cfCheckFileName($("*[name=txtBaseImageSettingName]").val()));

	if ($("*[name=txtBaseImageSettingName]").val() == "") {
		alert('ファイル名が未入力です');
		$("*[name=txtBaseImageSettingName]").focus();
		return;
	}
	//-- Byteチェック
	if (!csFuncChkLength($("*[name=txtBaseImageSettingName]")[0], 16)) {
		return;
	}
	
	// 入力ファイル名を保存
	$("*[name=hidImageName" + $("*[name=hidCurBaseImageIndex]").val() + "]").val($("*[name=txtBaseImageSettingName]").val());
	cfClosePopup();
}

// 入力リセットボタン押下時処理
function afClickResetButton() {
	// フォーム値のリセット
	frmConfig.reset();
	// 初期表示処理実行
    afInitialDisplay();
}

// 更新ボタン押下時処理
function afClickUpdate() {

	frmConfig.submit();
}



// -->
</script>
<%
End Sub
%>
