<!-- configSecurity_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configSecurity_js.asp
'*  機能概要	: 勤怠ポータル（環境設定（基本））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'************************************************************************
%>

<%
Sub asConfigSecurityJavascript()
'************************************************************************
'*  関数名		: Sub asConfigSecurityJavascript() 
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

	'SQL文チェック
	Call csFuncChkSQL
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength
	'全角チェック
	Call csFuncChkZenkaku
	'全角文字から半角文字へ変換
	Call csFuncToHankaku

%>

$(function(){

	afInitialDisplay();
})

// 画面の初期表示処理
function afInitialDisplay() {

var jFlg = $("#hidDefaultFncConfig").val();
	
	if (jFlg == 0){
		//-- 機能設定（個別設定）のdisable制御
		$("#rdoFncConfig_1").attr("disabled", "disabled");
	}else{
		//-- 設定ﾁｪｯｸのdisable制御
		afjFncConfigDisabledCtrl(jFlg);
    }

    //-- 店舗選択で選択店舗ﾃﾞｰﾀがない場合、店舗共通を表示
    <% if apintTenpoNoDataFlg = 1 then %>
		$("input[name=rdoFncConfig]").val([0]);
		afjChangeFncConfig(0);
    <% end if %>
    
	//-- 警告ボタン表示制御
	<% if Trim(CStr(request("hidConfig_WarningFlg"))) = "1" then %>
		$("#imgConfigWarning").toggle(true)
		$("#imgConfigWarningDetails").toggle(true)
		$("#imgConfigWarningDetailsSelect").toggle(true)
		$("#hidConfig_WarningFlg").val(<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>);
	<% end if %>
    
}

/*
	機能設定ﾁｪｯｸﾎﾞｯｸｽ変更時、hidden項目の値を更新
	
	***	jIdx	ｲﾝﾃﾞｯｸｽ
*/
function afjChangeCheck(jIdx) {

var jVal;
	
	if ($("#chkConfig_" + jIdx).attr('checked') == true){
		jVal = 1;
	}else{
		jVal = 0;
	}
	
	//-- hidden値を更新
	if ($("input[name=rdoFncConfig]:checked").val() == 0){
		//-- 店舗共通
		$("#hidchkConfig0_" + jIdx).val(jVal);
	}else{
		//-- 個別設定
		$("#hidchkConfig1_" + jIdx).val(jVal);
	}
}

/*
	機能設定ラベル変更時、設定のﾁｪｯｸ切替

	***	jVal	0：店舗共通、1：個別設定
*/
function afjChangeFncConfig(jVal) {

var jIdx;
var jMaxCnt = $("#hidArrayMaxCnt").val();
var jObj;

//alert(jVal+" ⇒　0：店舗共通、1：個別設定")
	
	for ( jIdx = 0; jIdx <= jMaxCnt; jIdx ++){
			
		jObj = $("#hidchkConfig" + jVal + "_" + jIdx);

		//-- 対象行の1列目
		if (jObj.val() == 0){
		　$("#chkConfig_" + jIdx).attr('checked', false);
		}else{
		　$("#chkConfig_" + jIdx).attr('checked', true);
		}
	}
	
	if ($("#hidDefaultFncConfig").val() != 0){
		//-- disable制御
		afjFncConfigDisabledCtrl(jVal);
	}
}

/*
	機能設定ラベル変更時、設定ﾁｪｯｸのdisable制御

	***	jVal	0：店舗共通、1：個別設定
*/
function afjFncConfigDisabledCtrl(jVal) {

	if (jVal == 0){
		//--  店舗共通
		$("input[name=chkConfig]").attr("disabled", "disabled");
	}else{
		//--  個別設定
		$("input[name=chkConfig]").removeAttr("disabled");
	}
	
}

// 入力リセットボタン押下時処理
function afClickResetButton() {
	// フォーム値のリセット
	frmConfigSecurity.reset();
	afInitialDisplay();

}

// 更新ボタン押下時処理
function afClickUpdate() {

	// チェック実行
	if (afInputCheckSecurity() == true) {
	
		//-- 機能チェックありの件数セット
		$("#hidChkCount").val([$("input:[name=chkConfig]checked").length]);
		frmConfigSecurity.submit();
	}
}

// 入力チェック
function afInputCheckSecurity() {

	// -- パスワード
	if (csFuncToHankaku($("*[name=txtPassword]")[0]) == false) {return false;}			// 全角⇒半角
	if (!asFuncChkSQL($("*[name=txtPassword]")[0])) {									// 不正文字チェック
		alert("不正な文字が入力されています。\r\n\r\n※不正文字  '"+'",{}');
		if($("*[name=txtPassword]")[0].disabled == false){
			$("*[name=txtPassword]")[0].focus();
		}
		return false;
	}
	if (!csFuncChkZenkaku($("*[name=txtPassword]")[0])) {return;}						// 全角チェック
	if (csFuncChkLength($("*[name=txtPassword]")[0], 20) == false) {return false;}		// 最大桁数

	// チェックOK
	return true;
}

/*
	
*/
function asFuncChkSQL(jObj)
{	
	var jValue=jObj.value;

	//-- シングルクォーテーション
	while(jValue.search("[']")!=-1){return false;}
	//-- ダブルクォーテーション
	while(jValue.search('["]')!=-1){return false;}
	//-- カンマ
	while(jValue.search("[,]")!=-1){return false;}
	//-- 左中括弧
	while(jValue.search("[{]")!=-1){return false;}
	//-- 右中括弧
	while(jValue.search('[}]')!=-1){return false;}

	return true;
	
}


// -->
</script>
<%
End Sub
%>
