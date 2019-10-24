<!-- configWarning_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarning_js.asp
'*  機能概要	: 勤怠ポータル（警告設定）
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 14.11.28 勤怠シフト４次対応 by 藤本
'************************************************************************
%>

<%
Sub asConfigWarningJavascript()
'************************************************************************
'*  関数名		: Sub asConfigWarningJavascript() 
'*  機能概要	: 警告設定画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成 by 高木
'*				: Rev 14.11.28 勤怠シフト４次対応 by 藤本
'************************************************************************
		
	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub

%>
<script type="text/javascript">
<!--

<%
Call csFuncChkSQL()
Call csFuncChkLength()
Call csFuncIsBlank()
Call csFuncToHankaku()
Call csFuncIsNumeric()
Call csFuncChkDate()
Call csMailAddChk()
%>

$(function(){

	// 変形労働種別ラジオボタン変更時のアラート処理
	$("input[name=rdoHenkeiWork]").change(function(){
		asRdoHenkeiWorkChangeAlert();
	});
	
	//各種チェック（勤怠実績・ｼﾌﾄ・基本・個別）の「する・しない」が変更された時
	$(".WarningCheckYesNo").change(function(){
		asAllChkWarningCategoryDisableControl();
	});

	// 『店舗単位開閉』ﾎﾞﾀﾝ押下時
	$("#idImgMiniMaxize").click(function(){
		afTenpoUnitAreaCtrl();
	})

    // 初期表示処理実行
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
	asjChangeKikan();
	asAllChkWarningCategoryDisableControl();
}


/*
	変形労働種別ラジオボタン変更時のアラート処理
*/
function asRdoHenkeiWorkChangeAlert(){
	if( $("#hidKigyoHenkeiShosaiPatternCnt").val() - 0 > 0 && $("input[name=rdoHenkeiWork]:checked").val() != $("#hidHenkeiWork").val() ){
	//企業変形詳細パターンが１件以上あって、なおかつ変更された値がDB上に登録されている値と違うとき
		if( !confirm("変形労働の種別を変更してもよろしいですか？") ){
			$("input[name=rdoHenkeiWork]").val([$("#hidBfrHenkeiWork").val()]);
			return false;
		}
	}
	$("#hidBfrHenkeiWork").val($("input[name=rdoHenkeiWork]:checked").val());
}


/*
	「警告チェックの内容をカテゴリごとの選択する」のチェックボックス全て一括のDisable制御
*/
function asAllChkWarningCategoryDisableControl(){

	$(".WarningCategory").attr("disabled","");
	for( var xIdx=0 ; xIdx < $("input[name=hidStrCategoryCdList]").length ; xIdx++  ){
		asChangeChkWarningCategory("chkChkWarningCategory_" + $("input[name=hidStrCategoryCdList]")[xIdx].value);
	}
	
	if( !afblnCheckIzurekaSuru() ){
			$(".WarningCategory").attr("disabled","disabled");
	}
}

/*
	各種チェック（勤怠実績・ｼﾌﾄ・基本・個別）のいずれかが「する」であるか、全て「しない」であるかの判断
*/
function afblnCheckIzurekaSuru(){
	if( $("input[name=rdoKintaiCheck]:checked").val() == "0" ){
		if( $("input[name=rdoShiftCheck]:checked").val() == "0" ){
			if( $("input[name=rdoBaseCheck]:checked").val() == "0" ){
				if( $("input[name=rdoTimeCheck]:checked").val() == "0" ){
					return false;
				}
			}
		}
	}
	return true;
}



/*
	「警告チェックの内容をカテゴリごとに選択する」のチェックボックスが変更された時の制御
*/
function asChangeChkWarningCategory(vObjName){
	if( document.getElementById(vObjName).checked == true ){
		$("." + vObjName + "_depend").attr("disabled","");
	}else{
		$("." + vObjName + "_depend").attr("disabled","disabled");
	}
}


/*
	『店舗単位開閉』ﾎﾞﾀﾝ押下時の店舗単位リストの表示切替
*/
function afTenpoUnitAreaCtrl(){

    $(".idTenpoUnitArea").toggle();
    if ($(".idTenpoUnitArea").is(':visible')){
        $("#idImgMiniMaxize").attr("src","<%= G_CON_IMG_BTN_MINIMIZE %>");
        $("#idImgMiniMaxize").attr("alt","階層閉じる");
    }else{
        $("#idImgMiniMaxize").attr("src","<%= G_CON_IMG_BTN_MAXIMIZE %>");
        $("#idImgMiniMaxize").attr("alt","階層開く");
    }
}

/*
	『店舗単位開閉』ﾎﾞﾀﾝ押下時の店舗単位リストの表示切替
*/
function asjChangeKikan() {
	<% csGetDayname "document.frmConfigWaning.selYear", _
					"document.frmConfigWaning.selMonth", _
					"document.frmConfigWaning.selDay","idWeekDay" %>
}


/*
	入力リセットボタン押下時処理
*/
function afClickResetButton() {
	// フォーム値のリセット
	frmConfigWaning.reset();
	asjChangeKikan();
	asAllChkWarningCategoryDisableControl();
	
	//-- 店舗単位表示リセット
    $(".idTenpoUnitArea").toggle(false);
    $("#idImgMiniMaxize").attr("src","<%= G_CON_IMG_BTN_MAXIMIZE %>");
    $("#idImgMiniMaxize").attr("alt","階層開く");
}

/*
	更新ボタン押下時処理
*/
function afClickUpdate() {
var jVal;

	// チェック実行
	if (afInputCheckWarning() == true) {

		//-- 年初日
		jVal = $("#selYear_Month").val() + "/" + $("#selMonth_Day").val();
		$("#hidYear_Month").val(jVal);
		//-- 警告使用開始日
		jVal = $("#selYear").val() + "/" + $("#selMonth").val() + "/" + $("#selDay").val();
		$("#hidWarnStartDate").val(jVal);
		//-- 留学生管理区分
		if ($("#idKanriKubunSelector").val() == 0){
			jVal = $("#idKanriKubunSelector").val();
		}else{
			jVal = $("#idKanriKubunSelector").val().substring(8);
		}
		$("#hidFSKanriKbn").val(jVal);


		frmConfigWaning.submit();
	}

}

/*
	入力チェック
*/
function afInputCheckWarning() {

var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;

	/*
		警告使用開始日
	*/
	//■年の入力チェック
/*	if (!csFuncIsBlank($("#selYear")[0], '警告使用開始日')){ return false; }
	csFuncToHankaku($("#selYear")[0]);											//-- 全角文字から半角文字へ変換
	if (!csFuncIsNumeric($("#selYear")[0], '警告使用開始日')){ return false; }	//-- 数値チェック
*/	

	//■日付の妥当性チェック
	if (!csFuncChkDate($("#selYear")[0],$("#selMonth")[0],$("#selDay")[0])){
		$("#selYear").focus();
		return false;
	}
	if ($("#selYear").val() < J_MIN_YEAR){										//-- 年の範囲チェック
		alert(MSG_ERR012);
		$("#selYear").focus();
		return false;
	}
	if (J_MAX_YEAR < $("#selYear").val()){										//-- 年の範囲チェック
		alert(MSG_ERR012);	
		$("#selYear").focus();
		return false;
	}
	
	
	/*
		各種チェック（勤怠実績・ｼﾌﾄ・基本・個別）のいずれかがオンの場合
	*/
	if( afblnCheckIzurekaSuru() ){
		/*
			カテゴリ選択必須チェック
		*/
		var xintCategoryCheckedFlg = "0"
		var xintCategoryMailCheckedFlg = "0"
		for( var xIdx=0 ; xIdx < $("input[name=hidStrCategoryCdList]").length ; xIdx++  ){
			if( $("#chkChkWarningCategory_" + $("input[name=hidStrCategoryCdList]")[xIdx].value).attr("checked") == true ){
				xintCategoryCheckedFlg = "1"
			}
			if( $("#chkChkWarningCategory_" + $("input[name=hidStrCategoryCdList]")[xIdx].value + "_mail").attr("checked") == true &&
			       $("#chkChkWarningCategory_" + $("input[name=hidStrCategoryCdList]")[xIdx].value + "_mail").attr("disabled") == false ){
				xintCategoryMailCheckedFlg = "1"
			}
		}
		if( xintCategoryCheckedFlg == "0" ){
			alert("警告チェックを行う場合、カテゴリを１つ以上選択してください。");
			return false;
		}
	}
	
	
	
	/*
		有効期限 日付 入力チェック
	*/
		//:: 旅券（パスポート）
	if( $("#GaikokujinYukokigen_passport").attr("disabled") == false ){
		if( !cfInputYukokigenDateChk_ById("GaikokujinYukokigen_passport") ){
			return false;
		}
	}
		//:: 入国査証（ビザ）
	if( $("#GaikokujinYukokigen_visa").attr("disabled") == false ){
		if( !cfInputYukokigenDateChk_ById("GaikokujinYukokigen_visa") ){
			return false;
		}
	}
		//:: 在留期間
	if( $("#GaikokujinYukokigen_zairyu").attr("disabled") == false ){
		if( !cfInputYukokigenDateChk_ById("GaikokujinYukokigen_zairyu") ){
			return false;
		}
	}
	
	

	/*
		送信メール設定
	*/
	var i;
	var xintMailAddressInputOKFlg = "0" ;
	for (i=0; i<$("*[name=txtMailSendAddress]").length; i=i+1){
		if ($.trim($("*[name=txtMailSendAddress]")[i].value) != "") {
			xintMailAddressInputOKFlg = "1";
			//-- @ﾏｰｸがあること
			if ($("*[name=txtMailSendAddress]")[i].value.indexOf("@") == -1){
				alert("警告メール送信先が不正です。もう一度確認して下さい。");	
				$("*[name=txtMailSendAddress]")[i].focus();
				return false;
			}
			
			//-- 不正文字除去
			csFuncChkSQL($("*[name=txtMailSendAddress]")[i]);
		
			//-- 最大桁数50
			if (csFuncChkLength($("*[name=txtMailSendAddress]")[i], 50) == false) {
				$("*[name=txtMailSendAddress]")[i].focus();
				return false;
			}
			
			//-- ﾒｰﾙﾁｪｯｸ
			if (csMailAddChk($("*[name=txtMailSendAddress]")[i], "警告メール送信先") == false) {
				$("*[name=txtMailSendAddress]")[i].focus();
				return false;
			}
		}
	}
	
	/*
		各種チェック（勤怠実績・ｼﾌﾄ・基本・個別）のいずれかがオンの場合
	*/
	if( afblnCheckIzurekaSuru() ){
		/*
			カテゴリごとの警告メールの選択とメールアドレスとの設定でどちらかのみの場合の警告
		*/
		if( (xintCategoryMailCheckedFlg == "1") != (xintMailAddressInputOKFlg == "1") ){
			if( !confirm("警告メールの対象選択と警告メール送信先の設定がいずれかのみの場合メールは送信されません。よろしいでしょうか？") ){
				return false;
			}
		}
	}

	// チェックOK
	return true;
}

/*
	「外国人の就労における必要書類の有効期限の警告」  日付 入力チェック
*/
function cfInputYukokigenDateChk_ById(vObjId){
		//数値チェック・マイナスチェック
	if (!cfValidateIsCode_ById(vObjId, 0)) {
		return false;
	}
		//桁数チェック
	if( !csFuncChkLength(document.getElementById(vObjId),3) ){
		return false;
	}
	return true;
}


// -->
</script>
<%
End Sub
%>
