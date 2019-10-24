<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Kensaku()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//ボタンの表示
	$('#imgSearch').show();

	//店舗ラジオボタン押下処理
	asClickTenpoRadio();

	//リセットボタン押下処理
	$("#imgReset").click(function () {
		//フォームのリセット
		document.frmKensaku.reset();
		asClickTenpoRadio();
	});
})


//●○●ラジオボタン押下関数●○●
//値指定・範囲指定ラジオボタンクリック処理
function asClickTenpoRadio(){

	if ($('input[name=rdoTenpoCodeKubun]:checked').val()=='0'){
		//値指定
		$('#idtxtTenpoCodeTo').attr('disabled','disabled');
		$('#idtxtTenpoCodeTo').addClass('txtDisabled');
	}else{
		//範囲指定
		$('#idtxtTenpoCodeTo').attr('disabled','');
		$('#idtxtTenpoCodeTo').removeClass('txtDisabled');
	}
}


//●○●入力チェック関数●○●

function afKensakuCheck(){

	//★★締年月★★
	//管理者チェック
	if ( asCheckTextYear('idTaisho_Year')==false ){return false;}

	//★★店舗CD★★
	//From数値チェック
	if (cfValidateIsCode_ById('idtxtTenpoCodeFrom')==false){return false;}
	if ($('input[name=rdoTenpoCodeKubun]:checked').val()!='0'){
		//範囲指定の場合、Toも入力チェック
		if (cfValidateIsCode_ById('idtxtTenpoCodeTo')==false){return false;}
		//大小チェック
		if (cfValidateNumCompare_ById('idtxtTenpoCodeFrom', 'idtxtTenpoCodeTo')==false){return false;}
	}

	//★★店舗名称★★
	//SQL文字列チェック
	cfValidateSQL_ById('idtxtTenpoName');
	//桁数チェック
	if (cfValidateZenkakuLength_ById('idtxtTenpoName', 30)==false){return false;}

	return true;
}


//管理者の場合の年のチェック
function asCheckTextYear(vYearId){

	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById(vYearId)
	// 数値チェック(From)
	if (!cfValidateIsCode_ById(vYearId)){return false;}

	//範囲チェック
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	if ($("#" + vYearId).val() < J_MIN_YEAR){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#" + vYearId).val()){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}
	
	return true;
}

//-->
</script>
<%
End Sub
%>