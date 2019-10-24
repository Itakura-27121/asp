<!-- meisai_js.asp -->
<%
'************************************************************************
'*	ファイル名　: meisai_js.asp
'*  機能概要　　: 明細画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Meisai()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Meisai()
'*  機能概要　: 明細画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {

})


//明細画面の項目を引き渡し項目へセット
function asSetMeisaiDataToHidden(){

	var jCode;
	var jTimeFrom = $('#idSelPatternTimeFromHour').val() + ':' + $('#idSelPatternTimeFromMinute').val();
	var jTimeTo   = $('#idSelPatternTimeToHour').val() + ':' + $('#idSelPatternTimeToMinute').val();

	if ($('#idPatternCode')[0].nodeName.toLowerCase() == 'input'){
		jCode = $('#idPatternCode').val();
	}else if($('#idPatternCode')[0].nodeName.toLowerCase() == 'label'){
		jCode = $('#idPatternCode').html();
	}
	document.frmMain.hidPatternCode.value     = jCode;						//パターンコード
	document.frmMain.hidPatternName.value     = $('#idPatternName').val();	//パターン名称
	document.frmMain.hidPatternTimeFrom.value = jTimeFrom;					//パターン名称
	document.frmMain.hidPatternTimeTo.value   = jTimeTo;					//パターン名称

}


//入力チェック
function asCheckMeisai(){

	if ($('#idPatternCode')[0].nodeName.toLowerCase() == 'input'){
	//パターンコードのチェック
		//必須チェック
		if (cfValidateIsBlank_ById('idPatternCode','パターンコード')==false){return false;}
		//全角から半角へ
		cfConvertToHankaku_ById('idPatternCode');
		//数値チェック
		if (cfValidateIsCode_ById('idPatternCode',1)==false){return false;}
	}

	//パターン名称のチェック
	//SQLチェック
	cfValidateSQL_ById('idPatternName');
	//必須チェック
	if (cfValidateIsBlank_ById('idPatternName','パターン名称')==false){return false;}
	//桁数チェック
	if (cfValidateLength_ById('idPatternName',30)==false){return false;}
	return true;
}

//-->
</script>
<%
End Sub
%>