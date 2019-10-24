<!-- search_js.asp -->
<%
'************************************************************************
'*	ファイル名　: search_js.asp
'*  機能概要　　: パターン検索画面のJavaScript関数
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Search()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Search()
'*  機能概要　: パターン検索画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {

/**********************
 ** 各ボタン押下処理 **
 **********************/

	//検索ボタン押下
	$("#imgSubSearch").click(function(){
		asSearchBegin(0, 0);
		document.frmMain.hidSearchExecuteFlg.value = '1';
	});

	//戻るボタン押下
	$("#imgSubSearchBack").click(function(){
		$("#divSearchMeisai").html("");
		$("#divSearchJouken").show();
		$("#imgSubSearchBack").hide();
	});

	//リセットボタン押下
	$("#imgSubClear").click(function(){
		$('#divSearchMeisai').html('');
		$('#idSearch_CodeFrom').val('');
		$('#idSearch_CodeTo').val('');
		$('#idSearch_Name').val('');
		$('#idSearch_Hour').val('');
		$('#idSearch_Min').val('');
		asLoadCookieData();
	});


/**********************
 **** 読込時下処理 ****
 **********************/

	//Cookie取得
	asLoadCookieData();

})


/*******************
  検索画面動作
********************/

//パターンCD[値指定/範囲指定]のラジオ制御
function asOnChangeCodeType() {

	if ($("input[name=rdoSearch_CodeType]:checked").val() == "0") {
		$("#idSearch_CodeTo").attr("disabled","disabled");
		$("#idSearch_CodeTo").addClass("txtDisabled");
	} else {
		$("#idSearch_CodeTo").removeAttr("disabled","");
		$("#idSearch_CodeTo").removeClass("txtDisabled");
	}
}

//Cookie取得
function asLoadCookieData() {
var xValue;

	// 表示件数
	xValue = csGetCookie("Search_DispMaxCnt");
	if (xValue == "") {
		xValue = "15";
	}
	$("#idSearch_DispMaxCnt").val(xValue);
	
	// CDタイプ
	xValue = csGetCookie("Search_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearch_CodeType]").val([xValue]);
	asOnChangeCodeType();
	
	// 名称タイプ
	xValue = csGetCookie("Search_NameType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearch_NameType]").val([xValue]);
}

//Cookie保存
function asSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#idSearch_DispMaxCnt").val();
	csSetCookie("Search_DispMaxCnt", xValue);
	
	// CDタイプ
	xValue = $("input[name=rdoSearch_CodeType]:checked").val();
	csSetCookie("Search_CodeType", xValue);
	
	// 名称タイプ
	xValue = $("input[name=rdoSearch_NameType]:checked").val();
	csSetCookie("Search_NameType", xValue);
}



/*******************
  検索実行動作
********************/

//検索実行処理
function asSearchBegin(vHoukou, vRcdNumber) {

	//入力チェック
	if (!afCheckSearch()){return false;}

	//検索条件の引継項目へのセット
	asSetKensakuJoukenToHidden(vHoukou, vRcdNumber);

	//ボタン使用不可(非表示)
	$("#imgSubSearch").hide();
	$("#imgSubClear").hide();
	// 明細クリア
	$("#divSearchMeisai").html("");
	// Wait画像表示
	$("#search_divWait").show();

	//Cookie保存
	asSaveCookieData();

	//時間の設定
	var jTime = '';
	if ( $('#idSearch_Hour').val()!='' && $('#idSearch_Min').val()!='' ){
		jTime = $('#idSearch_Hour').val() + ':' + $('#idSearch_Min').val();
	}

	//ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});

	//検索処理
	$("#divSearchMeisai").load("../tmff10_old/search_ajax.asp"
	, {
		  DispMaxCnt	: $('#idSearch_DispMaxCnt').val()					//表示件数
		, CodeFrom		: $('#idSearch_CodeFrom').val()						//パターンCD(From)
		, CodeTo		: $('#idSearch_CodeTo').val()						//パターンCD(To)
		, CodeType		: $("input[name=rdoSearch_CodeType]:checked").val()	//0:値指定/1:範囲指定
		, Name			: EscapeSJIS($("#idSearch_Name").val())				//パターン名称
		, NameType		: $("input[name=rdoSearch_NameType]:checked").val()	//0:曖昧/1:完全一致/2:前方一致/3:後方一致
		, Time          : jTime												//時間[hh:mm]
		, Houkou		: vHoukou		//検索方向
		, RcdNumber		: vRcdNumber	//レコードナンバー
	}
	, function(text, status) {
		asSearch_CallBack(text, status);
	});
	
}

//入力チェック処理
function afCheckSearch(){

	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById('idSearch_CodeFrom')
	// 数値チェック(From)
	if (!cfValidateIsCode_ById('idSearch_CodeFrom')){return false;}

	//CD  範囲指定時
	if ($("input[name=rdoSearch_CodeType]:checked").val() == 1) {

		// 全角から半角へ変更(To)
		cfConvertToHankaku_ById('idSearch_CodeTo')
		// 数値チェック(To)
		if (!cfValidateIsCode_ById('idSearch_CodeTo')){return false;}

		// 大小比較チェック
		if (!cfValidateNumCompare_ById('idSearch_CodeFrom', 'idSearch_CodeTo')) {
			return;
		}
	}

	//名称SQLチェック
	cfValidateSQL_ById('idSearch_Name');
	//桁数チェック
	if (cfValidateLength_ById('idSearch_Name',30)==false){return false;}

	//時刻チェック
	if ( ($('#idSearch_Hour').val()=='' && $('#idSearch_Min').val()!='') ||
	     ($('#idSearch_Hour').val()!='' && $('#idSearch_Min').val()=='') ){
		alert("時刻の設定が正しくありません");
		if ($('#idSearch_Hour').val()==''){
			$('#idSearch_Hour').focus();
		}else{
			$('#idSearch_Min').focus();
		}
		return false;
	}
	return true;
}


//検索条件を引継項目へ保持させる
function asSetKensakuJoukenToHidden(vHoukou, vRcdNumber){

	//時間の設定
	var jTime = '';
	if ( $('#idSearch_Hour').val()!='' && $('#idSearch_Min').val()!='' ){
		jTime = $('#idSearch_Hour').val() + ':' + $('#idSearch_Min').val();
	}

	document.frmMain.hidSearchDispMaxCnt.value = $('#idSearch_DispMaxCnt').val();					//表示件数
	document.frmMain.hidSearchCdFrom.value     = $('#idSearch_CodeFrom').val();						//パターンCD(From)
	document.frmMain.hidSearchCdTo.value       = $('#idSearch_CodeTo').val();						//パターンCD(To)
	document.frmMain.hidSearchCdType.value     = $("input[name=rdoSearch_CodeType]:checked").val();	//0:値指定/1:範囲指定
	document.frmMain.hidSearchNm.value         = $("#idSearch_Name").val();							//パターン名称
	document.frmMain.hidSearchNmType.value     = $("input[name=rdoSearch_NameType]:checked").val();	//0:曖昧/1:完全一致/2:前方一致/3:後方一致
	document.frmMain.hidSearchTime.value       = jTime;												//時間[hh:mm]
	document.frmMain.hidSearchHoukou.value     = vHoukou;		//検索方向
	document.frmMain.hidSearchRecNm.value      = vRcdNumber;	//レコードナンバー

}


//検索実行後のコールバック関数
function asSearch_CallBack(text, status) {

	// Wait画像非表示
	$("#search_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
	    return false;
	}
	
	if (status == "success") {
		// 通信成功
		if (text.indexOf('検　索　結　果',0) > -1){
			// 検索条件を隠す
			$("#divSearchJouken").hide();
			//戻るボタン表示
			$("#imgSubSearchBack").show();
		}
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}

	//ボタン使用可(表示)
	$("#imgSubSearch").show();
	$("#imgSubClear").show();
}



/*******************
  明細画面動作
********************/

//指定ページ移動
function asMovePage(vDispMaxCnt, vPage) {

	asSearchBegin(1,  vDispMaxCnt * (vPage - 2));
}

//パターン選択後処理
function asSelectCode(vCode) {

	document.frmMain.hidPhase.value = <%= P_CON_PHASE_SELECT %>;
	document.frmMain.hidSearchDisplayFlg.value = '1';
	document.frmMain.hidPatternCode.value = vCode;
	document.frmMain.submit();
}


//-->
</script>
<%
End Sub
%>