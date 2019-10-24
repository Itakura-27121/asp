<!-- common_js.asp -->

<%
'************************************************************************
'*  ファイル名	: common_js.asp
'*  機能概要	: 共通JavaScript関数
'*  備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************

Sub asCreateCommonJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateCommonJavascript() 
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%	Call csFuncChkDate %>     　//日付の妥当チェック
<%	Call csFuncDatecompare %>   //日付の比較

/*
	画面ロード時
*/
$(function () {


    //------------------------------------------------
    // 検索実行押下時処理
    //------------------------------------------------
    $("#imgSearch").click(function () {
    
		asjload("#divMeisai",<%= P_CON_PHASE_SEARCH %>);
		   
    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
			
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
    
})

/*
	検索実行、プレビュー処理
*/
function asjload(jTarget,jPhase){
var jCreateDate		= "";
var jKensakuHoukou	= 0;
var jRcdNumber		= 0;
var jItems			= "";
var jAllItems		= "";

	//-- 入力チェック
	switch (jPhase){
	case 1:	//-- 検索実行
	case 3:	//-- ﾌﾟﾚﾋﾞｭｰ
		if (!asjInputChk()){
			return false;
		}
		break;
	}

	//-- 表示制御など
	switch (jPhase){
	case 1:	//-- 検索実行
	case 2:	//-- ﾍﾟｰｼﾞ遷移
	case 3:	//-- ﾌﾟﾚﾋﾞｭｰ
		asjDisplayProcessing(true, true);
		break;
	default:		//-- 選択ﾃﾞｰﾀ出力
		asjDisplayProcessing(false, false);
		break;
	}	
	
	//-- 検索条件のｸｯｷｰ保存
	asjSetCookie();

	//-- 作成日時、検索方向、開始ﾚｺｰﾄﾞ位置を引き継ぐ
	switch (jPhase){
	case 2:	//-- ﾍﾟｰｼﾞ遷移
	case 4:	//-- 選択ﾃﾞｰﾀ出力
		jCreateDate		= $("#hidCreateDate").val();
		jKensakuHoukou	= $("#hidKensakuHoukou").val();
		jRcdNumber		= $("#hidRcdNumber").val();
		jItems			= $("#hidItems").val();
		jAllItems		= $("#hidAllItems").val();
		break;
	}
	
	//Ajax処理
	$(jTarget).load("../thr350/crw_ctrl.asp"
		, {
			 processing			: jPhase
			 
			 ,hidTenpoCd		: $("#idTenpoSelector").val()
			 ,hidShiiresakiCd	: $("#idShiiresakiSelector").val()
			 ,hidHaisoPtnCd		: $("#idHaisoPtnSelector").val()
			 
			 ,hidHyojiKensu		: $("#selKensu").val()
			 ,hidTitleKbn		: $("input[name=rdoTitle]:checked").val()
			 ,hidNouhinbiKbn	: $("input[name=rdoNouhinbi]:checked").val()
			 ,hidselYear_From	: $("#selYear_From").val()
			 ,hidselMonth_From	: $("#selMonth_From").val()
			 ,hidselDay_From	: $("#selDay_From").val()
			 ,hidselYear_To		: $("#selYear_To").val()
			 ,hidselMonth_To	: $("#selMonth_To").val()
			 ,hidselDay_To		: $("#selDay_To").val()
			 
			 ,hidKitenDay		: $("#idSelect_Common_KitenDay").val()
			 ,hidTenpoKubun		: $("#idSelect_Common_TenpoKubun").val()

			 ,hidCreateDate		: jCreateDate
			 ,hidKensakuHoukou	: jKensakuHoukou
			 ,hidRcdNumber		: jRcdNumber
			 ,hidItems			: jItems
			 ,hidAllItems		: jAllItems

			 ,hidPage			: csGetCookie("hidPage")
			 ,hidDate			: csGetCookie("hidDate")
			 ,hidTime			: csGetCookie("hidTime")

		}
		, function(text, status) {asjExecute_CallBack(text, status);}
	);
}
/*
	ｺｰﾙﾊﾞｯｸ処理
*/
function asjExecute_CallBack(text, status) {

	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ボタン表示
	$("#imgSearch").show();
	$("#imgPreview").show();
	$("#imgPdfBase").show();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}
/*
	Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
*/
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong><%=MSG_ERR001%></strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}
/*
	処理中表示
*/
function asjDisplayProcessing(jHideCommand,jHideMeisai){
	//ボタン非表示
	if (jHideCommand){
		$("#imgSearch").hide();
		$("#imgPreview").hide();
		$("#imgPdfBase").hide();
	}
	
    //検索条件非表示
    $("#divKensaku").hide();

	$("#divMeisaiForPDF").html('');
	if (jHideMeisai){
		$("#divMeisai").html('');
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });
}
/*
	検索条件のCookie保存
*/
function asjSetCookie(){

	csSetCookie("SelKensu",$("#selKensu").val());	//-- 表示件数

}
/*
	検索条件のCookie保存
*/
function asjInputChk(){

	var jKbn = $("input[name=rdoNouhinbi]:checked").val();	//-- 納品日区分(1:単日、2:範囲)
	
	//-- 納品日Fromﾁｪｯｸ
	if (!csFuncChkDate(frmKensaku.selYear_From, frmKensaku.selMonth_From, frmKensaku.selDay_From)){
		frmKensaku.selYear_From.focus();
		return false;
	}

	if (jKbn == 2){
	//---- 範囲指定(From、To)

		//--- 納品日Toﾁｪｯｸ
		if (!csFuncChkDate(frmKensaku.selYear_To, frmKensaku.selMonth_To, frmKensaku.selDay_To)){
			frmKensaku.selYear_To.focus();
			return false;
		}
		//--- 範囲ﾁｪｯｸ
		if (!csFuncDatecompare(frmKensaku.selYear_From, frmKensaku.selMonth_From, frmKensaku.selDay_From, frmKensaku.selYear_To, frmKensaku.selMonth_To, frmKensaku.selDay_To)){
			frmKensaku.selYear_From.focus();
			return false;
		}
		
		//-- 14日以内ﾁｪｯｸ（仕様）
		var jFromDate = new Date($("#selYear_From").val(), $("#selMonth_From").val(), $("#selDay_From").val());
		var jToDate = new Date($("#selYear_To").val(), $("#selMonth_To").val(), $("#selDay_To").val());
		var jDiff = jToDate - jFromDate;	
		var jDiffDay = jDiff / 86400000;	//-- 86400000(360000*24) ミリ秒/日
//alert(jDiffDay)
		
		if (jDiffDay > 13){
			alert("期間は２週間以内で指定して下さい。");
			return false;
		}else{
			//-- 範囲が２日間以上であれば、店舗・仕入先共に"選択なし"不可（仕様）
			if (jDiffDay > 0){
				if (($("#idTenpoSelector").val() == 0) && ($("#idShiiresakiSelector").val() == 0)) {
					alert("店舗名または仕入先のどちらかを指定して下さい。");
					return false;
				}
			}
		}

	}
	return true;
}

-->
</script>
<%
End Sub
%>