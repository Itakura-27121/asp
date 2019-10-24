<!-- download_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_js.asp
'*	機能概要		: 従業員ダウンロード：従業員ダウンロード画面JavaScript
'*	備考			: 
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************

Sub asCreateDownloadJavascript()
'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript
'*	機能概要		: 従業員ダウンロード画面のJavaScript定義
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
	
	'Cookie使用
	Call csFixKeyCookie()
	
	If apintFcMode = 1 Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader()
	End If
	'店舗セレクト・店舗検索・管理区分セレクトを使用
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
	Call csIncludeKanriKubunSelectHeader()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
	'入力チェック用
	Call csFuncChkDate
%>
	
<%'window.onload %>
$(function(){
	// 明細表示ボタン押下時処理
	$("#imgMeisai").click(function(){
		asjSearch();
	});
	// 再検索ボタン押下時処理
	$("#imgSearch").click(function(){
		$(".img_button").hide();
		asjDefault();
	});
	// ダウンロードボタン押下時処理
	$("#imgDownload").click(function(){
		asjDownload();
	});
	// アップロードボタン押下時処理
	$("#imgUpload").click(function(){
		$(".img_button").hide();
		asjUpload();
	});
	
	asGetDefault();
})
<%
'************************************************************************
'*	Javascript関数名: asGetDefault
'*	機能概要		: 初期表示の取得
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asGetDefault() {
	if (!!document.frmSearch){
		//表示件数
	    var apintKensu = csGetCookie("DefaultKensu");
		if (apintKensu==""){
			apintKensu=10;
		}
		frmSearch.selHyoujiKensuList.value=apintKensu;
		//従業員区分
		var apintShainKbn = csGetCookie("DefaultShainKbn");
		if (apintShainKbn==""){
			apintShainKbn=2;
		}
		frmSearch.rdoShain.value=apintShainKbn;
		frmSearch.cbxShain[apintShainKbn].checked=true;
		if (!!frmSearch.rdoHonbuShonin){
			//本部承認
		    var apintHonbuShonin = csGetCookie("DefaultHonbuShonin");
			if (apintHonbuShonin==""){
				apintHonbuShonin=2;
			}
			frmSearch.rdoHonbuShonin.value=apintHonbuShonin;
			frmSearch.cbxShonin[apintHonbuShonin].checked=true;
		}
		//従業員コード指定
		var apintShainCd = csGetCookie("DefaultShainCd");
		if (apintShainCd==""){
			apintShainCd=0;
		}
		frmSearch.rdoShainCd.value=apintShainCd;
		frmSearch.cbxShainCd[apintShainCd].checked=true;
		//退職者設定
		var apintTaisya = csGetCookie("DefaultTaisya");
		if (apintTaisya==""){
			apintTaisya=1;
		}
		frmSearch.rdoTaisya.value=apintTaisya;
		frmSearch.cbxTaisyoku[apintTaisya].checked=true;
		asSetShainToDisabled();
		
		$("#imgSearch").show();
		$("#imgUpload").show();
		if (!!!document.frmChgPage){
			$("#imgDownload").hide();
		}else{
			$("#imgDownload").show();
		}
		var xDownloadFlg = "<% = apstrDownloadFlg %>";
		var xUploadFlg   = "<% = apstrResultUpload %>";
		if (xDownloadFlg=="2"){
			$("#divKensaku").hide();
			$("#imgSearchLayer").hide();
			$("#imgMeisai").hide();
			$("#imgSearch").show();
		}else if (xUploadFlg!=""){
			$("#divKensaku").hide();
			$("#imgSearchLayer").hide();
			$("#imgMeisai").hide();
			$("#imgSearch").show();
		}else{
			$("#imgSearchLayer").show();
			$("#imgMeisai").show();
			$("#imgSearch").hide();
			asjChangeKensakuDisplay_SearchLayer();
		}
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKensakuDisplay
'*	機能概要		: 出力条件変更ボタンクリック処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'*                  : Rev 16.1.18 一部関数化 by 力久
'************************************************************************
%>
function asjChangeKensakuDisplay(){
	if (document.getElementById("divKensaku").style.display == 'none'){
		//検索レイヤを表示させる
		$("#divKensaku").show();
		$("*[name=hidKensakuDisp]").val(1);
	}else{
	    //検索レイヤを非表示にする
		$("#divKensaku").hide();
		$("*[name=hidKensakuDisp]").val(0);
	}
    //出力条件変更ボタン自体の表示制御
	asjChangeKensakuDisplay_SearchLayer();
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKensakuDisplay_SearchLayer
'*	機能概要		: 出力条件変更ボタンクリック処理(出力条件変更ボタン自体の表示制御)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 16.1.18 新規作成 by 力久
'************************************************************************
%>
function asjChangeKensakuDisplay_SearchLayer(){
    if (document.getElementById("divKensaku").style.display == 'none'){
        //画像はOPENの画像に
        document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>';
        document.getElementById("imgSearchLayer").alt = '出力条件を表示します';
    }else{
        //画像はCLOSEの画像に
        document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>';
        document.getElementById("imgSearchLayer").alt = '出力条件を非表示にします';
    }
}
<%
'************************************************************************
'*	Javascript関数名: asSetShainToDisabled
'*	機能概要		: 従業員Toのdisabled制御
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asSetShainToDisabled(){
	if (document.getElementById("rdoShainCd").value == 0){
		$("*[name=txtTo]").attr("disabled", true);
		$("*[name=txtTo]").addClass("txtDisabled");
		$("*[name=txtTo]").val("");
	} else {
		$("*[name=txtTo]").removeAttr("disabled");
		$("*[name=txtTo]").removeClass("txtDisabled");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjSearch
'*	機能概要		: 明細表示ボタン押下時の検索処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjSearch() {
	if (!afjChkSearch()) {
		return;
	}
	
	// ｺﾏﾝﾄﾞﾎﾞﾀﾝ非表示、検索処理実行
	$(".img_button").hide();
	frmSearch.hidKensakuDisp.value="0";
	
	asSetDefault();
	frmSearch.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjDefault
'*	機能概要		: 再検索ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asjDefault() {
	frmDefault.hidPhase.value="";
	frmDefault.DownloadFlg.value="";
	frmDefault.hidKensakuDisp.value="";
	frmDefault.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ダウンロードボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asjDownload() {
	document.frmChgPage.DownloadFlg.value=1;
	document.frmChgPage.submit();
	document.frmChgPage.DownloadFlg.value=0;
}
<%
'************************************************************************
'*	Javascript関数名: asjUpload
'*	機能概要		: アップロードボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asjUpload() {
	frmUploadCommand.submit();
}
<%
'************************************************************************
'*	Javascript関数名: afjChkSearch
'*	機能概要		: 検索条件入力チェック
'*	引数			: なし
'*	戻り値			: True:チェックOK、False:チェックNG
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function afjChkSearch() {
	<%'全角から半角へ変更(From)%>
	cfConvertToHankaku(document.frmSearch.txtFrom);
	<%'数値チェック(From)%>
	if (!cfValidateIsCode(document.frmSearch.txtFrom)) {
		return false;
	}
	if (!document.frmSearch.txtTo.disabled) {
		<%'全角から半角へ変更(To)%>
		cfConvertToHankaku(document.frmSearch.txtTo);
		<%'数値チェック(To)%>
		if (!cfValidateIsCode(document.frmSearch.txtTo)) {
			return false;
		}
		<%'大小比較チェック%>
		if (!cfValidateNumCompare(document.frmSearch.txtFrom, document.frmSearch.txtTo)) {
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asSetDefault
'*	機能概要		: 初期表示の保存
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asSetDefault() {
    csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
    csSetCookie("DefaultShainKbn",frmSearch.rdoShain.value);
    if (!!frmSearch.rdoHonbuShonin){csSetCookie("DefaultHonbuShonin",frmSearch.rdoHonbuShonin.value);}
    csSetCookie("DefaultShainCd",frmSearch.rdoShainCd.value);
    csSetCookie("DefaultTaisya",frmSearch.rdoTaisya.value);
}
<%
'************************************************************************
'*	Javascript関数名: asjChkFileName
'*	機能概要		: 送信ファイルチェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
%>
function asjChkFileName(){
	var apFile = document.frmUpload.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 12;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
		alert("ファイル名を入力してください！");
		return;}
	if (apFileNm != '\\jugyoin.csv'){
		alert("ファイル名が<jugyoin.csv>ではありません！");
	}else{
		document.frmUpload.submit();
	}
	return;
}
<%
'************************************************************************
'*	Javascript関数名: asjSearchReset
'*	機能概要		: リセット
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjSearchReset() {
	document.frmSearch.reset();
	asGetDefault();
	$("#txtFrom").val("");
	$("#txtTo").val("");
	
	//ｾﾚｸﾄﾎﾞｯｸｽのﾘｾｯﾄ処理
	// 企業:先頭行 / 店舗:「選択無し」 / 管理区分:「選択無し」
	if (cfIsSingleSelectBox("idKigyoSelector") == true){
		$("#idKigyoSelector").attr("selectedIndex",0)
		$("#idKigyoSelector").change();
		setTimeout('$("#idTenpoSelector").attr("selectedIndex",0)',500);
		setTimeout('$("#idKanriKubunSelector").attr("selectedIndex",0)',500);
		setTimeout('$("#idKanriKubunSelector2").attr("selectedIndex",0)',500);
		setTimeout('$("#idKanriKubunSelector3").attr("selectedIndex",0)',500);
	} else {
		if ($("#idTenpoSelector").size() != 0){$("#idTenpoSelector").val(0);}
		if ($("#idKanriKubunSelector").size() != 0){$("#idKanriKubunSelector").val(0);}
		if ($("#idKanriKubunSelector2").size() != 0){$("#idKanriKubunSelector2").val(0);}
		if ($("#idKanriKubunSelector3").size() != 0){$("#idKanriKubunSelector3").val(0);}
	}
}
//-->
</script>
<%
End Sub
%>

