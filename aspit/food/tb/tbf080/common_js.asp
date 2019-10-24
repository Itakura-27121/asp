<!-- common_js.asp -->
<%
Sub asCreateJavascript_common()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_common()
'*  機能概要    : JavaScript関数
'*  備考        : common.js⇒common_js.aspに変更（Rev 11.12.22）
'*  更新履歴    : Rev 11.5.9   新規作成 by 神田
'*              : Rev 11.12.22 新勤怠管理対応 by 高木
'*              : Rev 14.9.19  締範囲内における研修者存在時に警告メッセージ by 藤本
'*              : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
<script Language="JavaScript">
<!--


/***************
  Ajax実行処理
****************/
var jhidShimeM   = '';
var jselTenpo    = '';
var jhidrdoShime = '';
var jselTenpoNm  = '';
var jhidPhase    = '';
var jchkSyain    = '';
var jchkPA       = '';

var jKintaiChkKbnFlg	= '';
var jrdoTenpoKakunin	= '';
var jSettingKigyoCdList	= '';
var jKigyoSettingCount	= '';

// 店舗検索処理
function asExecute(vFlg, jBtnFlg) {

	var jIdx;
	
	/* 引数の設定 */
	if (vFlg == '0'){
	// 検索時
		if (document.frmSearch.hidShimeM)   {jhidShimeM = document.frmSearch.hidShimeM.value}
		if (document.frmSearch.selTenpo)    {jselTenpo = document.frmSearch.selTenpo.value}
		if (document.frmSearch.hidrdoShime) {jhidrdoShime = document.frmSearch.hidrdoShime.value}
		if (document.frmSearch.selTenpoNm)  {jselTenpoNm = document.frmSearch.selTenpoNm.value}
		if (document.frmSearch.hidPhase)    {jhidPhase = document.frmSearch.hidPhase.value}
		
		jKintaiChkKbnFlg =$("#hidKintaiChkKbnFlg").val();
		if (jKintaiChkKbnFlg == 0){
			jrdoTenpoKakunin = 1;
		}else{
			jrdoTenpoKakunin = $("input[name=rdoTenpoKakunin]:checked").val();
		}
		jSettingKigyoCdList = "";
		jKigyoSettingCount	= 0;
		
	} else if (vFlg == '1') {
	// 締実行時

		if (document.frmShime.hidShimeM)   {jhidShimeM = document.frmShime.hidShimeM.value}
		if (document.frmShime.selTenpo)    {jselTenpo = document.frmShime.selTenpo.value}
		if (document.frmShime.hidrdoShime) {jhidrdoShime = document.frmShime.hidrdoShime.value}
		if (document.frmShime.selTenpoNm)  {jselTenpoNm = document.frmShime.selTenpoNm.value}
		if (document.frmShime.hidPhase)    {jhidPhase = document.frmShime.hidPhase.value}

		if (jBtnFlg == 3){
			//--- 締解除
			jhidPhase = 3;
		}

		jSettingKigyoCdList = $("#hidSettingKigyoCdList").val();
		jKigyoSettingCount = $("#hidKigyoSettingCount").val();
		
		jchkSyain = "";
		jchkPA	  = "";
		for (jIdx = 0; jIdx < jKigyoSettingCount; jIdx++){
			
			if (jIdx > 0){
				jchkSyain = jchkSyain + ",";
				jchkPA	  = jchkPA + ",";
			}

			jchkSyain = jchkSyain + $("#chkSyain_"+jIdx).prop("checked");
			jchkPA	  = jchkPA + $("#chkPA_"+jIdx).prop("checked");
		}

	} else {
	// 締実行中
		jhidPhase = 2;
		jchkSyain = '';
		jchkPA    = '';
		if (jBtnFlg == 3){
			//--- 締解除
			jBtnFlg = 1;
		}else{
			jBtnFlg	= 0;
		}
	}

	// Wait画像表示
	$("#Ajax_divWait").show();

	var xDataMap = {
	      hidShimeM		: jhidShimeM
	    , selTenpo		: jselTenpo
		, hidrdoShime	: jhidrdoShime
		, selTenpoNm	: EscapeSJIS(jselTenpoNm)
		, hidPhase		: jhidPhase
		, chkSyain		: jchkSyain
		, chkPA			: jchkPA
			
		, hidBtnFlg				: jBtnFlg
		, hidKintaiMstFlg		: $("#hidKintaiMstFlg").val()
		, hidKintaiChkKbnFlg	: jKintaiChkKbnFlg
			
		, hidrdoTenpoKakunin	: jrdoTenpoKakunin
		, hidKitenbi			: EscapeSJIS($("#idSelect_Common_KitenDay").val())
			
		,hidSettingKigyoCdList	: jSettingKigyoCdList
		,hidKigyoSettingCount	: jKigyoSettingCount
	}

	var jWaitFlg = true;	//Wait画像表示ﾌﾗｸﾞ
	var xIdx

	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asExecute"
        ,url        : "../tbf080/list.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            if ($("#divMeisai").html() == ''){
                // 再読込
                jWaitFlg = false;
                setTimeout(function(){asExecute('2', jBtnFlg)},10000);	//10秒後に再検索
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            if (status == "timeout") {
                // ﾀｲﾑｱｳﾄ
                asSetTimeOutHtml();
            } else {
                // 通信失敗
                alert("非同期通信に失敗しました");
                asConsoleLog(responseText, "asExecute_CallBack");
                if (responseText && responseText.length > 1024) {
                    asConsoleLog(responseText.substr(responseText.length - 1024), "asExecute_CallBack");
                }
            }
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            if (jWaitFlg == true){
                // Wait画像非表示
                $("#Ajax_divWait").hide();
                // ﾎﾞﾀﾝ表示
                asSetSearchDis(1);

                if (<%= Trim(CStr(Session("ComType"))) %> == "1"){
                    asSetSearchKaizyoDis(1);
                }
            }
	
            // 研修者存在判断
            for( xIdx = 0 ; xIdx < $("#hidKigyoSettingCount").val()-0 ; xIdx++ ) {
                if( $("#hidKensyuExistMeisaiFlgSyain_" + xIdx).val() == "1"){
                    $("#hidKensyuExistFlg").val("1");
                }
                if( $("#hidKensyuExistMeisaiFlgPA_" + xIdx).val() == "1" ){
                    $("#hidKensyuExistFlg").val("1");
                }
            }
	
            // 研修者存在時の警告文表示
            if( $("#hidKensyuExistFlg").val() == "1" ){
                $("#KensyuExistMessage").text($("input[name=hidShimeM]").val() + "月度の従業員に研修者が存在します。研修者一覧を確認してください。");
            }else{
                $("#KensyuExistMessage").text("");
            }
	    }
    });
}

//timeout時のhtml表示
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap class="cell_center forMessage"><%=MSG_ERR001%></td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}


/******************
  ﾎﾞﾀﾝ押下処理
*******************/
//検索開始
function afKensakuStart(jBtnFlg)
{
	//画像の表示・非表示
	asSetSearchDis(0);
	asSetKensakuDisplay(0);
	asSetShimeBtnDis(0);
	asSetShimeKaizyoBtnDis(0);
	asSetSearchKaizyoDis(0);
	
	if(document.frmSearch.hidFcFlg.value==1){
		document.frmSearch.selTenpoNm.value = document.frmSearch.selTenpo[document.frmSearch.selTenpo.selectedIndex].text
	}

	//処理実行
	asExecute('0', jBtnFlg);
}

//締・締解除実行
//Rev 14.9.19  締範囲内における研修者存在時に警告メッセージ by 藤本
function afShimeExecute(jBtnFlg)
{
	var xMessage;
	//確認メッセージ(研修者ﾌﾗｸﾞがオンの場合は、その警告も加味
	
	// 研修者存在判断(チェックボックスにチェックボックスが付いてるところを対象とする）
	$("#hidKensyuExistAndCheckedFlg").val("0");
	for( xIdx = 0 ; xIdx < $("#hidKigyoSettingCount").val()-0 ; xIdx++ ) {
		if( $("#hidKensyuExistMeisaiFlgSyain_" + xIdx).val() == "1" && $("#chkSyain_" + xIdx).prop("checked") == true){
			 $("#hidKensyuExistAndCheckedFlg").val("1");
		}
		if( $("#hidKensyuExistMeisaiFlgPA_" + xIdx).val() == "1" && $("#chkPA_" + xIdx).prop("checked") == true ){
			 $("#hidKensyuExistAndCheckedFlg").val("1");
		}
	}
	
	if( $("#hidKensyuExistAndCheckedFlg").val() == "0" ){
		xMessage = "締処理を実行します。よろしいですか？";
	}else{
		xMessage = "研修者が存在しますが、締処理を実行してよろしいですか？";
	}
	
	if (jBtnFlg == 2){
		//--- 締
		if (!confirm(xMessage)){
			return;
		}
	}else{
		//--- 締解除
		if (!confirm("解除しますか？\n\n※従業員マスタ情報は締処理時の設定に戻ります")){
			return;
		}
	}		
		
	//画像の表示・非表示
	asSetSearchDis(0);
	asSetShimeBtnDis(0);
	asSetSearchKaizyoDis(0);
	asSetShimeKaizyoBtnDis(0);
	asSetKensakuDisplay(0);

	//処理実行
	asExecute('1', jBtnFlg);
}

//出力条件変更ﾎﾞﾀﾝｸﾘｯｸ処理
function asChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	}else{
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

/*
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'************************************************************************
*/
function asConsoleLog(vObj, vTitle) {
    if (window.console) {
        if (window.console.log) {
            var xTime = "[" + (+new Date()) + "]";
            if (vTitle) {
                window.console.log(xTime, vTitle, vObj);
            } else {
                window.console.log(xTime, vObj);
            }
        }
    }
}

//-->
</script>
<%
End Sub
%>