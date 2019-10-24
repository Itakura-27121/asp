<!-- update_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_afterUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_afterUpdate() 
'*  機能概要    : 更新後の画面読み込み時Javascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
%>

<script type="text/javascript">
<!--
var apRedisplayParameter;
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
$(function(){
    <%'ParameterObj取得 '%>
    apRedisplayParameter = cfCreateParameterObj("frmTransmitRedisp");
    

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
// -->
</script>
<%
End Sub
%>
<%
Sub asCreateJSProcedure_afterUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSProcedure_afterUpdate() 
'*  機能概要    : 更新後のJavascript関数を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afConfirm_Transmit
'*  機能概要    : 送信前の確認メッセージを表示する
'*  引数        : vDenpyoNo     : 伝票番号
'*              : vSoushinName  : 送信先区分(FAX/MAIL)
'*              : vMethod       : 送信方法(FAX/MAIL)
'*              : vContact      : 送信先
'*  戻り値      : 確認結果（true/false）
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afConfirm_Transmit(vDenpyoNo, vSoushinName, vMethod, vContact){

    var xMessage;
    var xSoushinInfo;   <%'受注確定書 or 発注書 %>
    
    if (vSoushinName == "Hacchusaki" ){
        xSoushinInfo = "発注書";
    }else{
        xSoushinInfo = "受注確定書";
    }
    
    xMessage = "下記の内容で" + xSoushinInfo + "を送信してもよろしいですか？\n"
    xMessage = xMessage + "伝票番号：" + vDenpyoNo + "\n"
    xMessage = xMessage + "送信方法：" + vMethod + "\n"
    xMessage = xMessage + "送信先：" + vContact + "\n"
    
    return confirm(xMessage);
}
<%
'************************************************************************
'*	JS関数名    : afShowTransmitLayer
'*	機能概要    : 送信先指定レイヤ表示
'*	引数        : vSoushinName   : 送信先区分
'*	　　        : vMethod        : 送信方法区分
'*	　　        : vFax           : Fax番号
'*	　　        : vMail          : Mailアドレス
'*	　　        : vDenpyoNo      : 伝票番号
'*	　　        : vCreateNouhinbi: 伝票作成時納品日
'*	備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function afShowTransmitLayer(vSoushinName, vMethod, vFax, vMail, vDenpyoNo, vCreateNouhinbi ) {
	
	<%' 明細Div・新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#idTransmitLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,strSoushinName   	    : vSoushinName
		 ,intSoushinMethod      : vMethod
		 ,strFaxNumber   	    : vFax
		 ,strMailAddress   	    : vMail
		 ,strDenpyoNo   	    : vDenpyoNo
		 ,strCreateNouhinbi     : vCreateNouhinbi
		 ,strProcId             : "TNF070"
	}
	asDebugShowMap(xDataMap, "afShowTransmitLayer")
	<%' 明細Div・レイヤ明細Divをクリア '%>
	$("#idTransmitLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idTransmitLayerMeisai").load
		(  "../tnf060/transmit_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {afShowTransmitLayer_CallBack(text, status);}
		);
}
function afShowTransmitLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idTransmitLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiTransmit
'*  機能概要    : 送信実行(ajax)
'*  引数        : vSoushinName   : 送信先区分
'*	　　        : vDenpyoNo      : 伝票番号
'*	　　        : vCreateNouhinbi: 伝票作成時納品日
'*	　　        : vKidouKubun    : 起動区分（0:明細 1:レイヤー）
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asMeisaiTransmit(vSoushinName, vDenpyoNo, vCreateNouhinbi, vKidouKubun) {
	var jLoad = ''          //読み込みdiv
	
	<%'一番上にスクロールさせる %>
	$(window).scrollTop(0);
	
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	$("#divTransmit").hide();
	
	$("#strButtonId").val('idTransmit_' + vSoushinName );
	<%'読み込みdivの設定 %>
	if (vSoushinName == 'Hacchusaki'){
	    jLoad = "#divTransmit_Hacchu";
	} else{
	    jLoad = "#divTransmit_JuchuKakutei";
	}
	<%'受注確定書の送信先 %>
	var xSoushinName = vSoushinName;
	if (vSoushinName == 'JuchuKakutei') {
	    xSoushinName = $("#selJuchuKakuteisaki").val()
	}
	<%'送信先情報の取得（レイヤーから起動時のみ） %>
	var jSoushinMethodKubun = 0;
	var jSoushinsaki        = "";
	if (vKidouKubun == "<%=P_CON_TRANSMIT_KIDOU_KUBUN_LAYER %>"){
	    jSoushinMethodKubun = $("#selTransmitMethod").val();
	    jSoushinsaki        = $("#strTransmitLayer_Soushinsaki").val();
	}
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,strSoushinName   	    : xSoushinName
		 ,strDenpyoNo   	    : vDenpyoNo
		 ,strCreateNouhinbi     : vCreateNouhinbi
		 ,intSoushinMethod      : jSoushinMethodKubun
		 ,strSoushinsaki        : jSoushinsaki
		 ,strProcId             : "TNF070"
	}
	asDebugShowMap(xDataMap, "asMeisaiTransmit")
	<%' 送信処理用Divをクリア %>
	$(jLoad).html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$(jLoad).load
		(  "../tnf060/meisai_ajax_transmit.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiTransmit_CallBack(text, status, vKidouKubun);}
		);
}
function asMeisaiTransmit_CallBack(text, status, vKidouKubun) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    
	    if (vKidouKubun == "<%=P_CON_TRANSMIT_KIDOU_KUBUN_LAYER %>"){
	        <%'レイヤーを閉じる %>
	        cfClosePopup();
	    }
	    switch($("#hidMeisaiTransmitResult").val()){
	        case "<%=P_CON_BATCH_TRANSMIT_UNPROCESSED %>" : <%'未処理 %>
	            <%'処理結果をﾘﾛｰﾄﾞ %>
	            window.setTimeout(asMeisaiTransmit_ReLoad, 5000);
	            break;
	        
	        default: <%'処理終了 %>
	            <%'明細を再読み込み %>
	            $("#hidDenpyoRedispTransmitResult").val($("#hidMeisaiTransmitResult").val());
	            asReDisplayUpdateResult($("#strButtonId").val());
	            break;
	    }
		
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		$("#divTransmit").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
	    afAjaxWaitHide();
	}
	
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiTransmit_ReLoad
'*  機能概要    : 送信処理結果再読み込み(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asMeisaiTransmit_ReLoad() {
	var jLoad = '';          //読み込みdiv
	
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	<%'読み込みdivの設定 %>
	if ($("#strButtonId").val() == "idTransmit_Hacchusaki"){
	    jLoad = "#divTransmit_Hacchu";
	} else{
	    jLoad = "#divTransmit_JuchuKakutei";
	}
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,strSeverName   	    : $("#hidTransmitServerName").val()
		 ,strDenpyoNo           : $("#hidTransmitDenpyoNumber").val()
		 ,strSoushinName        : $("#hidTransmitSoushinName").val()
		 ,strCreateNouhinbi     : $("#hidTransmitCreateNouhinbi").val()
		 ,strTransmitDate       : $("#hidTransmitDate").val()
		 ,strProcId             : "TNF070"
	}
	asDebugShowMap(xDataMap, "asMeisaiTransmit_ReLoad")
	<%' 送信処理用Divをクリア %>
	$(jLoad).html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$(jLoad).load
		(  "../tnf060/meisai_ajax_transmit.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiTransmit_CallBack(text, status, <%=P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI %>);}
		);
}

<%
'************************************************************************
'*	JS関数名    : asExecute_DownLoad
'*	機能概要    : ダウンロード処理
'*	引数        : vDenpyoNumber : 伝票番号
'*	　　        : vCreateNouhinbi: 伝票作成時納品日
'*	            : vDivideKubun  : 伝票分割区分（伝票データの場合は"9"）
'*	備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asExecute_DownLoad(vDenpyoNumber, vCreateNouhinbi) {
    
    <%'一番上にスクロールさせる %>
	$(window).scrollTop(0);
	$("#divDownload").hide();
		
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,strDenpyoNumber  	    : vDenpyoNumber
		 ,strCreateNouhinbi     : vCreateNouhinbi
		 ,intDivideKubun   	    : "<%=P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED %>"
		 ,strProcId             : "TNF070"
	}
	
	asDebugShowMap(xDataMap, "asExecute_DownLoad")
	<%' 送信処理用Divをクリア %>
	$("#divDownload").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divDownload").load
		(  "../tnf040/meisai_ajax_download.asp"
		  , xDataMap
		  , function(text, status) {asExecute_DownLoad_CallBack(text, status);}
		);
}
function asExecute_DownLoad_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    switch($("#hidMeisaiDownloadResult").val()){
	        case "<%=P_CON_BATCH_DOWNLOAD_SUCCESS %>"     : <%'正常終了 %>
	            afAjaxWaitHide();
	            $("#hidDenpyoRedispTransmitResult").val($("#hidMeisaiDownloadResult").val());
	            asReDisplayUpdateResult("idDownload_Hacchusaki");
	            <%'form submit %>
	            frmMeisaiDownload.submit();
	            break;
	        default: <%'異常終了 %>
	            <%'結果表示 %>
	            $("#divDownload").show();
	            afAjaxWaitHide();
	            break;
	    }
		
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
	    afAjaxWaitHide();
	}
	<%' 検索条件入力部非表示化 %>	
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplayUpdateResult
'*  機能概要    : 更新結果再表示処理（送信部）
'*  引数        : vButtonId : 起動ボタンID
'*  備考        : 無し
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
function asReDisplayUpdateResult(vButtonId) {
	var jLoad = '';          //読み込みdiv
	
	<%' 送信部Div・コマンドボタンを非表示 '%>
	$("#divTransmit").hide();
	$("#strButtonId").val(vButtonId);
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow();
	
	<%'読み込みdivの設定 %>
	switch (vButtonId){
	    case "idReTransmit_Hacchu":
	    case "idTransmitLbl_Hacchusaki":
	    case "idTransmit_Hacchusaki":
	    case "idDownload_Hacchusaki":
	        jLoad = "#divTransmit_Hacchu";
	        break;
	    default :
	        jLoad = "#divTransmit_JuchuKakutei";
	        break;
	}
	
	<%'再送信(再ダウンロード)表示ボタン表示化 %>
	if (jLoad == "#divTransmit_Hacchu"){
	    $("#idReTransmit_Hacchu").show();
	} else {
	    $("#idReTransmit_JuchuKakutei").show();
	}
	
	var xDataMap = apRedisplayParameter.getDataMap();
	
	asDebugShowMap(xDataMap, "asReDisplayUpdateResult");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$(jLoad).html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$(jLoad).load
		(  "../tnf070/update_ajax_vbs.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}


// -->
</script>
<%
End Sub
%>
