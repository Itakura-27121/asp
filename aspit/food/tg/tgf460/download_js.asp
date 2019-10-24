<!-- download_js.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Download
'*	機能概要		: 入荷予定・実績ダウンロード(ダウンロード実行画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Sub asCreateJavascriptHtml_Download()

%>
<script type="text/javascript">
<!--

var apIntervalTimer;
var apAjaxFlag = false;

$(function(){
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgUpdateConfig": <%'検索条件上書き登録処理 '%>
				if (confirm("ダウンロードパターン設定の検索条件を上書きします。\n宜しいですか。")) {
					asOverWriteSearchConfig();
				}
				break;
			case "imgBackToSelect": <%'『戻る』(ボタン) '%>
				asBackToSelect();
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});	
	apIntervalTimer = setInterval("asjCheckDownloadProcess()", 5000);
	asjCheckDownloadProcess();
	$("#idBackToSelect").hide();

	asInitialize(false);
})

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdJoken]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdConvert]").show();
		$("img[name=imgCmdUpdateHistory]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckDownloadProcess
'*	機能概要		: ダウンロード処理進行のチェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asjCheckDownloadProcess() {
	<%'Ajax処理中の場合処理を行わない%>
	if (apAjaxFlag) {
		return;
	}
	apAjaxFlag = true;
	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strSessionID		: "<% = apstrSessionId %>"
		,strCreateDate		: "<% = apstrCreateDate %>"
		,intOverWriteConfig	: 0
	}
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#idDownloadFile").html("");
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#idDownloadFile").load("../tgf460/download_Check_Ajax.asp", dataMap, function(text, status) {asjCheckDownloadProcess_CallBack(text, status);});
}
<%
'************************************************************************
'*	Javascript関数名: asjCheckDownloadProcess_CallBack
'*	機能概要		: ダウンロード処理進行のチェック後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asjCheckDownloadProcess_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		if ($("#download_Check_Status").val() < 100) {
			<%'処理中 %>
		} else {
			<%'処理終了 %>
			clearInterval(apIntervalTimer);
			$("#status_0").hide();
			$("#status_" + $("#download_Check_Status").val()).show();
			if ($("#download_Check_Status").val() == "100") {
				$("#idTrDownloadFile").show();		
			}
			$("#idBackToSelect").show();
		}
	} else if (status == "timeout") {
		<%'タイムアウト %>
		clearInterval(apIntervalTimer);
		$("#status_0").hide();
		$("#status_999").show();
		$("#idBackToSelect").show();
	} else {
		<%'通信失敗 %>
		clearInterval(apIntervalTimer);
		$("#status_0").hide();
		$("#status_9999").show();
		<%	If apblnConst_DebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
		$("#idBackToSelect").show();
	}
	apAjaxFlag = false;
}

function asOverWriteSearchConfig() {

	var dataMap = {
		 strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strSessionID		: "<% = apstrSessionId %>"
		,strCreateDate		: "<% = apstrCreateDate %>"
		,intOverWriteConfig	: 1
		,intPatternCd		: $("#hidPatternCd").val()
	}					
	$("#idDownloadFile").html("");
	$("#idDownloadFile").load
		(  "../tgf460/download_Check_Ajax.asp"
		  , dataMap
		  , function(text, status) {asOverWriteSearchConfig_CallBack(text, status);}
		);						
}

function asOverWriteSearchConfig_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 %>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		$("#status_0").hide();
		$("#status_100").hide();
		$("#status_998").hide();
		$("#status_999").hide();
		$("#status_9999").hide();
		$("#insertConfig").show();
		$("img[name=imgUpdateConfig]").hide();
	} else if (status == "timeout") {
		<%'タイムアウト %>
		$("#status_0").hide();
		$("#status_100").hide();
		$("#status_998").hide();
		$("#status_9999").hide();
		$("#insertConfig").hide();
		$("#status_999").show();
		$("#idBackToSelect").show();
	} else {
		<%'通信失敗 %>
		$("#status_0").hide();
		$("#status_100").hide();
		$("#status_998").hide();
		$("#status_999").hide();
		$("#insertConfig").hide();
		$("#status_9999").show();
		<%	If apblnConst_DebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
		$("#idBackToSelect").show();
	}
	apAjaxFlag = false;
}

<%
'************************************************************************
'*  JS関数名    : asBackToSelect
'*  機能概要    : 戻るボタン押下処理
'*  引数        : vPatternCd : ﾊﾟﾀｰﾝCD
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asBackToSelect() {
	
	//$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_BACK_TO_SELECT%>" );
	document.frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_BACK_TO_SELECT%>";
	<%' 明細Divをクリア '%>
	document.frmConfig.submit();
}


// -->
</script>
<%
End Sub
%>