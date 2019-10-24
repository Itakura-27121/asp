<!-- download_js.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Download
'*	機能概要		: 生産管理データダウンロード(ダウンロード実行画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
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
			case "imgBackToSelect": <%'『戻る』(ボタン) '%>
				asBackToSelect();
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});	
	apIntervalTimer = setInterval("asjCheckDownloadProcess()", 5000);
	asjCheckDownloadProcess();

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
	var xDataMap = {
		strCreateDate		: "<% cwStr(apstrWorkCreateDate) %>"
	}
	<%'Ajax処理実行  timeoutの設定は3分%>
	$("#idDownloadFile").html("");
	csAspitLoad({
	    selector   : "#idDownloadFile"
        ,name       : "asjCheckDownloadProcess"
        ,url        : "../tcf060/downloadAjax_StatusCheck.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asjCheckDownloadProcess_success
        ,error      : asjCheckDownloadProcess_error
        ,complete   : asjCheckDownloadProcess_complete
	});

}


function asjCheckDownloadProcess_success(responseText, textStatus, jqXHR) {
    if (textStatus == "success") {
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
    } else {
        <%'タイムアウト %>
        clearInterval(apIntervalTimer);
        $("#status_0").hide();
        $("#status_999").show();
        $("#idBackToSelect").show();
    }
}

function asjCheckDownloadProcess_error(responseText, textStatus, jqXHR) {
    <%'通信失敗 %>
    clearInterval(apIntervalTimer);
    $("#status_0").hide();
    $("#status_9999").show();
    <%	If agblnDebugMode Then %>
    alert(text.substring(responseText.length - 1000));
    <%	End If %>
    $("#idBackToSelect").show();
}

function asjCheckDownloadProcess_complete(responseText, textStatus, jqXHR) {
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

	document.frmConfig.hidShoriMode.value = "<% cwStr(P_CON_SHORI_MODE_KENSAKU) %>";
	<%' 明細Divをクリア '%>
	document.frmConfig.submit();
}


// -->
</script>
<%
End Sub
%>