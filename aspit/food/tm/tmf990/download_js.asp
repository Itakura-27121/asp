<!-- download_js.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	関数名			: Sub asCreateJavascriptHtml_Download
'*	機能概要		: メニューマスタUL/DL(ダウンロード実行画面)のJavaScript関数定義
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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
    $("img.img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);

        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
		    case "imgBack" : <%'『戻る』（ボタン）' %>
				asBackToSelect();		
		        break;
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdJoken]").show();
		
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
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asjCheckDownloadProcess() {

    <%'Ajax処理中の場合処理を行わない%>
    if (apAjaxFlag) {
        return;
    }

    apAjaxFlag = true;
    var xDataMap = {
        strSessionProcID	: "<% = SESSION("PROCID") %>"
		,strSessionID		: "<% = apstrSessionId %>"
		,strCreateDate		: "<% = apstrCreateDate %>"
		,strFileNm		    : "<% = apstrFileNm %>"
		,strPathNm		    : "<% = apstrPathName %>"
}

	<%'Ajax処理実行  timeoutの設定は3分%>
$("#idDownloadFile").html("");

    csAspitLoad({
    selector   : "#idDownloadFile"
   ,name       : "asjCheckDownloadProcess"
   ,url        : "../tmf990/download_Check_Ajax.asp"
   ,data       : xDataMap
   ,procid     : "<% cwStr(SESSION("PROCID")) %>"
   ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
       if ($("#download_Check_Status").val() < 1) {
           <%'処理中 %>
       } else {
           <%'処理終了 %>
           clearInterval(apIntervalTimer);
           $("#status_0").hide();
           $("#status_" + $("#download_Check_Status").val()).show();
           if ($("#download_Check_Status").val() == "1") {
               $("#idTrDownloadFile").show();		
           }
           $("img[name=imgBack]").show();
        }
   }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%'通信失敗 %>
            clearInterval(apIntervalTimer);
            $("#status_0").hide();
            $("#status_9999").show();
            <%	If apblnConst_DebugMode Then %>
            alert(text.substring(text.length - 1000));
            <%	End If %>

            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            apAjaxFlag = false;
        }
    });
}

<%'
'************************************************************************
'*	Javascript関数名: asBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 藤本
'************************************************************************
%>
function asBackToSelect() {
    frmBackDefaultWithParam.submit();
}

// -->
</script>
<%
End Sub
%>