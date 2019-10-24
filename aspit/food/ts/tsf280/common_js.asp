<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 共通ののJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>
var agblnDebugMode = <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>;
var agstrLogName = "<% cwStr(agstrLogName) %>";
var PROCID = "<% cwStr(SESSION("PROCID")) %>";
$(function(){
	
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdUpload":    <%'『アップロード』（コマンド） '%>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);
				
                <%'アップロードレイヤ表示'%>
                asOpenPopupUploadLayer();
                break;

            case "imgCmdUploadHistory":    <%' 『アップロード履歴』（コマンド） '%>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);

                asOpenPopupUploadHistoryLayer(1);
                break;
            case "imgCmdPattern": <%'『パターン設定』（コマンド）'%>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);
                <%'処理モードをセット '%>
                document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
                document.frmReload.submit();	

                break;
            case "imgCmdConvert": <%'『変換表設定』（コマンド）'%>
                <%'一番上にScrollTopさせる'%>
                $(window).scrollTop(0);

                document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_CONVERT%>";
                document.frmReload.submit();

                break;
            case "imgCmdFileLayoutDownload":	<%'ファイルレイアウトダウンロード%>
                location.href="仕入ファイルアップロードフォーマット.csv";
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
	// コマンド部の横幅調整
	csSetCommandWidth();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asOpenPopupUploadLayer() {
    // 明細Divをクリア
    $("#idUploadLayerMeisai").html("");
    $("#idUploadLayer").hide();
    // ajaxWait画像を表示
    afAjaxWaitShow()
    // Ajax実行
    var xDataMap = {
        strLogName      : "<% = agstrLogName %>"
    }
    asDebugShowMap(xDataMap, "asOpenPopupUploadLayer")

    csAspitLoad({
        selector   : "#idUploadLayerMeisai"
        ,name       : "asOpenPopupUploadLayer"
        ,url        : "../tsf280/upload_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // レイヤーを表示
            asShowLayer("idUploadLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            asShowMessage("<%= MSG_ERR057%>");
            <%If agblnDebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });

}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : 起動区分 1:履歴ボタン、2:再表示
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vStartKbn) {
    if (vStartKbn == "2" && window.apSetTimeout != null) {
        clearTimeout(apSetTimeout);
        if ($("#idUploadHistoryLayer").css("display") == "none") {
            return false;
        }
    }
    // 明細Divをクリア
    $("#idUploadLayer").hide();
    $("#idUploadHistoryLayerMeisai").html("");



    
    // ajaxWait画像を表示
    afAjaxWaitShow()
    // Ajax実行

    var xDataMap = {
        strLogName		: "<% = agstrLogName %>"
    }
    asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer")

    csAspitLoad({
        selector   : "#idUploadHistoryLayerMeisai"
        ,name       : "asOpenPopupUploadHistoryLayer"
        ,url        : "../tsf280/uploadHistory_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // レイヤーを表示
            asShowLayer("idUploadHistoryLayer");
            var xReloadFlg = $("#hidReloadFlg").val();
            if (xReloadFlg == "1") {
                // 5秒後にリロード
                apSetTimeout = window.setTimeout("asOpenPopupUploadHistoryLayer(2)", 5000);
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            asShowMessage("<%= MSG_ERR057%>");
            <%If agblnDebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });


}

<%
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : ファイルダウンロード処理
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:更新結果ファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
    $("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
    $("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
    frmUploadHistoryLayer_DownloadFile.submit();
}

// -->
</script>
<%
End Sub
%>