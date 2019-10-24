<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;

var apSetTimeout;
<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    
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
        case "imgCmdUpdateHistory":    <%' 『アップロード履歴』（コマンド） '%>
            <%'一番上にScrollTopさせる'%>
				$(window).scrollTop(0);
				
            <%'アップロード履歴レイヤ表示'%>
            asOpenPopupUploadHistoryLayer("",false);
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    // コマンドボタンの表示制御
    $("img[name=imgCmdUpload]").show();
    $("img[name=imgCmdUpdateHistory]").show();
	
    // コマンド部の横幅調整
    csSetCommandWidth();
	
    // アップロードレイヤーを初期表示
    $("img[name=imgCmdUpload]").click();
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>




<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
%>
function asChangeKensakuDisplay() {
    if (document.getElementById('divJoken').style.display == 'none'){
        //表示させる
        asSetKensakuDisplay(1);
    } else {
        //非表示にする
        asSetKensakuDisplay(0);
    }
}

<%
'************************************************************************
'*  JS関数名    : asSetKensakuDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0:非表示化、0以外:表示化
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
    if (vFlg == 0){
        document.getElementById('divJoken').style.display = 'none';
        //画像はOPENの画像に
        document.imgBtnSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TN%>';
        document.imgBtnSearchLayer.alt = '出力条件変更';
        document.imgBtnSearchLayer.title = '出力条件変更';
    }else{
        $("#idMainWrapper").css("display","");
        $("#divJoken").toggle()
        document.getElementById('divJoken').style.display = 'block';
        //画像はCLOSEの画像に
        document.imgBtnSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TN%>';
        document.imgBtnSearchLayer.alt = '出力条件指定';
        document.imgBtnSearchLayer.title = '出力条件指定';
    }
}
<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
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
        ,url        : "../tnf090/upload_layer_ajax.asp"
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
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId, vReloadFlg) {
    if ($("#idUploadHistoryLayer").css("display") == "none" && vReloadFlg) {
        clearTimeout(apSetTimeout);
        return false;
    }
    if (vstrShoriId == undefined) {
        vstrShoriId = "0"
    }
    // 明細Divをクリア
    if (vReloadFlg == false) {
        $("#idUploadLayer").hide();
        $("#idUploadHistoryLayerMeisai").html("");
    }


    
    // ajaxWait画像を表示
    afAjaxWaitShow()
    // Ajax実行

    var xDataMap = {
        strLogName		: "<% = agstrLogName %>"
		, strShoriId		: vstrShoriId
    }
    asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer")

    csAspitLoad({
        selector   : "#idUploadHistoryLayerMeisai"
        ,name       : "asOpenPopupUploadHistoryLayer"
        ,url        : "../tnf090/uploadHistory_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // レイヤーを表示
            asShowLayer("idUploadHistoryLayer");
            var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
            if (xReloadShoriId != "0") {
                // 5秒後にリロード
                apSetTimeout = window.setTimeout("asOpenPopupUploadHistoryLayer(" + xReloadShoriId + ", true)", 5000);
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
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.4 No.15_044 国分発注代行アップロード 新規作成 by末永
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
