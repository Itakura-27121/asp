<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    
    If apintShoriMode = P_CON_SHORI_MODE_TANKA_ARAIGAE Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpoCsv", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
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
    apKensakuParameter = cfCreateParameterObj("frmShime");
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
        case "imgCmdZaikoShime":    <%'『在庫締』（コマンド） '%>
        	<%'在庫締画面 '%>
        	frmReload.hidShoriMode.value = "<% = P_CON_SHORI_MODE_ZAIKOSHIME %>";
            frmReload.submit();
            break;
        case "imgCmdTankaAraiGae":  <%'『単価再計算』（コマンド） '%>
            <%'単価再計算画面 '%>
            frmReload.hidShoriMode.value = "<% = P_CON_SHORI_MODE_TANKA_ARAIGAE %>";
            frmReload.submit();
            break;
        case "imgCmdShimeExecute":    <%'『締実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            var strConfirmMsg = "";
            if( $("#strShimebiIsToday").val() == "True" ){
            	strConfirmMsg = $("#strZaikoShimeDate").val() + "の締め日当日ですが、在庫締めを行いますか？";
            }else{
            	strConfirmMsg = $("#strZaikoShimeDate").val() + "の在庫締めを行いますか？";
            }
            
            if (!confirm(strConfirmMsg)) {
                break;
            }
            <%'締実行 '%>
            asExecute_Shime();
            break;
        case "imgCmdTankaAraigaeExecute":    <%'『単価再計算実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            if( $("#intTenpoCsv").val() == null ){
            	alert("<% = Replace(MSG_ERR004,"{0}","店舗名") %>");
            	break;
            }
            if (!confirm($("#strZaikoShimeDate").val() + "の評価単価再計算処理を行いますか？")) {
                break;
            }
            <%'明細更新実行 '%>
            asExecute_Shime();
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'表示初期化処理 '%>
    asInitialize();
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
%>
function asInitialize() {

    <%'コマンドボタンの表示制御 '%>
    $("img[name=imgCmdZaikoShime]").show();
    $("img[name=imgCmdTankaAraiGae]").show();
    <%'コマンド部の横幅調整 '%>
    csSetCommandWidth();
    
    <%'Ajaxのコールバック処理を行う%>
    asExecute_Shime_CallBack("","success");
}



<%'
'************************************************************************
'*  JS関数名    : asExecute_Shime
'*  機能概要    : 締処理(締実行コマンド押下時処理)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
%>
function asExecute_Shime() {
    <%' コマンドボタンを非表示 '%>
    <% If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then %>
        $("img[name=imgCmdShimeExecute]").hide();
    <% Else %>
        $("img[name=imgCmdTankaAraigaeExecute]").hide();
    <% End If %>
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["hidShoriMode"] = "<% = apintShoriMode %>"
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divShimeInfo").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divShimeInfo").load
        (  "../tgf490/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asExecute_Shime_CallBack(text, status);}
        );
}
function asExecute_Shime_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("strLogName");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("intShoriMode");
            apMeisaiParameter.addFormDefById("intKessanDay");
            apMeisaiParameter.addFormDefById("intGatsudoFlg");
            apMeisaiParameter.addFormDefById("strZaikoShimeKitenDay");
            apMeisaiParameter.addFormDefById("strZaikoShimeEndDay");
            if( $("#intShoriMode").val() == "<% = P_CON_SHORI_MODE_TANKA_ARAIGAE %>" && 
                  $("#intShimeStatusNumber").val() != "<% = P_CON_SHIME_STATUS_PROCESSING %>"){
                apMeisaiParameter.addFormDefById("intTenpoCsv");
            }
            apMeisaiParameter.addFormDefById("dateZaikoShimeDate");
            apMeisaiParameter.addFormDefById("dateZaikoShimeDate_Zenkai");
            apMeisaiParameter.addFormDefById("strZaikoShimeDate");
            asConsoleLog("明細ParameterObjの初期化完了");
            
	        if( $("#intShoriMode").val() == "<% = P_CON_SHORI_MODE_TANKA_ARAIGAE %>" && $("#intShimeStatusNumber").val() != "<% = P_CON_SHIME_STATUS_PROCESSING %>"  ){
	        	<%'店舗セレクトの再読み込み '%>
	        	cfLoadSelect_intTenpoCsv();
	        	<%'洗い替えの赤文字メッセージを表示 '%>
	        	if( $("#intKyouseiSyuryoFlg").val() != "1" ){
	        		asShowMessage("<% Response.Write "対象年月の月末棚卸データの評価単価再計算処理を行います。" %>");
	        	}
	        }
	        
			<%' 強制終了している場合はここで処理を抜ける %>
        	if( $("#intKyouseiSyuryoFlg").val() == "1" ){
        		break;
        	}
	        
            if( $("#intShimeStatusNumber").val() == "<% = P_CON_SHIME_STATUS_PROCESSING %>" ){
                <%'(処理継続)10秒後に再度読み込み%>
	            setTimeout( function() {
	                asReDisplay_Shime();
	            }, 10000 );
	        }else{
			    <%' コマンドボタンを表示 '%>
			    <% If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then %>
			        $("img[name=imgCmdShimeExecute]").show();
			    <% Else %>
			        $("img[name=imgCmdTankaAraigaeExecute]").show();
			    <% End If %>
	        }
            break;
        case <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>:
            <%' 締 , 洗い替え  相互実行エラー '%>
            if( $("#intShoriMode").val() == <% = P_CON_SHORI_MODE_ZAIKOSHIME %> ){
            	asShowMessage("<% Response.Write "評価単価再計算処理が行われています。時間をおいて再度実行してください。" %>");
            }else{
            	asShowMessage("<% Response.Write "在庫締め処理が行われています。時間をおいて再度実行してください。" %>");
            	<%'店舗セレクトの再読み込み '%>
            	cfLoadSelect_intTenpoCsv();
            }
            break;
        case <% cwStr(P_CON_SHIME_NOT_EXECUTE) %>:
        	<%' 未来日締めエラー '%>
        	asShowMessage($("#strZaikoShimeDate").val() + "の締処理は実行出来ません。");
            break;
        default:
            <%' エラー '%>
            $("#divShimeInfo").hide();
	        $("#spanSaishinInfoGetFailedMsg").html("最新情報を取得できませんでした。再表示をクリックしてください。");
	        $("#divSaishinInfoGetFailedMsg").show();
            break;
        }
    } else {
        <%' ajaxエラー '%>
        $("#spanSaishinInfoGetFailedMsg").html("最新情報を取得できませんでした。再表示をクリックしてください。");
        $("#divSaishinInfoGetFailedMsg").show();
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divShimeInfo").html(text);
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Shime
'*  機能概要    : 締状況再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
%>
function asReDisplay_Shime() {
    <%'イベント起動元に"Reload_Automatic"をセット '%>
	$("#strSourceId").val("Reload_Automatic");
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asExecute_Shime_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();

    asDebugShowMap(xDataMap, "asReDisplay_Shime");
    <%' 明細をクリア '%>
    $("#divShimeInfo").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divShimeInfo").load
        (  "../tgf490/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asExecute_Shime_CallBack(text, status);}
        );
}

// -->
</script>
<%
End Sub
%>
