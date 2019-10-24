<!-- Rev13.9.24 layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub asCreateJavascriptHtml_CatalogLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_CatalogLayer() 
'*  版数        : 001
'*  機能概要    : レイヤーのJavascriptを出力する(カタログ)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 13.8.8   国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24  項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  SFP050でCSVダウンロード不可なので修正 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

// カタログレイヤーにメッセージを表示する
function afDisplayMessage_CatalogLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idDownloadLayerMessage").show();
	$("#idDownloadLayerMessage").html(xHtml);
	
	$("#idDownloadLayerMeisai").hide();
	$("#idCatalogLayerMeisai").hide();
	// Wait画像非表示
	afAjaxWaitHide();
}

//-------------------------------------------------------------
// Ajax:カタログレイヤー表示
//-------------------------------------------------------------
function afAjax_ReloadCatalogLayer() {
    $("#idCatalogLayerMeisai").show();
    $("#idDownloadLayerMessage").hide();
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax処理
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idCatalogLayerMeisai").load
		(  "../sff050/ajax_reload_layer_catalog.asp"
		 , {  hidShiiresakiCode : '<%= Session("wk_ComCd")%>' 
			<%If SESSION("PROCID") <> P_CON_PGID_SSO Then%>
			, hidProgramGroupOutFlg : '1'
			<%Else%>
			, hidProgramGroupOutFlg : '0'
			<%End If%>
		   }
         , function(text, status) {afAjax_ReloadCatalogLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadCatalogLayer_CallBack(text, status) {
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	<% If SESSION("PROCID") = P_CON_PGID Then %>
	// ダウンロードレイヤー表示
	afDisplayLayer("idDownloadLayer");
	<% End If %>
<%'	// カタログレイヤー表示 %>
<%'	afDisplayLayer("idCatalogLayer"); %>
	// 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			default:
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
}

//-------------------------------------------------------------
// Ajax:ダウンロード対象の検索処理
//        ※ダウンロードレイヤーの『出力』ボタン押下により起動
//-------------------------------------------------------------
var xCatalogLayerId;
function afAjax_ExecuteSearch_Catalog(xId) {
	xCatalogLayerId = xId;
	
	// メッセージ表示
	afDisplayMessage_CatalogLayer("少々お待ち下さい");
	// Wait画像表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_execute_search_download.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKoumokuSentaku : '0'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
			, hidMeisaiKubun    : '<%= P_CON_MEISAI_KUBUN_SHOHIN%>'
			, hidSearchTarget   : $("#selSearchTarget").val()
			, hidOrderKubun     : $("select[name=selOrderKubun]").val()
			, hidOrderTarget    : $("input[name=rdoOrderTarget]:checked").val()
			, hidJyokenId       : '<%= apJyoken_JyokenId%>'
			, hidWorkDeleteFlag : '1'
			<%Call asCreateHtml_AjaxPost_AllJyoken()%>
			<%Else%>
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidMeisaiKubun    : '<%= Trim(CStr(Request("hidMeisaiKubun")))%>'
			, hidSearchTarget   : '<%= Trim(CStr(Request("hidSearchTarget")))%>'
			, hidOrderKubun     : '<%= Trim(CStr(Request("hidOrderKubun")))%>'
			, hidOrderTarget    : '<%= Trim(CStr(Request("hidOrderTarget")))%>'
			, hidJyokenId       : '0'
			, hidWorkDeleteFlag : '0'
			<%End If%>
		   }
	     , function(text, status) {afAjax_ExecuteSearch_Catalog_CallBack(text, status);}
	    );
}
function afAjax_ExecuteSearch_Catalog_CallBack(text, status) {

    
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_CatalogLayer("<%= MSG_ERR001%>");
				break;
			case -50:	// DL可能件数オーバー
				afDisplayMessage_CatalogLayer("EXCEL出力可能商品数は、" + "<%= P_CON_MAX_CATALOG_COUNT %>" + "件までです。条件を絞り込んでください。");
				break;
			case -10:	// 検索データ無し
				afDisplayMessage_CatalogLayer("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				afAjax_KickCatalogExe('1'); // ← カタログ出力処理バッチをキックする
				break;
		}
	} else {
		afDisplayMessage_CatalogLayer("<%= MSG_ERR001%>");
	}
}


//-------------------------------------------------------------
// Ajax:カタログ出力処理バッチのキック
//-------------------------------------------------------------
var xCatalogReloadCount=0;
var xKickDateTime='';
function afAjax_KickCatalogExe(xInitFlag) {
	if (xInitFlag == '1') {
		xCatalogReloadCount = 0;
		// 現在日時を取得
		var xDate = new Date();
		xKickDateTime = '';
		xKickDateTime += xDate.getYear();
		xKickDateTime += ('00' + (xDate.getMonth() + 1)).slice(-2);
		xKickDateTime += ('00' + (xDate.getDate() + 1)).slice(-2);
		xKickDateTime += ('00' + (xDate.getHours() + 1)).slice(-2);
		xKickDateTime += ('00' + (xDate.getMinutes() + 1)).slice(-2);
		xKickDateTime += ('00' + (xDate.getSeconds() + 1)).slice(-2);
	}
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	//alert(xInitFlag);
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_catalog_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidKickDateTime   : xKickDateTime
			, hidPatternId      : xCatalogLayerId
			, hidKaikeiTanni    : $("#hidKaikeiTanni").val()
             
			, hidKijyunDate     : $("#hidKijyunDate").val()
			, hidPhase          : xInitFlag
		    , hidGamenmei       : afAjaxSearch_EscapeSJIS($("#idGamenmei").val())
		   }
         , function(text, status) {afAjax_KickCatalogExe_CallBack(text, status);}
        );
}
function afAjax_KickCatalogExe_CallBack(text, status) {

	if (!csSessionCheck_Ajax(text)) {return;}
	
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_CatalogLayer("<%= MSG_ERR001%>");
				break;
			case -10:	// 処理中
				xCatalogReloadCount += 1
				if (xCatalogReloadCount < <%= P_CON_BATCH_CHECK_COUNT%>) {
					window.setTimeout("afAjax_KickCatalogExe('0');", <%= P_CON_BATCH_CHECK_RANGE%>);
				} else {
					afDisplayMessage_CatalogLayer("<%= MSG_ERR001%>");
				}
				break;
			default:	// 正常終了
				afDisplayMessage_CatalogLayer("ファイル作成処理終了");
				$("#hidCatalogPatternId").val(xCatalogLayerId);
				$("#hidCatalogKickDateTime").val(xKickDateTime);
				frmCatalog.submit(); //← ファイル取得フォームをサブミット
				break;
		}
	} else {
		afDisplayMessage_CatalogLayer("<%= MSG_ERR001%>");
	}
}



// -->
</script>
<%
End Sub
%>

<%
Sub asCreateJavascriptHtml_DownloadLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_DownloadLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(ダウンロード)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev 13.8.8 国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'************************************************************************
%>
<script type="text/javascript">
<!--

// ダウンロードレイヤーにメッセージを表示する
function afDisplayMessage_DownloadLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idDownloadLayerMessage").show();
	$("#idDownloadLayerMessage").html(xHtml);
	
	$("#idDownloadLayerMeisai").hide();
	$("#idCatalogLayerMeisai").hide();
	// Wait画像を非表示
	afAjaxWaitHide();
}

//-------------------------------------------------------------
// Ajax:ダウンロードレイヤー表示
//-------------------------------------------------------------
function afAjax_ReloadDownloadLayer() {
	<% If SESSION("PROCID") = P_CON_PGID Then %>
	$("#idDownloadLayerMeisai").hide();
	<% Else %>
	$("#idDownloadLayerMeisai").show();
	$("#idDownloadLayerMessage").hide();
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	$("#idDownloadLayerMeisai").load
		(  "../sff050/ajax_reload_layer_download.asp"
		 , {  hidShiiresakiCode : '<%= Session("wk_ComCd")%>' 
			<%If SESSION("PROCID") <> P_CON_PGID_SSO Then%>
			, hidProgramGroupOutFlg : '1'
			<%Else%>
			, hidProgramGroupOutFlg : '0'
			<%End If%>
		   }
		 , function(text, status) {afAjax_ReloadDownloadLayer_CallBack(text, status);}
		);

	<% End If %>
}
function afAjax_ReloadDownloadLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	
	// ダウンロードレイヤー表示
	afDisplayLayer("idDownloadLayer");
	//出力区分をselect-oputionのnameに持たせて判断
        if ($("#selDownloadPattern option:selected").attr("name") == <%= P_CON_CSV_DOWNLOAD_KUBUN_ZENKOUMOKU%>){
            $("#linkSelectDownload").show();
        }else{
            $("#linkSelectDownload").hide();
        }
	
	// 出力フォーマットの選択変更時処理
	$("#selDownloadPattern").change(function() {
        //出力区分をselect-oputionのnameに持たせて判断
        if ($("#selDownloadPattern option:selected").attr("name") == <%= P_CON_CSV_DOWNLOAD_KUBUN_ZENKOUMOKU%>){
            $("#linkSelectDownload").show();
        }else{
            $("#linkSelectDownload").hide();
        }
    })

    // 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			default:
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
    
}


//-------------------------------------------------------------
// Ajax:ダウンロード対象の検索処理
//        ※ダウンロードレイヤーの『出力』ボタン押下により起動
//-------------------------------------------------------------
var xDownloadLayerId;
var xShuturyokuKubun;
function afAjax_ExecuteSearch_Download(xId) {
	xDownloadLayerId = xId;
	// ダウンロードレイヤーで選択された出力フォーマットの出力区分を取得
	xShuturyokuKubun = $("#selDownloadPattern option:selected").attr("name");
	
	// メッセージ表示
	afDisplayMessage_DownloadLayer("少々お待ち下さい");
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_execute_search_download.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKoumokuSentaku : '0'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
			, hidMeisaiKubun    : '<%= P_CON_MEISAI_KUBUN_SHOHIN%>'
			, hidSearchTarget   : $("#selSearchTarget").val()
			, hidOrderKubun     : $("select[name=selOrderKubun]").val()
			, hidOrderTarget    : $("input[name=rdoOrderTarget]:checked").val()
			, hidJyokenId       : '<%= apJyoken_JyokenId%>'
			, hidWorkDeleteFlag : '1'
			<%Call asCreateHtml_AjaxPost_AllJyoken()%>
			<%Else%>
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidMeisaiKubun    : '<%= Trim(CStr(Request("hidMeisaiKubun")))%>'
			, hidSearchTarget   : '<%= Trim(CStr(Request("hidSearchTarget")))%>'
			, hidOrderKubun     : '<%= Trim(CStr(Request("hidOrderKubun")))%>'
			, hidOrderTarget    : '<%= Trim(CStr(Request("hidOrderTarget")))%>'
			, hidJyokenId       : '0'
			, hidWorkDeleteFlag : '0'
			<%End If%>
		   }

		   
	     , function(text, status) {afAjax_ExecuteSearch_Download_CallBack(text, status);}
	    );
}
function afAjax_ExecuteSearch_Download_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			case -50:	// DL可能件数オーバー
				afDisplayMessage_DownloadLayer("CSV出力可能商品数は、" + "<%= P_CON_MAX_DOWNLOAD_COUNT %>" + "件までです。条件を絞り込んでください。");
				break;
			case -10:	// 検索データ無し
				afDisplayMessage_DownloadLayer("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				afAjax_KickDownloadExe('1'); // ← ダウンロード処理バッチをキックする
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
}


//-------------------------------------------------------------
// Ajax:ダウンロード処理バッチのキック
//-------------------------------------------------------------
function afAjax_KickDownloadExe(xInitFlag) {
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_download_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidPatternId      : xDownloadLayerId
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidKijyunDate     : $("#hidKijyunDate").val()
			, hidPhase          : xInitFlag
			, hidKoumokuSentaku : '0'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			, hidJICode          : ''	
		    , hidGamenmei       : afAjaxSearch_EscapeSJIS($("#idGamenmei").val())             
		   }
         , function(text, status) {afAjax_KickDownloadExe_CallBack(text, status);}
        );
}
function afAjax_KickDownloadExe_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			case -10:	// 処理中
				window.setTimeout("afAjax_KickDownloadExe('0');", <%= P_CON_BATCH_CHECK_RANGE%>);
				break;
			default:	// 正常終了
				afDisplayMessage_DownloadLayer("ファイル作成処理終了");
				$("#hidDownloadPatternId").val(xDownloadLayerId);
				frmDownload.submit(); //← ファイル取得フォームをサブミット
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
}

// -->
</script>
<%
End Sub
%>

<%
Sub asCreateJavascriptHtml_SelectDownloadLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_SelectDownloadLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(項目選択ダウンロード)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 13.9.24 新規作成 by 成尾
'************************************************************************
%>
<script type="text/javascript">
<!--
//-------------------------------------------------------------
// 項目選択ダウンロードレイヤーにメッセージを表示する
//-------------------------------------------------------------
function afDisplayMessage_SelectDownloadLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idSelectDownloadLayerMeisai").hide();
	$("#idSelectDownloadLayerMessage").html(xHtml);
	
	
	// Wait画像を非表示
	afAjaxWaitHide();
}

//-------------------------------------------------------------
// Ajax:項目選択ダウンロードレイヤー表示
//-------------------------------------------------------------
function afAjax_ReloadSelectDownloadLayer() {
	$("#idDownloadLayer").hide();
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idSelectDownloadLayerMeisai").load
		(  "../sff050/ajax_reload_layer_selectdownload.asp"
		 , {  hidShiiresakiCode : '<%= Session("wk_ComCd")%>' 
			<%If SESSION("PROCID") <> P_CON_PGID_SSO Then%>
			, hidProgramGroupOutFlg : '1'
			<%Else%>
			, hidProgramGroupOutFlg : '0'
			<%End If%>
			, hidPatternID : $("#selDownloadPattern").val()
		   }
         , function(text, status) {afAjax_ReloadSelectDownloadLayer_CallBack(text, status);}
        );
}
//-------------------------------------------------------------
// Ajax:コールバック
//-------------------------------------------------------------
function afAjax_ReloadSelectDownloadLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	
	
	
	// 項目選択ダウンロードレイヤー表示
	afDisplayLayer("idSelectDownloadLayer");
	
	// 出力ボタンを表示
	$(".SelectDownloadOutputButton").show();
	
	// チェック項目数カウント処理
	afAjax_KoumokuSentakuCount();
	
	// 全選択押下時
    $(".AllKoumokuCheckBox").click(function(){
        afAjax_KoumokuSentakuCount();
    });
	
	// 項目選択時
    $(".KoumokuCheckBox").click(function(){
        afAjax_KoumokuSentakuCount();
    });
    
    // 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
			    $("#SelectdownloadOutputButtomUpper").hide();
			    $("#SelectdownloadOutputButtomlower").hide()
			    $("#SelectdownloadCloseButtomlower").hide();
				afDisplayMessage_SelectDownloadLayer("<%= MSG_ERR001%>");
				break;
			default:
				break;
		}
	} else {
		afDisplayMessage_SelectDownloadLayer("<%= MSG_ERR001%>");
	}
    
    
}
//-------------------------------------------------------------
// Ajax:選択項目数カウント表示
//-------------------------------------------------------------
function afAjax_KoumokuSentakuCount(){
    n = $("input.KoumokuCheckBox:checkbox:checked").length;
    $("#idSentakuKoumokusu").empty();
    $("#idSentakuKoumokusu").append("選択項目数：" + n);
}
//-------------------------------------------------------------
// Ajax:指定Div領域の表示切り替え
//-------------------------------------------------------------
function afAjax_ReloadSelectDownloadLayer_toggle(id){

		// 基本属性DIV表示切替
		$("#idLargeSegmentToggleBlock_" + id).toggle();
		// ボタン表示切替
		if ($(".SelectDownloadZokuseiButton_" + id).attr("src").indexOf("open") != -1) {
			$(".SelectDownloadZokuseiButton_" + id).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>");
		} else {
			$(".SelectDownloadZokuseiButton_" + id).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_OPEN%>");
		}
}
//-------------------------------------------------------------
// Ajax:指定Div領域のチェック切り替え
//-------------------------------------------------------------
function afAjax_ReloadSelectDownloadLayer_AllCheck(id){

    // 全選択チェック変更時処理
		var xCheked = $("#idKoumokuCheckBox_" +id).attr("checked");
		$(this).each(function(){
			if (xCheked == true) {
				$("#idLargeSegmentToggleBlock_" +id + " input.KoumokuCheckBox").attr("checked", true);
			} else {
				$("#idLargeSegmentToggleBlock_" +id + " input.KoumokuCheckBox").removeAttr("checked");
			}
		});
	
}

function afAjax_ReloadSelectDownloadLayer_AllCheckStateCheck(id){
    var xCheked = $("#idKoumokuCheckBox_" +id).attr("checked");
    if (xCheked == true) {
        $("#idKoumokuCheckBox_" +id).attr("checked", false);
        }
}
//-------------------------------------------------------------
// Ajax:選択一括解除
//-------------------------------------------------------------
function afAjax_SentakuIkkatsuKaijo(){
    $(".AllKoumokuCheckBox").removeAttr("checked");
    $(".KoumokuCheckBox").removeAttr("checked");
    //全選択押下時、初期化イベント(項目数計算)
    afAjax_KoumokuSentakuCount();
}



//-------------------------------------------------------------
// Ajax:項目選択ダウンロード対象の検索処理
//        ※項目選択ダウンロードレイヤーの『出力』ボタン押下により起動
//-------------------------------------------------------------
function afAjax_ExecuteSearch_SelectDownload(xId) {

    xShuturyokuKubun = $("#selDownloadPattern option:selected").attr("name");
	xDownloadLayerId = xId;
	$(window).scrollTop(0);
	// 入力チェック（出力項目の選択が一つ以上あるかどうか）
	n = $("input.KoumokuCheckBox:checkbox:checked").length;
	if (n == 0){
	    alert("ダウンロード項目を選択してください");
	    return;
	}
	
	// 出力ボタンを非表示
	$("#idSelectDownloadLayer").hide();
	
	// メッセージ表示
	afDisplayMessage_DownloadLayer("少々お待ち下さい");
	$("#idDownloadLayer").show();
	// Wait画像表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_execute_search_download.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKoumokuSentaku : '1'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
			, hidMeisaiKubun    : '<%= P_CON_MEISAI_KUBUN_SHOHIN%>'
			, hidSearchTarget   : $("#selSearchTarget").val()
			, hidOrderKubun     : $("select[name=selOrderKubun]").val()
			, hidOrderTarget    : $("input[name=rdoOrderTarget]:checked").val()
			, hidJyokenId       : '<%= apJyoken_JyokenId%>'
			, hidWorkDeleteFlag : '1'
			<%Call asCreateHtml_AjaxPost_AllJyoken()%>
			<%Else%>
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidMeisaiKubun    : '<%= Trim(CStr(Request("hidMeisaiKubun")))%>'
			, hidSearchTarget   : '<%= Trim(CStr(Request("hidSearchTarget")))%>'
			, hidOrderKubun     : '<%= Trim(CStr(Request("hidOrderKubun")))%>'
			, hidOrderTarget    : '<%= Trim(CStr(Request("hidOrderTarget")))%>'
			, hidJyokenId       : '0'
			, hidWorkDeleteFlag : '0'
			<%End If%>
		   }
	     , function(text, status) {afAjax_ExecuteSearch_SelectDownload_CallBack(text, status);}
	    );
}
function afAjax_ExecuteSearch_SelectDownload_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 結果に応じてメッセージ表示
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			case -50:	// DL可能件数オーバー
				afDisplayMessage_DownloadLayer("CSV出力可能商品数は、" + "<%= P_CON_MAX_DOWNLOAD_COUNT %>" + "件までです。条件を絞り込んでください。");
				break;
			case -10:	// 検索データ無し
				afDisplayMessage_DownloadLayer("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				afAjax_KickSelectDownloadExe('1');
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
}


//-------------------------------------------------------------
// Ajax:項目選択ダウンロード処理バッチのキック
//-------------------------------------------------------------
function afAjax_KickSelectDownloadExe(xInitFlag) {
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// 選択された項目の項目番号を配列に格納
	var xSentakuKoumokuNos=[];
    $('[class="KoumokuCheckBox"]:checked').each(function(){
      xSentakuKoumokuNos.push($(this).val());
    });
    xSentakuKoumokuNo = xSentakuKoumokuNos.join(", ");
	
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_download_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidPatternId      : xDownloadLayerId
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidKijyunDate     : $("#hidKijyunDate").val()
			, hidPhase          : xInitFlag
			, hidKoumokuSentaku : "1"
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			, hidSentakuKoumoku : xSentakuKoumokuNo
		    , hidGamenmei       : afAjaxSearch_EscapeSJIS($("#idGamenmei").val())		   
		   }
         , function(text, status) {afAjax_KickSelectDownloadExe_CallBack(text, status);}
        );
}
function afAjax_KickSelectDownloadExe_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
				break;
			case -10:	// 処理中
				window.setTimeout("afAjax_KickDownloadExe('0');", <%= P_CON_BATCH_CHECK_RANGE%>);
				break;
			default:	// 正常終了
				afDisplayMessage_DownloadLayer("ファイル作成処理終了");
				frmDownload.submit();
				break;
		}
	} else {
		afDisplayMessage_DownloadLayer("<%= MSG_ERR001%>");
	}
}

// -->
</script>
<%
End Sub
%>


<%
Sub asCreateJavascriptHtml_HanbaiJissekiLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_HanbaiJissekiLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(販売実績)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	// 会計単位セレクト変更時処理
	$("#selHanbaiJisseki_KaikeiTanni").live("change", function(){
		afAjax_ReloadShishaSelect($(this).val());
	})
	// キーアップ時処理
	$("#selHanbaiJisseki_KaikeiTanni").live("keyup", function(e){
		switch (e.keyCode) {
			case 38: // 『↑』押下時
			case 40: // 『↓』押下時
				$(this).trigger("change");
				break;
		}
	});
})


//-------------------------------------------------------------
// Ajax:販売実績レイヤー(ヘッダ部)表示
//-------------------------------------------------------------
function afAjax_ReloadHanbaiJissekiHeaderLayer() {
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idHanbaiJissekiLayerHeader").load
		(  "../sff050/ajax_reload_layer_hanbai_jisseki_header.asp"
		 , {  hidShiiresakiCode  : '<%= Session("wk_ComCd")%>' 
		    , hidInitKaikeiTanni : '<%= Trim(CStr(Request("hidKaikeiTanni")))%>'
		   }
         , function(text, status) {afAjax_ReloadHanbaiJissekiHeaderLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadHanbaiJissekiHeaderLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Ajax処理成功時 ⇒ 支社セレクトの再読込みを実行
	if (status == "success") {
		afAjax_ReloadShishaSelect($("#selHanbaiJisseki_KaikeiTanni").val());
	} else {
		// Wait画像非表示
		afAjaxWaitHide();
	}
}

//-------------------------------------------------------------
// Ajax:支社セレクト再生成
//-------------------------------------------------------------
function afAjax_ReloadShishaSelect(xKaikeiTanni) {
	// 支社セレクト非活性
	$("#selHanbaiJisseki_Shisha").attr("disabled", "disabled");
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#selHanbaiJisseki_Shisha").load
		(  "../sff050/ajax_reload_select_shisha.asp"
		 , {  hidKaikeiTanni    : xKaikeiTanni
			, hidShiiresakiCode : '<%= Session("wk_ComCd")%>'
           }
         , function(text, status) {afAjax_ReloadShishaSelect_CallBack(text, status);}
        );
}
function afAjax_ReloadShishaSelect_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Ajax処理成功時 ⇒ 支社セレクトの非活性解除
	if (status == "success") {
		$("#selHanbaiJisseki_Shisha").removeAttr("disabled");
		$("#selHanbaiJisseki_Shisha").trigger("change");
	} else {
		// Wait画像非表示
		afAjaxWaitHide();
	}
	// 販売実績レイヤーが未表示の場合 ⇒ 明細部の読み込み実行
	if ($("#idHanbaiJissekiLayer").css("display") == "none") {
		afAjax_ReloadHanbaiJissekiMeisaiLayer();
	}
}

//-------------------------------------------------------------
// Ajax:販売実績レイヤー(明細部)表示
//-------------------------------------------------------------
function afAjax_ReloadHanbaiJissekiMeisaiLayer() {
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idHanbaiJissekiLayerMeisai").load
		(  "../sff050/ajax_reload_layer_hanbai_jisseki_meisai.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
		    , hidKaikeiTanni    : $("#selHanbaiJisseki_KaikeiTanni").val()
			, hidShishaCode     : $("#selHanbaiJisseki_Shisha").val()
			, hidShiiresakiCode : '<%= Session("wk_ComCd")%>'
           }
         , function(text, status) {afAjax_ReloadHanbaiJissekiMeisaiLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadHanbaiJissekiMeisaiLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	// 販売実績レイヤー表示
	if($("#idHanbaiJissekiLayer").css("display") == "none") {
		afDisplayLayer("idHanbaiJissekiLayer");
	}
}

// -->
</script>
<%
End Sub
%>


<%
Sub asCreateJavascriptHtml_ToriatsukaiInfoLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_ToriatsukaiInfoLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(取扱情報)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

//-------------------------------------------------------------
// Ajax:取扱情報レイヤー表示
//-------------------------------------------------------------
function afAjax_ReloadToriatsukaiInfoLayer(xSeqNo) {
	// Ajax処理
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idToriInfoLayerMeisai").load
		(  "../sff050/ajax_reload_layer_toriatsukai_info.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidShiiresakiCode : '<%= Session("wk_ComCd")%>'
			, xSeqNo            : xSeqNo
           }
         , function(text, status) {afAjax_ReloadToriatsukaiInfoLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadToriatsukaiInfoLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 取扱情報レイヤー表示
	afDisplayLayer("idToriInfoLayer");
}

// -->
</script>
<%
End Sub
%>
