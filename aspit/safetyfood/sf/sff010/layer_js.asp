<!-- Rev13.9.18 layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_ItemPopupLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_ItemPopupLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(項目説明)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************
%>
<script type="text/javascript">
<!--
// 項目説明のポップアップを表示
function afOpenPopupItemLayer() {
	// 縦位置指定
	var jTop = ($("body").height() - $("#idKomokuLayer").height()) / 2;
	jTop = (jTop > 30) ? 30 : ((jTop < 0) ? 0 : jTop);
	$("#idKomokuLayer").css("top", $("body").scrollTop() + jTop);
	// 横位置指定
	$("#idKomokuLayer").css("left", "100px");
	// 表示切替
	$("#idKomokuLayer").show();
	$(".PopupBackgroundWrapper").show();
	if ($(".PopupBackgroundIFrame").size != 0) {
		$(".PopupBackgroundIFrame").css("display", "block");
	}
	//画面ｻｲｽﾞを設定
	csSetPopupSize();
}

// 項目説明レイヤーにメッセージを表示する
function afDisplayMessage_ItemLayer(xTitle, xMsg) {
	var xHtml = "";
	//xHtml = xHtml + "<div class='divTitleBox1'>";
	//xHtml = xHtml + "<div class='divTitleBox2'>";
	//xHtml = xHtml + "<div class='divTitleBox3'>" + xTitle + "</div></div></div>";
	xHtml = xHtml + "<br><br>";
	xHtml = xHtml + "<table class='tblLayer'>";
	xHtml = xHtml + "<tr class='trLayer' >";
	xHtml = xHtml + "<td class='tdLayer cell_header'>&nbsp;項目名</td>"
	xHtml = xHtml + "<td class='tdLayer2 cell_field'>&nbsp;" + xTitle + "</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "<tr class='trLayer2'>";
	xHtml = xHtml + "<td class='tdLayer cell_header3'>&nbsp;項目説明</td>"
	xHtml = xHtml + "<td class='tdLayer2 cell_field2'>&nbsp;" + xMsg + "</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";

	$("#idKomokuExplainLayer").html(xHtml);
}

// -->
</script>
<%
End Sub
%>


<%
Sub asCreateJavascriptHtml_CatalogLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_CatalogLayer() 
'*  版数		: 001
'*  機能概要	: レイヤーのJavascriptを出力する(カタログ)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'               : Rev13.09.18 エクセル出力・ダウンロード統合対応 by 内田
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
		 , {  hidShiiresakiCode     : '<%= Session("wk_ComCd")%>' 
		    , hidProgramGroupOutFlg : '<%= agstrProgramGroupOutFlg%>'
		   }
         , function(text, status) {afAjax_ReloadCatalogLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadCatalogLayer_CallBack(text, status) {
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	// カタログレイヤー表示
	afDisplayLayer("idCatalogLayer");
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
	
	//DL可能件数チェック
	if (<%= apMeisai_MeisaiCount%> > <%= P_CON_MAX_CATALOG_COUNT%>) {
	    afDisplayMessage_CatalogLayer("EXCEL出力可能商品数は、" + "<%= P_CON_MAX_CATALOG_COUNT %>" + "件までです。条件を絞り込んでください。");
	}else{
	    // Ajax実行
	    if ('<%= Request("hidJICode")%>'=='') {
	    //商品データ照会から複数商品選択時
    //		$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    //		$("#idAjaxResultBlock").load
    //		(  "../sff050/ajax_execute_search_download.asp"
    //		 , {  hidSessionId      : '<%= Session.SessionID%>'
    //			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
    //			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
    //			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
    //			, hidMeisaiKubun    : '0'	// 0を渡す(データ照会からの遷移ではないため）
    //			, hidSearchTarget   : '3'	// "全て"で取得するようにセット
    //			, hidOrderKubun     : '1'	// 出力順は昇順をセット
    //			, hidOrderTarget    : '1'	// "商品順"をセット
    //			, hidJyokenId       : '0'
    //			, hidWorkDeleteFlag : '0'
    //		   }
    //	     , function(text, status) {afAjax_ExecuteSearch_Catalog_CallBack(text, status);}
    //	    );
		    afAjax_KickCatalogExe('1'); // ← カタログ出力処理バッチをキックする
    	
	    } else {
	    //1アイテム選択時
		    afAjax_KickCatalogExe2('1'); // ← カタログ出力処理バッチをキックする
	    }
	}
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
				afDisplayMessage_CatalogLayer("出力可能商品数をオーバーしています");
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
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_catalog_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidKickDateTime   : xKickDateTime
			, hidPatternId      : xCatalogLayerId
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
			, hidPhase          : xInitFlag
		    , hidGamenmei       : afAjaxSearch_EscapeSJIS($("#idGamenmei").val())			
		   }
         , function(text, status) {afAjax_KickCatalogExe_CallBack(text, status);}
        );
}
function afAjax_KickCatalogExe2(xInitFlag) {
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
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_catalog_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidKickDateTime   : xKickDateTime
			, hidPatternId      : xCatalogLayerId
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
			, hidPhase          : xInitFlag
			, hidJICode         : '<%= cfIIf(Request("hidJICode") <> "0", Request("hidJICode"), "")%>'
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
				if (xCatalogReloadCount < 10) {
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
'*  更新履歴	: Rev13.9.18 新規作成 by 内田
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
    $("#idDownloadLayerMeisai").show();
    $("#idDownloadLayerMessage").hide();
	// Wait画像表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idDownloadLayerMeisai").load
		(  "../sff050/ajax_reload_layer_download.asp"
		 , {  hidShiiresakiCode : '<%= Session("wk_ComCd")%>' 
			, hidProgramGroupOutFlg : '<%= agstrProgramGroupOutFlg%>'
		   }
         , function(text, status) {afAjax_ReloadDownloadLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadDownloadLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// Wait画像非表示
	afAjaxWaitHide();
	// ダウンロードレイヤー表示
	afDisplayLayer("idDownloadLayer");
	// "項目選択ダウンロード"リンクは初期非表示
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
	
	//DL可能件数チェック
	if (<%= apMeisai_MeisaiCount%> > <%= P_CON_MAX_DOWNLOAD_COUNT%>) {
	    afDisplayMessage_DownloadLayer("CSV出力可能商品数は、" + "<%= P_CON_MAX_DOWNLOAD_COUNT %>" + "件までです。条件を絞り込んでください。");
	}else{
        // Ajax実行
        if ('<%= Request("hidJICode")%>'=='') {
        //商品データ照会から複数商品選択時
            afAjax_KickDownloadExe('1'); // ← ダウンロード処理バッチをキックする
        } else {
        //1アイテム選択時
            afAjax_KickDownloadExe2('1'); // ← ダウンロード処理バッチをキックする
        }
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
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
			, hidPhase          : xInitFlag
			, hidKoumokuSentaku : '0'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
		    , hidGamenmei       : afAjaxSearch_EscapeSJIS($("#idGamenmei").val())			
		   }
         , function(text, status) {afAjax_KickDownloadExe_CallBack(text, status);}
        );
}

function afAjax_KickDownloadExe2(xInitFlag) {
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_kick_download_exe.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidPatternId      : xDownloadLayerId
			, hidShiiresakiCd   : '<%= Session("wk_ComCd")%>'
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
			, hidPhase          : xInitFlag
			, hidKoumokuSentaku : '0'
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			, hidJICode         : '<%= cfIIf(Request("hidJICode") <> "0", Request("hidJICode"), "")%>'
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
'*  更新履歴	: 13.9.5 新規作成 by 成尾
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
	$("#idDownloadLayerMessage").html(xHtml);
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
	//$(".SelectDownloadOutputButton").hide();
	$("#idSelectDownloadLayer").hide();
	
	
	// メッセージ表示
	afDisplayMessage_DownloadLayer("少々お待ち下さい");
	$("#idDownloadLayer").show();
	// Wait画像表示
	afAjaxWaitShow();
	
	//DL可能件数チェック
	if (<%= apMeisai_MeisaiCount%> > <%= P_CON_MAX_DOWNLOAD_COUNT%>) {
	    afDisplayMessage_DownloadLayer("CSV出力可能商品数は、" + "<%= P_CON_MAX_DOWNLOAD_COUNT %>" + "件までです。条件を絞り込んでください。");
	}else{
	    // 選択された項目の項目番号を配列に格納
	    var xSentakuKoumokuNos=[];
        $('[class="KoumokuCheckBox"]:checked').each(function(){
          xSentakuKoumokuNos.push($(this).val());
        });
        xSentakuKoumokuNo = xSentakuKoumokuNos.join(", ");

	    // Ajax実行
	    if ('<%= Request("hidJICode")%>'=='') {
	    //商品データ照会から複数商品選択時
	        afAjax_KickSelectDownloadExe('1'); // ← ダウンロード処理バッチをキックする
	    } else {
	    //1アイテム選択時
	        afAjax_KickSelectDownloadExe2('1'); // ← ダウンロード処理バッチをキックする
	    }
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
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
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

function afAjax_KickSelectDownloadExe2(xInitFlag) {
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
			, hidKaikeiTanni    : '<%= agstrKaikeiUnit%>'
			, hidKijyunDate     : '<%= agstrBaseDate%>'
			, hidPhase          : xInitFlag
			, hidKoumokuSentaku : "1"
			, hidSSOLogonId     : '<%= Session("SSOLogonID")%>'
			, hidShuturyokuKubun : xShuturyokuKubun
			, hidSentakuKoumoku : xSentakuKoumokuNo
			, hidJICode         : '<%= cfIIf(Request("hidJICode") <> "0", Request("hidJICode"), "")%>'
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
