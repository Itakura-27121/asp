<!-- obPattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_ObMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ObMeisai() 
'*  機能概要    : ＯＢ登録パターン明細画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' ＯＢ登録パターン明細画面JS関数
	'--------------------------------------------------
	Call asCreateJavascriptHtml_IncludeCommonSelect()
	Call asCreateJavascriptHtml_IncludeSearch()
	Call asCreateJavascriptHtml_IncludeGuidance()
	Call asCreateJavascriptHtml_ObPatternDetail_Layer()
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	afAjaxWaitShow();
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			default: <%' 共通コマンド処理（default_js.asp内） %>
				asCommonCommandDispatch(xName);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
	
	//---------------------------------------------------
	// ガイダンスリンクとその他divSearch内要素の押下イベントに処理をバインド
	//---------------------------------------------------
	<%' 共通HTMLイベントバインド処理（default_js.asp内） %>
	asBindEventCommonHtml();
	
	// 削除条件ラジオボタンリンク
	$("input[name=rdoPatternDetailLayer_DeleteJyoken]").live("click", function(){
		asChangePatternDetailLayer_DeleteJyoken();
	});
	
	// メニューコード・指定方法の変更時処理
	$("input[name=rdoPatternDetailLayer_MenuCodeShiteiMethod]").live("click", function(){
		asChangePatternDetailLayer_MenuCodeShiteiMethod();
	});
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// タイトル部の表示制御
	asChangeKensakuDisplay(-1);
	
	// divSearch内要素の表示制御
	asReset(false);
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdJyokenRegist]").css("display", "block");
	$("img[name=imgCmdPatternRegist]").css("display", "block");
	$("img[name=imgCmdObPattern]").css("display", "block");
	$("img[name=imgCmdHistory]").css("display", "block");
	
	// その他要素の表示制御
	$("#divObMeisai").show();
	afAjaxWaitHide();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asChangeHacchuBunruiNameDisplay
'*  機能概要    : 発注分類名称の表示設定
'*  引数        : vIdx : 行INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeHacchuBunruiNameDisplay(vIdx) {
	if ($("#imgHacchuBunruiNameToggle_" + vIdx).attr("alt") == "閉じる") {
		$("#idHacchuBunruiNameDisplay_" + vIdx).hide();
		$("#imgHacchuBunruiNameToggle_" + vIdx).attr("src", "<% = G_CON_IMG_ICON_TREE_CLOSE %>");
		$("#imgHacchuBunruiNameToggle_" + vIdx).attr("alt", "開く");
	} else {
		$("#idHacchuBunruiNameDisplay_" + vIdx).show();
		$("#imgHacchuBunruiNameToggle_" + vIdx).attr("src", "<% = G_CON_IMG_ICON_TREE_OPEN %>");
		$("#imgHacchuBunruiNameToggle_" + vIdx).attr("alt", "閉じる");
	}
}
<%
'************************************************************************
'*  JS関数名    : onChange_ObMeisai_DisplayCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function onChange_ObMeisai_DisplayCount(vintMaxCount) {
	// divObMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intPageHoukou       : 0
		, intMaxCount         : vintMaxCount
		, strMethod           : "onChange_ObMeisai_DisplayCount"
		, lngRcdNumber        : 0
	}
	asReDisplay_ObMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_ObMeisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asPageMove_ObMeisai(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidObMeisai_RcdNumber").val();
	switch (vObj.id) {
	case "imgObMeisai_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidObMeisai_MaxCount").val() - 0) * (-1);
		break;
	case "imgObMeisai_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selObMeisai_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidObMeisai_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgObMeisai_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgObMeisai_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidObMeisai_MaxCount").val() - 0) * ($("#hidObMeisai_PageMax").val() - 2);
		break;
	}
	
	// divObMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidObMeisai_MaxCount").val()
		, strMethod           : "asPageMove_ObMeisai"
		, lngRcdNumber        : xlngRcdNumber
	}
	asReDisplay_ObMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_ObMeisai
'*  機能概要    : divObMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_ObMeisai(vDataMap) {
	// 明細Divをクリア
	$("#divObMeisai").html("");
	$("#divObMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divObMeisai").load
		(  "../tmfe00/obPattern_ajax_redisplay.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_ObMeisai_CallBack(text, status);}
		);
}
function asReDisplay_ObMeisai_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			$("#divObMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divObMeisai").html(text);
		$("#divObMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asDeleteObPatternDetail
'*  機能概要    : 『削除』ボタン押下時の実行処理（ajax）
'*  引数        : vIdx : 行INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asDeleteObPatternDetail(vIdx) {
	if (!confirm("オーダーブック登録パターンを削除します。よろしいですか？")) {
		return;
	}
	// 明細Divをクリア
	$("#idObPatternDetailLayerMeisai").html("");
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intIdx              : vIdx
		, strPatternId        : $("#hidObMeisai_PatternId_" + vIdx).val()
	}
	$("#idObPatternDetailLayerMeisai").load
		(  "../tmfe00/obPattern_ajax_delete.asp"
		  , xDataMap
		  , function(text, status) {asDeleteObPatternDetail_CallBack(text, status);}
		);
}
function asDeleteObPatternDetail_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		var xResult = $("#hidObPatternDetail_ajax_delete_Result").val();
		var xIdx = $("#hidObPatternDetail_ajax_delete_Idx").val();
		<% If apintSearch_SupportTani = P_CON_SUPPORT_TANI_INDIVIDUAL Then %>
		<%		If apintSearch_HacchuBunruiTani = P_CON_HACCHU_BUNRUI_TANI_GYOTAI Then %>
		var xTarget = "業態:" + $("#hidObMeisai_GyotaiTenpoName_" + xIdx).val() + "　発注分類:" + $("#hidObMeisai_HacchuBunruiName_" + xIdx).val();
		<%		Else %>
		var xTarget = "店舗:" + $("#hidObMeisai_GyotaiTenpoName_" + xIdx).val() + "　発注分類:" + $("#hidObMeisai_HacchuBunruiName_" + xIdx).val();
		<%		End If %>
		<% Else %>
		var xTarget = "発注分類:" + $("#hidObMeisai_HacchuBunruiName_" + xIdx).val();
		<% End If %>
		if (xResult == "") {
			<%'エラー %>
			afShowMessage(xTarget + " 削除処理でエラーが発生したため、削除できませんでした。");
		} else {
			<%'正常終了・該当行を削除ステータスに %>
			afShowMessage(xTarget + " 削除処理が終了しました。");
			$("#hidObMeisai_PatternId_" + xIdx).val(0);
			$("#idObMeisai_Setting_" + xIdx).html("&nbsp;");
			$("#imgObMeisai_Delete_" + xIdx).hide();
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		afShowMessage("<%= MSG_ERR001%><br>" + text);
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
