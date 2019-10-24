<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' パターン設定画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
	
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdShohin":	// 『商品検索』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
			case "imgCmdSample":	// 『サンプル』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE%>" );
				frmReload.submit();
				break;
			case "imgCmdSample2":	// 『サンプル２』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SAMPLE_2%>" );
				frmReload.submit();
				break;
			case "imgCmdKokubu":	// 『サンプル(仕入先発注用)』（コマンド）
				alert('【prototype】画面遷移します（リロード用フォームをサブミット）');
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KOKUBU%>" );
				frmReload.submit();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
	});
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdShohin]").show();
	$("img[name=imgCmdSample]").show();
	$("img[name=imgCmdSample2]").show();
	$("img[name=imgCmdKokubu]").show();
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// 初期表示メッセージを表示
	alert('【prototype】初期表示メッセージを表示します');
	afShowMessage("パターン設定に必要なマスタ設定が行われていません");
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : onChange_Pattern_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function onChange_Pattern_MaxCount(vintMaxCount) {
	var xstrCheckDataList = new Array();
	$("#divPatternMeisaiMain").find("input.chkPatternMain_Flg").each(function() {
		var xItem = $("#hidPatternMain_Code_" + $(this).val()).val() + "\t";
		if ($(this).prop("checked")) {
			xstrCheckDataList.push(xItem + "1");
		} else {
			xstrCheckDataList.push(xItem + "0");
		}
	});
	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intFcMode           : "<% = apintMstReferType %>"
		, intPageHoukou       : 0
		, intMaxCount         : vintMaxCount
		, lngRcdNumber        : 0
		, strMethod           : "onChange_Pattern_MaxCount"
		, strCheckDataList    : xstrCheckDataList.join("\n")
	}
	asReDisplay_Pattern(xDataMap);
}
<%'
'************************************************************************
'*  JS関数名    : asPageMove_Pattern
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asPageMove_Pattern(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidPattern_RcdNumber").val();
	switch (vObj.id) {
	case "imgPattern_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (-1);
		break;
	case "imgPattern_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selPattern_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPattern_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgPattern_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * ($("#hidPattern_PageMax").val() - 2);
		break;
	}
	
	var xstrCheckDataList = new Array();
	$("#divPatternMeisaiMain").find("input.chkPatternMain_Flg").each(function() {
		var xItem = $("#hidPatternMain_Code_" + $(this).val()).val() + "\t";
		if ($(this).prop("checked")) {
			xstrCheckDataList.push(xItem + "1");
		} else {
			xstrCheckDataList.push(xItem + "0");
		}
	});
	
	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intFcMode           : "<% = apintMstReferType %>"
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidPattern_MaxCount").val()
		, lngRcdNumber        : xlngRcdNumber
		, strMethod           : "asPageMove_Pattern"
		, strCheckDataList    : xstrCheckDataList.join("\n")
	}
	asReDisplay_Pattern(xDataMap);
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Pattern
'*  機能概要    : divPatternMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asReDisplay_Pattern(vDataMap) {
	// 明細Divをクリア
	$("#divPatternMeisai").html("");
	$("#divPatternMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap, "asReDisplay_Pattern");
	$("#divPatternMeisai").load
		(  "../prototype_Shiiresaki/pattern_ajax_redisplay.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_Pattern_CallBack(text, status);}
		);
}
function asReDisplay_Pattern_CallBack(text, status) {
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
			$("#divPatternMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divPatternMeisai").html(text);
		$("#divPatternMeisai").show();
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
