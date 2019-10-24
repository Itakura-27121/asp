<!-- Rev12.11.6 kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要	: 明細画面のJavascriptを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If agintDefault_ErrCd <> 0 Then Exit Sub
%>
<script type="text/javascript">
<!--

// 選択商品、カテゴリ、メーカー
var agMeisai_Selected = new Array();


$(function(){
	
	// 大ブロック表示切替ボタン押下時処理
	$(".LargeSegmentToggleButton").click(function(){
		var xAltString = $(this).attr("alt")
		if (xAltString.indexOf("見積一覧")  != -1) { $("#idLargeSegmentToggleBlock_Mitumori").toggle(); }
		if (xAltString.indexOf("商品一覧")  != -1) { $("#idLargeSegmentToggleBlock_ShnMeisai").toggle(); }
		if (xAltString.indexOf("ﾍﾟｰｼﾞ情報") != -1) { $("#idLargeSegmentToggleBlock_PageInfo").toggle(); }
		if (xAltString.indexOf("選択済")    != -1) { $("#idLargeSegmentToggleBlock_Selected").toggle(); }
		// ボタン表示切替
		if ($(this).attr("src").indexOf("open") != -1) {
			$(this).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>");
		} else {
			$(this).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_OPEN%>");
		}
	})

	// 画像ボタン押下時処理
	$(".img_button").live("click", function(){
		
		// 全コマンドボタンをdisabled化
		$(".CommandButton").attr("disabled", "true");
		
		// ボタン別処理を実行
		var xAlt = $(this).attr("alt");
		switch (xAlt) {
			
			// 『戻る』
			case "戻る":
				<%If Trim(CStr(Request("hidTempJyokenFlag"))) = "1" Then%>
				// 一時的な絞込み状態を解除
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_SHOHIN%>");
				afAjax_ExecuteSearch_Display();
				break;
				<%Else%>
				afAjaxWaitShow()
				// 条件修正フラグを立てて条件入力画面に戻る
				$("#hidJyokenReturnFlag").val("1");
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				frmReload.submit();
				break;
				<%End If%>
				
			// 『見積一覧』（コマンド）
			case "見積一覧":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_MITUMORI%>");
				$("#hidWorkInitFlag").val("1");
				afAjax_ExecuteSearch_Display();
				break;
				
			// 『商品一覧』（コマンド）
			case "商品一覧":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_SHOHIN%>");
				$("#hidWorkInitFlag").val("1");
				afAjax_ExecuteSearch_Display();
				break;
			
			//『再検索』（コマンド）
			case "再検索":
				// 条件入力画面に戻る
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				$("#hidWorkDateTime").val(""); // ← ワーク日時をクリアすることで現在のワークを破棄
				frmReload.submit();
				break;
				
			// 『さらに絞込み』（コマンド）
			case "さらに絞込み":
				// 条件入力画面に戻る
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				frmReload.submit();
				break;

			// 『見積書発行』（コマンド）
			case "見積書発行":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_MIT_NOSELECT%>"); break; }
				asjOpenPopupPrintEstimateLayer($("#hidMeisaiKubun").val(), null, $("#hidWorkDateTime").val());
				break;

			// 『ダウンロード』（コマンド）
			case "ダウンロード":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_MIT_NOSELECT%>"); break; }
				asjOpenPopupDownloadLayer($("#hidMeisaiKubun").val(), null, $("#hidWorkDateTime").val());
				
				break;

			// 『連絡票出力』（コマンド）
			case "連絡票出力":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_MIT_NOSELECT%>"); break; }
				asjOpenPopupPrintRenrakuHyoLayer($("#hidMeisaiKubun").val(), null, $("#hidWorkDateTime").val());
				break;

			// 『エクセルダウンロード』（コマンド）
			case "CSV編集エクセルDL":
					document.frmExcelDownload.submit();
				break;

			// 前ページへ（ページヘッダ）
			case "前のデータ":
				afMovePage(parseInt($("#idSelectMeisaiPage").val()) - 1);
				break;
				
			// 次ページへ（ページヘッダ）
			case "次のデータ":
				afMovePage(parseInt($("#idSelectMeisaiPage").val()) + 1);
				break;
				
			// 最初のページ（ページヘッダ）
			case "最初のページ":
				afMovePage(1);
				break;
				
			// 最後のページ（ページヘッダ）
			case "最後のページ":
				afMovePage(<%= apMeisai_PageCnt%>);
				break;
				
		}
		
		// コマンドボタンのDisabled解除
		$(".CommandButton").removeAttr("disabled");

		// 一番上にScrollTopさせる
		$(window).scrollTop(0);

	})

/*
商品検索で、一画面の表示件数が多い場合、読込に遅くなるので
以下処理を、HTML部分に記載するように修正

	// リンク文字列押下時処理
	$(".forLinkText").live("click", function(){
		
		var xName = $(this).attr("name");
		switch (xName) {
			// 指定ページへ（ページ一覧）
			case "linkPageJump":
				afMovePage($(this).attr("id").split("_")[1]);
				break;
			
			// 見積番号
			case "linkMeisaiMitumoriNum":
				// 見積情報詳細ポップアップを開く
				var xOrder = $(this).attr("id").split("_")[1];
				var xMitumoriNum = $("#hidMitumoriNum_" + xOrder).val();
				afPopupMitumoriInfo( xMitumoriNum );
				break;
			
			// 商品名称
			case "linkMeisaiShohinName":
				// 商品情報詳細ポップアップを開く
				var xOrder = $(this).attr("id").split("_")[1];
				var xJICode = $("#hidJICode_" + xOrder).val();
				afPopupShohinInfo( xJICode );
				break;
		}
		
	});

	// 明細の選択チェック変更時処理
	$(".MeisaiCheckBox").click(function(){
		afAjax_ReloadSelectedListBlock($(this).attr("id").split("_")[1], $(this).attr("checked"));
	})
*/

	// 明細の全選択チェック変更時処理
	$("#chkMeisaiChecker").click(function(){
		var xCheked = $(this).attr("checked");
		var xSeqNoCsv = "";
		$(".MeisaiCheckBox").each(function(){
			if (xCheked == true) {
				$(this).attr("checked", "checked");
			} else {
				$(this).removeAttr("checked");
			}
			xSeqNoCsv = xSeqNoCsv + "," + $(this).attr("id").split("_")[1]
		});
		afAjax_ReloadSelectedListBlock(xSeqNoCsv.replace(",", ""), xCheked);
	})
	
	
	// ▽▽▽▽ 初期実行処理 ▽▽▽▽

	// 選択済み件数の更新
	afAjax_ReloadSelectedListBlock('', '');

	// コマンドボタンの表示制御
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_MITUMORI Then%>
	$("*[name=imgCmdShowMitumori]").css("display", "block");	// 見積一覧     ⇒ 見積一覧以外の場合に表示
	<%End If%>
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_SHOHIN Then%>
	$("*[name=imgCmdShowShohin]").css("display", "block");		// 商品一覧     ⇒ 商品一覧以外の場合に表示
	<%End If%>
	$("*[name=imgCmdReSearch]").css("display", "block");		// 再検索       ⇒ 常に表示
	$("*[name=imgCmdMoreSearch]").css("display", "block");		// さらに絞込み ⇒ 常に表示
	$("*[name=imgCmdPublish]").css("display", "block");			// 見積書発行   ⇒ 常に表示
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	$("*[name=imgCmdDownload]").css("display", "block");		// ダウンロード ⇒ PCの場合に表示
	$("*[name=imgCmdExcelDownLoad]").css("display", "block");	// エクセルダウンロード ⇒ PCの場合に表示
	$("*[name=imgCmdOutputAddress]").css("display", "block");	// 連絡表出力   ⇒ PCの場合に表示
	<%End If%>
	
	// コマンド部の横幅調整
	csSetCommandWidth();

	// Wait画像非表示
	afAjaxWaitHide();

	// △△△△ 初期実行処理 △△△△
	
})

// ページ移動処理
function afMovePage(xPageNumber) {
	// Wait画像表示
	afAjaxWaitShow()
	// 引継ぎ値セット
	$("#hidMeisaiKubun").val("<%= Trim(CStr(Request("hidMeisaiKubun")))%>");
	$("#hidShoriMode"  ).val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
	$("#hidCurrentPage").val( xPageNumber );
	// 一時絞込みフラグをセット
	$("#hidTempJyokenFlag").val( "<%= Trim(CStr(Request("hidTempJyokenFlag")))%>" );
	document.frmReload.submit();
}

// 商品情報ポップアップ表示
function afPopupShohinInfo(xJICode, xKaikeiTanni) {
	$("#hidJICode_sff010").val( xJICode );
	if (xKaikeiTanni != null) {
		$("#hidKaikeiUnit_sff010").val( xKaikeiTanni );
	}
	frmShohinInfo.submit();
}

// 見積情報ポップアップ表示
function afPopupMitumoriInfo(xMitumoriNum) {
	$("#hidTransitFlag_sff220").val("3");
	$("#hidEstimateNo_sff220").val( xMitumoriNum );
	frmMitumoriInfo.submit();
}


//-------------------------------------------------------------
// Ajax:選択済みリストの再読込み
//-------------------------------------------------------------
function afAjax_ReloadSelectedListBlock(xSeqNoCsv, xChecked) {

	// 画面上のチェックボックスを使用不可にする
	$("input[type=checkbox]").attr("disabled", true);

	// 選択済みリスト部を再読込み
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#SelectedMeisaiListBlock").load
		(  "../sff230/ajax_meisai_check.asp"
		 , {  hidSessionId    : '<%= Session.SessionID%>'
			, hidWorkDateTime : '<%= agstrDefault_WorkDateTime%>'
			, hidSeqNoCsv     : xSeqNoCsv
			, hidChecked      : xChecked
			, hidMeisaiKubun  : <%= Trim(CStr(Request("hidMeisaiKubun")))%>
           }
         , function(text, status) {afAjax_ReloadSelectedListBlock_CallBack(text, status);}
        );
}
function afAjax_ReloadSelectedListBlock_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}

	// 画面上のチェックボックスの使用不可を解除
	$("input[type=checkbox]").removeAttr("disabled");

	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// PC以外で縦表示が切れる現象への対応
	$(window).height(window.innerHeight);
	$(document).height(window.innerHeight);
	<%End If%>
}

//各種レイヤーのJavaScriptを読み込み(From sff220)
<%	Call asCreateEstimateJavascript_PrintDownload()
	Call asCreateEstimateJavascript_PrintEstimate()
	Call asCreateEstimateJavascript_PrintRenrakuHyo()%>

// -->
</script>
<%	
End Sub
%>
