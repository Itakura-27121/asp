<!-- Rev 13.9.24 meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部javascript
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 12.4.16  タブレット端末での表示に対応 by 鈴木
'*              : Rev 12.11.13 見積作成支援対応 by 田坂
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'************************************************************************
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要	: 明細画面のJavascriptを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 12.4.16  タブレット端末での表示に対応 by 鈴木
'*              : Rev 12.11.13 見積作成支援対応 by 田坂
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次(hidCommandInitFlagを追加) by 矢俣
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
				
			// 『商品』（コマンド）
			case "商品":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_SHOHIN%>");
				$("#hidWorkInitFlag").val("0");
				$("#hidCommandInitFlag" ).val( "1" );
				afAjax_ExecuteSearch_Display();
				break;
			
			// 『メーカー』（コマンド）
			case "メーカー":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_MAKER%>");
				$("#hidWorkInitFlag").val("0");
				$("#hidCommandInitFlag" ).val( "1" );
				afAjax_ExecuteSearch_Display();
				break;
			
			// 『メーカー(国分)』（コマンド）
			case "メーカー(国分)":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_MAKER_KOKUBU%>");
				$("#hidWorkInitFlag").val("0");
				afAjax_ExecuteSearch_Display();
				$("#hidCommandInitFlag" ).val( "1" );
				break;
			
			// 『カテゴリ』（コマンド）
			case "カテゴリ":
				$("#hidMeisaiKubun").val("<%= P_CON_MEISAI_KUBUN_CATEGORY%>");
				$("#hidWorkInitFlag").val("0");
				$("#hidCommandInitFlag" ).val( "1" );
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
			
			// 『カタログ出力』（コマンド）
			case "カタログ出力":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_SHN_NOSELECT%>"); break; }
				if (parseInt($("#hidSelectedShohinCount").val()) > <%= P_CON_MAX_DOWNLOAD_COUNT%>) { alert("ダウンロード可能最大数をオーバーしています"); break; }
				afAjax_ReloadCatalogLayer();
				break;
				
			// 『ダウンロード』（コマンド）
			case "ダウンロード":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_SHN_NOSELECT%>"); break; }
				afAjax_ReloadCatalogLayer();
				afAjax_ReloadDownloadLayer();
				
				break;
			
			// 『販売実績』（コマンド）
			case "販売実績":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_SHN_NOSELECT%>"); break; }
				afAjax_ReloadHanbaiJissekiHeaderLayer();
				break;
			
			// 『見積入力』（コマンド）
			case "見積入力":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_SHN_NOSELECT%>"); break; }

                //見積入力画面をポップアップ表示する
                frmMitumoriNyuuryoku.submit();
				break;
			
			// 『詳細表示』（コマンド）
			case "詳細表示":
				// 選択チェック
				if ($("#hidSelectedSeqNoCsv").val() == "") { alert("<%= P_CON_MSG_SHN_NOSELECT%>"); break; }
				afPopupShohinInfo('');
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
		
	})
	
	
	// リンク文字列押下時処理
	$(".forLinkText").live("click", function(){
		
		var xName = $(this).attr("name");
		switch (xName) {
			// 指定ページへ（ページ一覧）
			case "linkPageJump":
				afMovePage($(this).attr("id").split("_")[1]);
				break;
			
			// 商品名称
			case "linkMeisaiShohinName":
				// 商品情報詳細ポップアップを開く
				var xOrder = $(this).attr("id").split("_")[1];
				var xJICode = $("#hidJICode_" + xOrder).val();
				afPopupShohinInfo( xJICode );
				break;
				
			// 取扱情報
			case "linkToriatsukaiInfo":
				// 取扱情報レイヤーを表示
				afAjax_ReloadToriatsukaiInfoLayer($(this).attr("id").split("_")[1]);
				break;
				
		}
		
	});
	
	// 明細の選択チェック変更時処理
	$(".MeisaiCheckBox").click(function(){
		afAjax_ReloadSelectedListBlock($(this).attr("id").split("_")[1], $(this).attr("checked"));
	})
	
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
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_SHOHIN Then%>
	$("*[name=imgCmdShohin]").css("display", "block");		// 商品 ⇒ 商品一覧以外の場合に表示
	<%End If%>
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_MAKER Then%>
	$("*[name=imgCmdMaker]").css("display", "block");		// メーカー ⇒ JANメーカー一覧以外の場合に表示
	<%End If%>
	<%If (SESSION("PROCID") = P_CON_PGID_SSO) And (CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_MAKER_KOKUBU) Then%>
	$("*[name=imgCmdMakerKokubu]").css("display", "block");	// メーカー(国分) ⇒ SSOかつメーカー一覧以外の場合に表示
	<%End If%>
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) <> P_CON_MEISAI_KUBUN_CATEGORY Then%>
	$("*[name=imgCmdCategory]").css("display", "block");	// カテゴリ ⇒ カテゴリ一覧以外の場合に表示
	<%End If%>
	$("*[name=imgCmdReSearch]").css("display", "block");	// 再検索 ⇒ 常に表示
	<%If CInt(Trim(CStr(Request("hidOrderTarget")))) <> P_CON_HYOJIJUN_SHITEI_CODE Then%>
	$("*[name=imgCmdMoreSearch]").css("display", "block");	// さらに絞込み ⇒ 『表示順が指定コード順以外』の場合に表示
    <%End If%>
	<%If CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_SHOHIN Then%>
	$("*[name=imgCmdShosai]").css("display", "block");		// 詳細表示 ⇒ 商品一覧の場合に表示
	<%End If%>
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	$("*[name=imgCmdCatalog]").css("display", "block");		// カタログ出力 ⇒ PCの場合に表示
	$("*[name=imgCmdDownload]").css("display", "block");	// ダウンロード ⇒ PCの場合に表示
	<%End If%>
	<%If (SESSION("PROCID") =  P_CON_PGID_SSO) And (CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_SHOHIN) Then%>
	$("*[name=imgCmdHanbaiJisseki]").css("display", "block");	// 販売実績 ⇒ SSOかつ商品一覧の場合に表示
	<%End If%>
	<%If (SESSION("PROCID") =  P_CON_PGID_SSO) And (CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_SHOHIN) Then%>
	$("*[name=imgCmdMitumoriSakusei]").css("display", "block");	// 見積作成 ⇒ SSOかつ商品一覧の場合に表示
	<%End If%>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	 
	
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
	}else{
	    $("#hidKaikeiUnit_sff010").val( $("#hidKaikeiTanni").val() );
	}
	frmShohinInfo.submit();
}


// 商品情報一覧を表示(メーカー絞込みあり)
function afShohinMeisai_JyokenJanMaker(xJANMakerCode) {
	$("#hidMeisaiKubun"      ).val( "<%= P_CON_MEISAI_KUBUN_SHOHIN%>" );
	$("#hidJanMakerCode_Temp").val( xJANMakerCode );
	// 一時絞込みフラグをセット
	$("#hidTempJyokenFlag").val( "1" );
	// 検索実行
	afAjax_ExecuteSearch_Display();
}
// 商品情報一覧を表示(国分メーカー絞込みあり)
function afShohinMeisai_JyokenKokubuMaker(xMakerCode) {
	$("#hidMeisaiKubun"   ).val( "<%= P_CON_MEISAI_KUBUN_SHOHIN%>" );
	$("#hidMakerCode_Temp").val( xMakerCode );
	// 一時絞込みフラグをセット
	$("#hidTempJyokenFlag").val( "1" );
	// 検索実行
	afAjax_ExecuteSearch_Display();
}
// 商品情報一覧を表示(カテゴリ絞込みあり)
function afShohinMeisai_JyokenCategory(xCategoryDaiCode, xCategoryChuCode, xCategoryShoCode) {
	$("#hidMeisaiKubun"     ).val( "<%= P_CON_MEISAI_KUBUN_SHOHIN%>" );
	$("#hidCategoryDai_Temp").val( xCategoryDaiCode );
	$("#hidCategoryChu_Temp").val( xCategoryChuCode );
	$("#hidCategorySho_Temp").val( xCategoryShoCode );
	// 一時絞込みフラグをセット
	$("#hidTempJyokenFlag").val( "1" );
	// 検索実行
	afAjax_ExecuteSearch_Display();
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
		(  "../sff050/ajax_meisai_check.asp"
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

// -->
</script>
<%
	
	'各種レイヤーのJavascriptを読み込み
	If (SESSION("PROCID") =  P_CON_PGID_SSO) And (CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_SHOHIN) Then
		Call asCreateJavascriptHtml_HanbaiJissekiLayer()
	End If
	Call asCreateJavascriptHtml_ToriatsukaiInfoLayer()
	Call asCreateJavascriptHtml_DownloadLayer()
	Call asCreateJavascriptHtml_CatalogLayer()
	Call asCreateJavascriptHtml_SelectDownloadLayer()
	
End Sub
%>
