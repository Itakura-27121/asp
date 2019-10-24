<!-- Rev12.11.6 jyoken_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Jyoken() 
'*  機能概要    : 条件入力画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If agintDefault_ErrCd <> 0 Then Exit Sub
	
	'クッキー操作関数を呼び出し
	Call csSetCookie
	'jyoken/include.aspの検索条件の入力用Javascript生成関数を呼び出し
	Call asCreateHtml_JyokenJavascript_AllJyoken()

	'アップロード用JavaScript生成関数を呼び出し
	Call asCreateJavascriptHtml_UploadLayer()
%>
<script type="text/javascript">
<!--

$(function(){

	//---------------------------------------------------
	// 画像ボタン(img_buttonクラスを保持)押下時処理
	//---------------------------------------------------
	$(".img_button").live("click", function(){

		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			
			// 『検索実行』（コマンド）
			case "imgCmdSearch":
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// メッセージのクリア
				asjHideMessage();
				// 入力値チェック + 検索フォームにセット
				if (afCheckAndSetKensakuInfo() == false) { break; }
				// 入力検索条件以外の値をフォームにセット
				$("#hidShoriMode"   ).val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				$("#hidCurrentPage" ).val( "1" );
				$("#hidMeisaiKubun" ).val( $("input[name=rdoMeisaiKubun]:checked").val() );
				$("#hidDispCnt"     ).val( $("select[name=selDispCnt]").val() );
				$("#hidSearchTarget").val( $("#selSearchTarget").val() );
				$("#hidOutputTanni").val( $("input[name=rdoOutputTanni]:checked").val() );
				$("#hidOutputOrder").val( $("input[name=rdoOutputOrder]:checked").val() );
				$("#hidOrderKubun").val( $("#idselOrderKubun").val() );
				// クッキー値保存
				csSetCookie("cookieMeisaiKubun", $("#hidMeisaiKubun").val());
				csSetCookie("cookieDispCnt",     $("#hidDispCnt").val());
				csSetCookie("cookieOutputTanni", $("#hidOutputTanni").val());
				csSetCookie("cookieDisp_A",  $("#idLargeSegmentToggleBlock_A").css("display"));
				csSetCookie("cookieDisp_A1", $("#idMiddleSegmentBlock_A1").css("display"));
				csSetCookie("cookieDisp_A2", $("#idMiddleSegmentBlock_A2").css("display"));
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 検索実行
				afAjax_ExecuteSearch_Display();
				break;

			// 『見積作成』（コマンド）
			case "imgCmdMakeMitumori":
				$("#hidTransitFlag_sff220").val("");
				$("#hidEstimateNo_sff220").val("");
				frmMitumoriInfo.submit();
				break;

			// 『アップロード』（コマンド）
			case "imgCmdUpload":
				afDisplayLayer("idUploadLayer");
				break;

			// 『ダウンロード』（コマンド）
			case "imgCmdDownload":
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// メッセージのクリア
				asjHideMessage();
				// 入力値チェック + 検索フォームにセット
				if (afCheckAndSetKensakuInfo() == false) { break; }
				// 入力検索条件以外の値をフォームにセット
				$("#hidShoriMode"   ).val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				$("#hidCurrentPage" ).val( "1" );
				$("#hidMeisaiKubun" ).val( $("input[name=rdoMeisaiKubun]:checked").val() );
				$("#hidDispCnt"     ).val( $("select[name=selDispCnt]").val() );
				$("#hidSearchTarget").val( $("#selSearchTarget").val() );
				$("#hidOutputTanni").val( $("input[name=rdoOutputTanni]:checked").val() );
				$("#hidOutputOrder").val( $("input[name=rdoOutputOrder]:checked").val() );
				$("#hidOrderKubun").val( $("#idselOrderKubun").val() );
				// ワーク削除フラグをセット(sff220に渡す用)
				$("#hidWorkDeleteFlag_sff230").val(1);
				// 条件IDの設定(sff220に渡す用)
				$("#hidWorkJokenId_sff230").val("<%= apJyoken_JyokenId%>");
				// ダウンロードレイヤー表示
				asjOpenPopupDownloadLayer($("#hidMeisaiKubun").val(), "", $("#hidWorkDateTime").val());
				break;
			
			// 『再検索』（コマンド）
			case "imgCmdReSearch":
				// 条件入力画面に戻る
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				$("#hidWorkDateTime").val(""); // ← ワーク日時をクリアすることで現在のワークを破棄
				$("#hidMeisaiCount").val("");
				frmReload.submit();
				break;
			
			// 『エクセルダウンロード』（コマンド）
			case "imgCmdExcelDownLoad":
					document.frmExcelDownload.submit();
				break;
			
			// 戻るボタン押下時処理
			case "imgReturn" :
				afAjaxWaitShow()
				// 条件修正フラグを立てて条件入力画面に戻る
				$("#hidJyokenReturnFlag").val("1");
				$("#hidMeisaiCount").val("");
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				frmReload.submit();
				break;
			
			// クリアボタン押下時処理
			case "imgClear_A" :
				afClearForm(xName.slice(-1));
				break;
				
			// 大ブロック表示切替ボタン押下時処理
			case "imgToggle_J" :
			case "imgToggle_A" :
				afToggleLargeBlock(xName.slice(-1));
				break;
				
			// 中ブロック表示切替ボタン押下時処理
			case "imgToggle_A1" :
			case "imgToggle_A2" :
				afToggleMiddleBlock(xName.slice(-2));
				break;
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	$("input[name=rdoMeisaiKubun]").live("click", function(){
		//出力順のdisabled制御
		asSetOutputOrderDisabled();
	})
	
	// ▽▽▽▽ 初期実行処理 ▽▽▽▽
	
	// コマンドボタンの表示制御
	$("*[name=imgCmdSearch]").css("display", "block");		// 検索実行
	$("*[name=imgCmdMakeMitumori]").css("display", "block");// 見積検索
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		<%If apblnUserMasterFlag Then%>
	$("*[name=imgCmdUpload]").css("display", "block");		// アップロード ⇒ PCの場合かつUM_Kユーザーマスタが存在時に表示
		<%End If%>
	$("*[name=imgCmdDownload]").css("display", "block");		// ダウンロード ⇒ PCの場合に表示
	$("*[name=imgCmdExcelDownLoad]").css("display", "block");	// エクセルダウンロード ⇒ PCの場合に表示
	<%End If%>
	<%If apintJyoken_WorkJyokenCnt > 0 Then%>
	$("*[name=imgCmdReSearch]").css("display", "block");	// 再検索(検索後のみ表示)
	<%End If%>
	
	// 検索条件の初期表示を実行
	afInitDispJyoken();
	
	// 各ブロックの初期折りたたみ処理
	<%If Trim(CStr(Request("cookieDisp_A")))  = "none"  Then%>$("*[name=imgToggle_A]" ).trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A1"))) = "block" Then%>$("*[name=imgToggle_A1]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A2"))) = "block" Then%>$("*[name=imgToggle_A2]").trigger("click");<%End If%>
	
	// 検索条件表示を行う場合、入力の無いブロックは非表示
	<%If apintJyoken_WorkJyokenCnt > 0 Then%>
	if ($("#tblJyokenDisp_A").html().length <= 15) { $("#divJyokenDisp_A").hide(); }
	<%End If%>
	
	// 明細件数オーバー時、メッセージ表示
	<%If aplngJyoken_MeisaiCount > P_CON_MAX_MEISAI_COUNT Then%>
	afDisplayMessage("検索結果が<%= FormatNumber(P_CON_MAX_MEISAI_COUNT, 0, 0, 0, -1)%>件を超える(件数：<%= FormatNumber(aplngJyoken_MeisaiCount, 0, 0, 0, -1)%>)為、条件を絞り込んでください");
	<%End If%>
	
	//出力順のdisabled制御
	asSetOutputOrderDisabled();
	
	// コマンド部の横幅調整
	csSetCommandWidth();

	// 画面横幅設定
	asSetSpaceForIPad();

	// Wait画像の非表示
	afAjaxWaitHide();

	// レイヤーの初期表示
	asDisplayClear_UploadLayer();

	// △△△△ 初期実行処理 △△△△
	
})

// フォームのクリア処理
function afClearForm(xKubun) {
	$("#idLargeSegmentToggleBlock_" + xKubun + " :reset").click();
	$("#idLargeSegmentToggleBlock_" + xKubun + " input:radio:checked").trigger("click");
	$("#idLargeSegmentToggleBlock_" + xKubun + " select").trigger("change");
	asSetMitumoriTantouDisabled();
}

// 大ブロックの表示切替
function afToggleLargeBlock(xKubun) {
	if ($("*[name=imgToggle_" + xKubun + "]").attr("src").indexOf("open") != -1) {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "block");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>");
	} else {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "none");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_OPEN%>");
	}
	// 画面横幅設定
	asSetSpaceForIPad();
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// PC以外で縦表示が切れる現象への対応
	$(document).height(window.innerHeight);
	$(window).height(window.innerHeight);
	<%End If%>
}

// 中ブロックの表示切替
function afToggleMiddleBlock(xKubun) {
	if ($("*[name=imgToggle_" + xKubun + "]").attr("src").slice(-6) == "on.gif") {
		$("#idMiddleSegmentBlock_" + xKubun).css("display", "none");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", $("*[name=imgToggle_" + xKubun + "]").attr("src").replace("on.gif", "off.gif"));
	} else {
		$("#idMiddleSegmentBlock_" + xKubun).css("display", "block");
		$("*[name=imgToggle_" + xKubun + "]").attr("src", $("*[name=imgToggle_" + xKubun + "]").attr("src").replace("off.gif", "on.gif"));
	}
	// 画面横幅設定
	asSetSpaceForIPad();
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// PC以外で縦表示が切れる現象への対応
	$(document).height(window.innerHeight);
	$(window).height(window.innerHeight);
	<%End If%>
}

//出力順のdisabled制御
function asSetOutputOrderDisabled(){
	if ($("input[name=rdoMeisaiKubun]:checked").val()=='<%=P_CON_MEISAI_KUBUN_MITUMORI%>'){
		$("input[name=rdoOutputOrder]").attr("disabled","disabled");
		$("#idselOrderKubun").attr("disabled","disabled");
	}else{
		$("input[name=rdoOutputOrder]").attr("disabled","");
		$("#idselOrderKubun").attr("disabled","");
	}
}

// 入力条件件数チェック用変数
var apInputJyokenCount = 0;

// 検索条件の初期表示処理を実行
function afInitDispJyoken() {
	
	// A1
	asInitDispJyoken_MitumoriNumber()
	asInitDispJyoken_MitumoriTantoChk()
	asInitDispJyoken_MitumoriTantoCode()
	asInitDispJyoken_MitumoriTantoName()
	asInitDispJyoken_RyohantenCode()
	asInitDispJyoken_RyohantenName()
	asInitDispJyoken_TokuisakiCode()
	asInitDispJyoken_TokuisakiName()
	asInitDispJyoken_Gyotai()
	asInitDispJyoken_TeishutuDate()
	asInitDispJyoken_HKeyWord()
	asInitDispJyoken_HakkouKbn()

	// A2
	asInitDispJyoken_KKShnCode();
	asInitDispJyoken_JANCode();
	asInitDispJyoken_JICode();
	asInitDispJyoken_ShnName();
	asInitDispJyoken_Kikaku();
	asInitDispJyoken_JanMakerCode();
	asInitDispJyoken_JanMakerName();
	asInitDispJyoken_MakerCode();
	asInitDispJyoken_MakerName();
	asInitDispJyoken_ShiiresakiCode();
	asInitDispJyoken_ShiiresakiName();
	asInitDispJyoken_MKeyWord()
	asInitDispJyoken_Saiyo()

	// イベント駆動表示制御処理を実行
	$("#idLargeSegmentToggleBlock_A input:radio:checked").trigger("click");
	$("#idLargeSegmentToggleBlock_A select").trigger("change");
}

// 検索条件入力チェック + 検索フォームに値セット
function afCheckAndSetKensakuInfo() {
	var xDisplay
	var xDisplayLarge

	// SQLチェックを一気に行う(テキスト、テキストエリア)
	$("input[type=text]").each( function(){cfValidateSQL($(this)[0]);} );
	$("textarea").each(         function(){cfValidateSQL($(this)[0]);} );

	// 入力条件件数チェック変数を初期化
	apInputJyokenCount = 0;

	xDisplayLarge = $("#idLargeSegmentToggleBlock_A").css("display");
	if (xDisplayLarge == "none") { afToggleLargeBlock("A"); }

	// A1
	xDisplay = $("#idMiddleSegmentBlock_A1").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A1"); }
	if (afCheckAndSetJyoken_MitumoriNumber()    == false) { return false; }
	if (afCheckAndSetJyoken_MitumoriTantoChk()  == false) { return false; }
	if (afCheckAndSetJyoken_MitumoriTantoCode() == false) { return false; }
	if (afCheckAndSetJyoken_MitumoriTantoName() == false) { return false; }
	if (afCheckAndSetJyoken_RyohantenCode()     == false) { return false; }
	if (afCheckAndSetJyoken_RyohantenName()     == false) { return false; }
	if (afCheckAndSetJyoken_TokuisakiCode()     == false) { return false; }
	if (afCheckAndSetJyoken_TokuisakiName()     == false) { return false; }
	if (afCheckAndSetJyoken_Gyotai()            == false) { return false; }
	if (afCheckAndSetJyoken_TeishutuDate()      == false) { return false; }
	if (afCheckAndSetJyoken_HKeyWord()          == false) { return false; }
	if (afCheckAndSetJyoken_HakkouKbn()         == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A1"); }

	// A2
	xDisplay = $("#idMiddleSegmentBlock_A2").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A2"); }
	if (afCheckAndSetJyoken_KKShnCode()         == false) { return false; }
	if (afCheckAndSetJyoken_JANCode()           == false) { return false; }
	if (afCheckAndSetJyoken_JICode()            == false) { return false; }
	if (afCheckAndSetJyoken_ShnName()           == false) { return false; }
	if (afCheckAndSetJyoken_Kikaku()            == false) { return false; }
	if (afCheckAndSetJyoken_JanMakerCode()      == false) { return false; }
	if (afCheckAndSetJyoken_JanMakerName()      == false) { return false; }
	if (afCheckAndSetJyoken_MakerCode()         == false) { return false; }
	if (afCheckAndSetJyoken_MakerName()         == false) { return false; }
	if (afCheckAndSetJyoken_ShiiresakiCode()    == false) { return false; }
	if (afCheckAndSetJyoken_ShiiresakiName()    == false) { return false; }
	if (afCheckAndSetJyoken_MKeyWord()          == false) { return false; }
	if (afCheckAndSetJyoken_Saiyo()             == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A2"); }

	if (xDisplayLarge == "none") { afToggleLargeBlock("A"); }

	// 検索条件未入力チェック
	if (apInputJyokenCount == 0) {
		alert("検索条件が未入力です");
		return false;
	}
	
	// 正常終了
	return true;
}


//各種レイヤーのJavaScriptを読み込み(From sff220)
<%	Call asCreateEstimateJavascript_PrintDownload()%>

// -->
</script>
<%
End Sub
%>
