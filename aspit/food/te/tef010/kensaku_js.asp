<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
		$("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    $("#idTenpoSelector").css("display","");
		    $("#idKigyoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}

		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}
			
    });
})

// ==========================================
// 機能概要: 画面表示初期処理
// ==========================================
function asjOnLoad(vErrCd){
	
	// 初期画面生成エラー時、ボタン・検索条件部非表示
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝALL非表示
		asjAllCommandButtonDispChange(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
		return;
	}
	
	// 店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}
	
	// 処理フェーズが検索・更新の場合、更新ボタン表示
	if (('<%=Request("hidPhase") %>' == '<%=P_CON_SEARCH %>' || 
		 '<%=Request("hidPhase") %>' == '<%=P_CON_UPDATE %>' || 
		 '<%=Request("hidPhase") %>' == '<%=P_CON_RECALC %>')){
		
		// 明細表示処理でエラーがない場合のみ、表示
		if ('<%=apMeisaiMsgCd%>' == 0) {
			asjSetImgUpdateDisplay(1);
		}

		//検索条件非表示
		$("#divKensaku").hide();
	
		//出力条件ボタン制御
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
	
		// 1行目にフォーカスセット
		if ($("#idTxtInput1").length > 0){
			frmMeisai.idTxtInput0.focus();
		}
	}

	// 再計算ボタン表示
	asjSetImgRecalcDisplay(1);
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(vFlg){
	if (vFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(更新)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgUpdateDisplay(vFlg){
	if (vFlg == 0){
		$("#imgUpdate").hide();
	}else{
		$("#imgUpdate").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(再計算)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgRecalcDisplay(vFlg){
	if (vFlg == 0){
		$("#imgRecalc").hide();
	}else{
		$("#imgRecalc").show();
	}
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(vFlg)
{
	asjSetImgKensakuDisplay(vFlg);  // 検索実行ボタン
	asjSetImgUpdateDisplay(vFlg);	// 更新ボタン
	asjSetImgRecalcDisplay(vFlg);	// 再計算ボタン
}

// ==========================================
// 機能概要: 検索処理実行
// ==========================================
function asjBtnCommandOnClick(vPhase)
{
	
	// 入力チェックでエラーがない場合のみ実施
	if(document.frmKensaku.hidInputChkFlg.value == 0) {
		// 再計算の場合
		if (vPhase == "recalc") {
			if (!confirm("過去4週間の売上から自動で設定されます。\n再計算を行うと全データが再作成されますがよろしいですか？")) {
				return false;
			}
		}

		// コマンドボタンを非表示にする
		asjAllCommandButtonDispChange(0);
	
		// Phase設定・submit処理
		frmKensaku.hidPhase.value = vPhase;
		frmKensaku.submit();
	}
}

-->
</script>
<%
End Sub
%>