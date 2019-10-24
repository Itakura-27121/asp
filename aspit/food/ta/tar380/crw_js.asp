<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.17 新規作成 by 池松
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 池松
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: 画面遷移リンク押下
// ==========================================
function asjLinkOnClick(jURL){

	// action先を指定
	frmKensaku.action = jURL;
	
	// formをsubmit
	frmKensaku.submit();
}

// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelKigyoCd.value = jKigyoCd;
	frmKensaku.hidSelTenpoCd.value = jTenpoCd;
	frmKensaku.hidSelJyouiCd.value = jTenpoCd;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);	// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(jHoukou){
	// jHoukou:0 前へ
	// jHoukou:1 次へ
	
	var jSelIdx;
	var jValue;
	
	jSelIdx = frmMeisai.hidSelPos.value; 
	
	if(jHoukou == 0) {
		jSelIdx = parseInt(jSelIdx) - 1;
	} else {
		jSelIdx = parseInt(jSelIdx) + 1;
	}
	
	// 現在選択値の次(前)の値を隠し項目にセット
	jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelKigyoCd.value = jKigyoCd;
	frmKensaku.hidSelTenpoCd.value = jTenpoCd;
	frmKensaku.hidSelJyouiCd.value = jTenpoCd;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);	// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: PDF(全店舗)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgBunsekiDisplay(0);	 // 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
	asjExecute(2, 0, 0);
}

// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	// 現在選択値の値を隠し項目にセット(本部ログイン時)
	if(<%=CLng(Request("tenpoKbn"))%> == 1){
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	} else {
		// 店舗ログイン時は隠し項目のValue値より
		jValue = frmMeisai.selTenpoMeisai.value;
	}
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelKigyoCd.value = jKigyoCd;
	frmKensaku.hidSelTenpoCd.value = jTenpoCd;
	frmKensaku.hidSelJyouiCd.value = jTenpoCd;
	
	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgBunsekiDisplay(0);	 // 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
	asjExecute(2, 0, 1);
}
-->
</script>
<%
End Sub
%>