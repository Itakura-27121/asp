<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 13.4.23 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 13.4.23 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--
// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン

	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無)
	asjExecute(2, 0, 1);

}
// ==========================================
// 機能概要: データ出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	jSelIdx = frmMeisai.hidSelPos.value; 

	if (document.frmMeisai.hidKigyoCount.value != '1') {
		// 現在選択値の次(前)の値を隠し項目にセット
		jValue = frmMeisai.selKigyoMeisai[jSelIdx].value;
		frmMeisai.hidselMeisaiKigyo.value = jValue;
	}

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無)
	asjExecute(2, 0, 1);

}

// ==========================================
// 機能概要: 全データ出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無)
	asjExecute(2, 0, 0);
}

// ==========================================
// 機能概要: 企業ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiKigyoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiKigyo.value = jValue;

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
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
	jValue = frmMeisai.selKigyoMeisai[jSelIdx].value;
	frmMeisai.hidselMeisaiKigyo.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
	
}

-->
</script>
<%
End Sub
%>