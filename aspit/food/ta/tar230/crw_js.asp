<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.7.26 新規作成  by 池松
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成  by 池松
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: 画面遷移リンク押下
// ==========================================
function asjLinkOnClick(jURL, jCd){
	var jKigyoCd;
	var jTenpoCd;
	
	// action先を指定
	frmKensaku.action = jURL;

	// 引数より企業CD、店舗CDを分解
	jKigyoCd = jCd.slice(0,8);
	jTenpoCd = jCd.slice(-4);
	
	// 検索条件をCookieに保存
	frmKensaku.hidSelKigyoCd.value = jKigyoCd;
	frmKensaku.hidSelTenpoCd.value = jTenpoCd;

	asjSetCookieForPageMove();

	// formをsubmit
	frmKensaku.submit();
}

// ==========================================
// 機能概要: 企業ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiKigyoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
    frmKensaku.hidSelKigyoCd.value = jValue;

    <%%>

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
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
	frmKensaku.hidSelKigyoCd.value = frmMeisai.selKigyoMeisai[jSelIdx].value;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: PDF(全店舗)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 現在選択値の値を隠し項目にセット(ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時のみ)
	if('<%=cint(apintFcKbn)%>' == "1" || '<%=cint(apintFcKbn)%>' == "2"){
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selKigyoMeisai[jSelIdx].value;
	}
	
	frmKensaku.hidSelKigyoCd.value = jValue;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、企業CDを条件に含まない)
	asjExecute(2, 0, 0);
}

// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	// 現在選択値の値を隠し項目にセット(ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時のみ)
	if('<%=cint(apintFcKbn)%>' == "1" || '<%=cint(apintFcKbn)%>' == "2"){
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selKigyoMeisai[jSelIdx].value;
	} else {
		// 本部・店舗ログイン時は隠し項目のValue値より
		jValue = frmMeisai.selKigyoMeisai.value;
	}

	frmKensaku.hidSelKigyoCd.value = jValue;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、企業CDを条件に含む)
	asjExecute(2, 0, 1);
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(jFlg)
{
	asjSetImgKensakuDisplay(jFlg);  // 検索実行ボタン
	asjSetImgPrevDisplay(jFlg);		// プレビューボタン
	asjSetImgGraphDisplay(jFlg);	// グラフ出力ボタン
	asjSetImgPdfSetDisplay(jFlg);   // 帳票設定ボタン
}
-->
</script>
<%
End Sub
%>