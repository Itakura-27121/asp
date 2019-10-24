<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.8.5 新規作成 by T.Yamamura
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>

<%
Sub asCreateJavascript_crw()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_crw() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(crw.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.8.5 新規作成 by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--


/***
 * 機能概要:: 店舗セレクトボックス変更(ページ遷移)
 ***/
function asjSelMeisaiTenpoChange(jValue){
	var jarrSelect;
	
	jarrSelect = jValue.split(",");
	
	// 選択店舗を検索条件とする
	jMeisaiSelKigyo = jarrSelect[0];
	jMeisaiSelTenpo = jarrSelect[1];
	
	frmKensaku.hidSelMeisaiKigyoCd.value = jMeisaiSelKigyo;
	frmKensaku.hidSelMeisaiTenpoCd.value = jMeisaiSelTenpo;
	
	// 現在日付を取得
	jDateTime = frmMeisai.hidDateTime.value;
	jFlgOutput = frmMeisai.hidFlgOutputSumKigyo.value;
	jFlgOutputTenpo = frmMeisai.hidFlgOutputSumTenpo.value;
	jOutputSumErrorCode = frmMeisai.hidOutputSumErrorCode.value;

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	asjSetImgGraphDisplay(0);		// グラフボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 1);
}


/***
 * 機能概要:: 次へ/前へボタン押下(ページ遷移)
 ***/
function asjBtnMovePage(jHoukou){
	// jHoukou:0 前へ
	// jHoukou:1 次へ
	var jselIdx;
	var jValue;
	var jarrSelect;
	jselIdx = frmMeisai.hidSelPos.value; 
	if(jHoukou == 0) {
		jselIdx = parseInt(jselIdx) - 1;
	} else {
		jselIdx = parseInt(jselIdx) + 1;
	}
	
	// 現在選択値の次(前)の値を隠し項目にセット
	jValue = frmMeisai.selTenpoMeisai[jselIdx].value;
	jarrSelect = jValue.split(",");
		
	// 店舗選択リスト
	frmKensaku.hidSelMeisaiKigyoCd.value = jarrSelect[0];
	frmKensaku.hidSelMeisaiTenpoCd.value = jarrSelect[1];

	// 現在日付を取得
	jDateTime = frmMeisai.hidDateTime.value;
	jFlgOutput = frmMeisai.hidFlgOutputSumKigyo.value;
	jFlgOutputTenpo = frmMeisai.hidFlgOutputSumTenpo.value;
	jOutputSumErrorCode = frmMeisai.hidOutputSumErrorCode.value;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	asjSetImgGraphDisplay(0);		// グラフボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 1);
}


/***
 * 機能概要:: 全店舗PDF出力
 ***/
function asjOutPDFAllOnClick(){
	var jarrSelect;
	var jLength = frmMeisai.selTenpoMeisai.length;
	var jValue;

	frmKensaku.hidSelMeisaiKigyoCd.value = "";
	frmKensaku.hidSelMeisaiTenpoCd.value = "";
	
	// 現在日付を取得
	jDateTime = frmMeisai.hidDateTime.value;
	jFlgOutput = frmMeisai.hidFlgOutputSumKigyo.value;
	jFlgOutputTenpo = frmMeisai.hidFlgOutputSumTenpo.value;
	jOutputSumErrorCode = frmMeisai.hidOutputSumErrorCode.value;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	asjSetImgGraphDisplay(0);		// グラフボタン
	
	// Ajax起動処理呼び出し(プレビュー・明細からの呼出)
	asjExecute(2, 0);
}


/***
 * 機能概要:: 選択店舗PDF出力
 ***/
function asjOutPDFOnClick(){
	var jarrSelect;
	var jValue = frmMeisai.selTenpoMeisai.value;
	
	jarrSelect = jValue.split(",");
	
	// 選択店舗を検索条件とする
	frmKensaku.hidSelMeisaiTenpoCd.value = jarrSelect[1];
	frmKensaku.hidSelMeisaiKigyoCd.value = jarrSelect[0];

	// 現在日付を取得
	jDateTime = frmMeisai.hidDateTime.value;
	jFlgOutput = frmMeisai.hidFlgOutputSumKigyo.value;
	jFlgOutputTenpo = frmMeisai.hidFlgOutputSumTenpo.value;
	jOutputSumErrorCode = frmMeisai.hidOutputSumErrorCode.value;

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	asjSetImgGraphDisplay(0);		// グラフボタン
	
	// Ajax起動処理呼び出し(プレビュー・明細からの呼出)
	asjExecute(2, 0);
}


/***
 * 機能概要:: 売上日報画面に遷移
 ***/
function asjMoveHibetu(jValue){
	document.frmKensaku.action = '../tar18'+ jValue +'/default.asp';
	// formをsubmit
	frmKensaku.submit();
}

-->
</script>
<%
End Sub
%>
