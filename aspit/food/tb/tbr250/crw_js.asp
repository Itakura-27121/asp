<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.9.10 新規作成 by 佐藤
'*				  : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.9.10 新規作成 by 佐藤
'*			  : Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
<script Language="JavaScript">
<!--
// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){

	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgKeisanDisplay(0);		// 警告再計算ボタン
	asjSetImgDownLoadDisplay(0);	// ダウンロードボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(0,0);
}

// ==========================================
// 機能概要: 従業員ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiJugyoinChange(jValue){


	// 選択従業員をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiTenpo.value = frmMeisai.selTenpoMeisai.value;
	frmMeisai.hidselMeisaiJugyoin.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgKeisanDisplay(0);		// 警告再計算ボタン
	asjSetImgDownLoadDisplay(0);	// ダウンロードボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(0,0);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(jHoukou, jMode){
	// jHoukou:0 前へ
	// jHoukou:1 次へ
	
	// jMode:0 従業員順
	// jMode:1 対象期間順
	
var jSelCd;

var jTenpo;
var jJugyoin;

	if (jHoukou == 0) {
	//前へ
		jSelCd = frmMeisai.hidBackCd.value;
	} else {
	//次へ
		jSelCd = frmMeisai.hidNextCd.value;
	}

	// 現在選択値の次(前)の値を隠し項目にセット
	if (jMode == <% = P_CON_JUGYOINJUN%>) {
	//従業員順
		jTenpo = jSelCd.substring(0,12)
		 jJugyoin = jSelCd.substring(12)
		
		//【店舗CD】
		frmMeisai.hidselMeisaiTenpo.value = jTenpo;
		//【従業員CD】
		frmMeisai.hidselMeisaiJugyoin.value = jJugyoin;
	}else{
	//対象期間順
		//【店舗CD】
		frmMeisai.hidselMeisaiTenpo.value = jSelCd;
	}
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);	// 検索実行ボタン
	asjSetImgKeisanDisplay(0);		// 警告再計算ボタン
	asjSetImgDownLoadDisplay(0);	// ダウンロードボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(0,0);
	
	
}
-->
</script>
<%
End Sub
%>