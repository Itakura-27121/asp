<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.4.9   新勤怠管理3次フェーズ対応  by 池松
'*                : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*                : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*                : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.4.9   新勤怠管理3次フェーズ対応  by 池松
'*            : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*            : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*            : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: セル表示設定
// ==========================================
function asjColDisplaySet(jIdx, jDisp){
	
	$(".cell_ColClose" + jIdx).toggle(jDisp);

}

// ==========================================
// 機能概要: 表示制御用クッキーのキーを返す
// ==========================================
function asjGetHideDetailCookieKey(){
	
    return $("#hidPersonalCostRateCalculateMethod").val() === "0" ? "HideDetail_TAR940" : "HideDetail_Yosan_TAR940";

}

// ==========================================
// 機能概要: セル「閉じる」ボタン押下
// ==========================================
function asjImgColCloseClick(jIdx){

	asjColDisplaySet(jIdx, false);
	
	// 表示状態をCookieに保存
	asjSaveColumnHideInfo(jIdx, false);
}

// ==========================================
// 機能概要: 明細項目の表示制御をクッキーに保存する
// ==========================================
function asjSaveColumnHideInfo(jIdx, jShow) {
	// jShow ⇒ true:表示 / false:非表示

	// Cookieより表示制御状態を取得
    var jVal = csGetCookie(asjGetHideDetailCookieKey());
	if (jVal == "") {
		// 値が取れない場合、初期値をセット(フラグ=0=全て表示)
		jVal = "0000000000000000000000000000"
	}

	var newVal = "";
	for ( var i = 0; i < 28; i++ ){
		// 表示状態を保存するCookie配列を生成
		if (i == jIdx) {
			// 選択番目の場合、表示状態をセット(trueなら0を、falseなら1をセット)
			newVal = newVal + (jShow ? "0" : "1");
		} else {
			// 選択番目以外の場合、Cookieから取得した値をセット
			newVal = newVal + jVal.charAt(i);
		}
	}
	
	// 値をCookieに保存する
	csSetCookie(asjGetHideDetailCookieKey(), newVal);
}

// ==========================================
// 機能概要: 全項目表示ボタン押下
// ==========================================
function asjMeisaiItemAllDisp(){
    var array;

    array=String($("#hidNotDisplayColumnNo").val()).split("|");

    for (var xIdx = 0; xIdx < array.length - 1; xIdx++) {
        asjColDisplaySet(array[xIdx], true);
    }

	// Cookieの削除(全て「表示」で登録し直す)
	var jInitVal = "0000000000000000000000000000"
	csSetCookie(asjGetHideDetailCookieKey(), jInitVal);
}

// ==========================================
// 機能概要: 明細表示時、Cookie値より表示状態を取得・セット
// ==========================================
function asjMeisaiDispSet(){
	var jVal;
	var array;

	array=String($("#hidNotDisplayColumnNo").val()).split("|");

	for (var xIdx = 0; xIdx < array.length - 1; xIdx++) {
	    // Cookie値の取得、表示状態セット
	    jVal = asjGetColumnHideInfo(array[xIdx]);
	    asjColDisplaySet(array[xIdx], jVal);
	}
}

// ==========================================
// 機能概要: 明細項目の表示制御をクッキーから取得する
// ==========================================
function asjGetColumnHideInfo(jValIdx) {

	// Cookieより表示項目を取得
    var jVal = csGetCookie(asjGetHideDetailCookieKey());
	
	if (jVal == null) {
		return true;
	}
	
	// 指定番目のCookie値を返す 【0:表示 / 1:非表示】
	return (jVal.charAt(jValIdx) != "1");
}


// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelMeisaiKigyo.value = jKigyoCd;
	frmKensaku.hidSelMeisaiTenpo.value = jTenpoCd;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1, 0);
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

	frmKensaku.hidSelMeisaiKigyo.value = jKigyoCd;
	frmKensaku.hidSelMeisaiTenpo.value = jTenpoCd;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);

	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1, 0);
}

// ==========================================
// 機能概要: PDF(全店舗)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);

	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
	asjExecute(2, 0, 0, 0);
}

// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	// 現在選択値の値を隠し項目にセット(本部ログイン時)
	if(<%cwStr(CLng(apintKbn))%> == 1){
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	} else {
		// 店舗ログイン時は隠し項目のValue値より
		jValue = frmMeisai.selTenpoMeisai.value;
	}
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelMeisaiKigyo.value = jKigyoCd;
	frmKensaku.hidSelMeisaiTenpo.value = jTenpoCd;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、企業CDを条件に含む)
	asjExecute(2, 0, 1, 0);
}

// ==========================================
// 機能概要: 再計算ボタン押下
// ==========================================
function asjReCalcOnClick(){
	var jSelIdx;
	var jValue;

	// 現在選択値の値を隠し項目にセット(本部ログイン時)
	if(<%cwStr(CLng(apintKbn))%> == 1){
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	} else {
		// 店舗ログイン時は隠し項目のValue値より
		jValue = frmMeisai.selTenpoMeisai.value;
	}
	var jKigyoCd = jValue.slice(0,8);
	var jTenpoCd = jValue.slice(-5);

	frmKensaku.hidSelMeisaiKigyo.value = jKigyoCd;
	frmKensaku.hidSelMeisaiTenpo.value = jTenpoCd;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(再計算、Wk作成無、店舗CDを条件に含む、ログ出力有)
	asjExecute(3, 0, 1, 1);
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(jFlg)
{
	asjSetImgKensakuDisplay(jFlg);  // 検索実行ボタン
	asjSetImgPrevDisplay(jFlg);		// プレビューボタン
	asjSetImgDownLoadDisplay(jFlg);	// ダウンロードボタン
	asjSetImgPdfSetDisplay(jFlg);   // 帳票設定ボタン
}

// ==========================================
// 機能概要: 明細日付リンク押下
// ==========================================
function asjDateLinkOnClick(jDate) {

	// パラメータ設定
    $("input[name='hidPageMove']").val("tef060");
	$("input[name='selKigyo']").val(frmKensaku.hidSelMeisaiKigyo.value);
	$("input[name='selTenpo']").val(frmKensaku.hidSelMeisaiTenpo.value);
	$("input[name='selUriage']").val(jDate);
	$("input[name='wkCreateDate']").val(frmKensaku.hidWkCreateDate.value);
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(ページ遷移用)
	asjExecuteForPageMove(jDate);
}


// ==========================================
// 機能概要: 履歴登録、ページ遷移
// ==========================================
 function asjExecuteForPageMove(jDate){
 var jWkCreateDate

	jWkCreateDate = frmKensaku.hidWkCreateDate.value;


	//明細画面をｸﾘｱ
	$("#divMeisai").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	//検索条件非表示
    $("#divKensaku").hide();
	
	//出力条件ボタン制御
    $("#idSearchLayer").attr("src","<%cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA)%>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
	var xDataMap={
        selTaisyoYear       : frmKensaku.hidSelTaisyoYear.value
        ,selTaisyoMonth     : frmKensaku.hidSelTaisyoMonth.value
        ,rdoEstimateKind    : frmKensaku.hidRdoEstimateKind.value
        ,rdoEstimateRange   : frmKensaku.hidRdoEstimateRange.value
        ,selGetsudoY        : frmKensaku.hidSelGetsudoY.value
        ,selGetsudoM        : frmKensaku.hidSelGetsudoM.value
        ,selPastRange       : frmKensaku.hidSelPastRange.value
        ,selFromYear        : frmKensaku.hidSelYF.value
        ,selFromMonth       : frmKensaku.hidSelMF.value
        ,selFromDay         : frmKensaku.hidSelDF.value
        ,selToYear          : frmKensaku.hidSelYT.value
        ,selToMonth         : frmKensaku.hidSelMT.value
        ,selToDay           : frmKensaku.hidSelDT.value
        ,selKigyoList       : frmKensaku.hidSelKigyo.value
        ,selTenpoList       : frmKensaku.hidSelTenpo.value
        ,rdoAmount          : frmKensaku.hidRdoAmount.value
        ,rdoRptOutput       : frmKensaku.hidRdoRptOutput.value
        ,editFlg            : 1
        ,wkCreateFlg        : 0
        ,wkCreateDate       : jWkCreateDate
        ,addJyokenTenpo     : 0
        ,searchKigyoCd      : frmKensaku.hidSelMeisaiKigyo.value
        ,searchTenpoCd      : frmKensaku.hidSelMeisaiTenpo.value
        ,kitenbi            : frmKensaku.Select_Common_KitenDay.value
        ,logInsFlg          : 1
        ,pageMove           : "go"
        ,uridate            : jDate
        ,sessID             : ""
        ,backflg            : 0
        ,hidPage            : frmKensaku.hidPage.value
        ,hidDate            : frmKensaku.hidDate.value
        ,hidTime            : frmKensaku.hidTime.value

	}

	csAspitLoad({
	    selector   : "#divMeisai"
       ,name       : "asjExecuteForPageMove"
       ,url        : "../tar940/crw.asp"
       ,data       : xDataMap
       ,procid     : "<% cwStr(SESSION("PROCID")) %>"
       ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理

           if (!csSessionCheck_Ajax(responseText)) {
               return;
           } else {
	
               if (textStatus == "success") {
                   // 通信成功 ⇒ 画面遷移のため、遷移用フォームをsubmit
                   $("#idFrmPageMove").submit();
               } else if (textStatus == "timeout") {
                   // ﾀｲﾑｱｳﾄ
                   asjSetTimeOutHtml();
               } else {
                   // 通信失敗
                   alert(MSG_ERR010);
               }
           }

	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
	    }
    });
}
-->
</script>
<%
End Sub
%>