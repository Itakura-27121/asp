<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*                : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　    : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.7.11 新勤怠管理4次フェーズ対応 by 江崎
'*            : Rev 14.7.24  勤怠シフト改善１次対応 by 安田
'*  　　　　　: Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
<script Language="JavaScript">
<!--
// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick_Hibetu(){
	var jSelIdx;
	var jValue;
	
	if($("input[name=hidTER10]").val()=="2"){
	//日別
		// 現在選択値の値を隠し項目にセット(本部ログイン時かつ日付指定)
	    if (frmKensaku.hidTenpoKbn.value == "1" && frmMeisai.hidJoken.value == "0") {
		
			jSelIdx = frmMeisai.hidSelPos.value; 
			jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
		} else {
			// 店舗ログイン時は隠し項目のValue値より
			jValue = frmMeisai.selTenpoMeisai.value;
		}
	}else{
	//従業員別
		// 現在選択値の値を隠し項目にセット
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selEnployeeMeisai[jSelIdx].value;
		frmMeisai.hidselMeisaiEmployee.value = jValue;
	}

	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
	asjExecute(2, 0, 1);
}

// ==========================================
// 機能概要: PDF(選択従業員)出力ボタン押下
// ==========================================
function asjOutPDFOnClick_jugyoin(){
	var jSelIdx;
	var jValue;
	
	jSelIdx = frmMeisai.hidSelPos.value; 
	
	// 現在選択値の値を隠し項目にセット
	jValue = frmMeisai.selEnployeeMeisai[jSelIdx].value;
	frmMeisai.hidselMeisaiEmployee.value = jValue;
	
	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
	asjExecute(2, 0, 1);
}

// ==========================================
// 機能概要: PDF(全店舗・全従業員)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 表示制御 - ボタンを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
	asjExecute(2, 0, 0);
}

// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: 対象日ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiDateChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiDate.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: 従業員ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiEmployeeChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiEmployee.value = jValue;
	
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
	
	if($("input[name=hidTER10]").val()=="2"){
	//日別
		if (frmMeisai.hidJoken.value == "1" && $("#selDate_meisai")[0].nodeName.toLowerCase() == "select") {
			// 現在選択値の次(前)の値を隠し項目にセット
			jValue = frmMeisai.selDateMeisai[jSelIdx].value;
			frmMeisai.hidselMeisaiDate.value = jValue;
		} else {
			// 現在選択値の次(前)の値を隠し項目にセット
			jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
			frmMeisai.hidselMeisaiTenpo.value = jValue;
		}
		
		// 表示制御 - ボタン、検索条件エリアを非表示に
		asjAllCommandButtonDispChange(0);
		
		// Ajax起動処理呼び出し(検索実行・明細からの呼出)
		asjExecute(1, 0, 1);
	}else{
	//従業員別
		// 現在選択値の次(前)の値を隠し項目にセット
		jValue = frmMeisai.selEnployeeMeisai[jSelIdx].value;
		frmMeisai.hidselMeisaiEmployee.value = jValue;
		
		// 表示制御 - ボタン、検索条件エリアを非表示に
		asjAllCommandButtonDispChange(0);
		
		// Ajax起動処理呼び出し(検索実行・明細からの呼出)
		asjExecute(1, 0, 1);
	}	
}


// ==========================================
// 機能概要: 乖離時間レイヤーを表示
// ==========================================
function asjOpenKairiTime() {
	    //表示位置判断
    if($("#hidTER10").val() == "2"){
    	$("#divConfigKairiTimeArea").css("left","1000px")
    }else{
    	$("#divConfigKairiTimeArea").css("left","600px")
    }
    // 乖離時間説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigKairiTimeArea");
    // ajax設定
    $.ajaxSetup({ timeout: 10000, type: "GET" });
    // 乖離時間説明文画面読込み開始
    $("#divConfigKairiTimeArea").load
		("../ter100/sub_kairitime_layer.asp"
		 , function(text, status) { asjOnclick_CallBack(text, status); }
		);
}

// ==========================================
// 機能概要: 着地予測時間レイヤーを表示
// ==========================================
function asjOpenChakuchiYosoku() {
    // 着地予測時間説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigChakuchiYosokuArea");    
    // ajax設定
    $.ajaxSetup({ timeout: 10000, type: "GET" });
    // 着地予測時間説明文画面読込み開始
    $("#divConfigChakuchiYosokuArea").load
		("../ter100/sub_chakuchiyosoku_layer.asp"
		 , function(text, status) { asjOnclick_CallBack(text, status); }
		);
}


// ==========================================
// 機能概要：非同期通信終了時処理(loadのコールバック)
// ==========================================
function asjOnclick_CallBack(text, status) {
	// Wait画像非表示
	$("#Ajax_divWait").hide();
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {
		return;
	}
	if (status == "success") {
		// 通信成功
	//	afShowLayer("idKensakuLayer");
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}

// ==========================================
// 機能概要：Ajax用セッションタイムアウトチェック(共通関数とはurlが異なる)
// ==========================================
 
function asjSessionCheck_Ajax(xText){
	if (xText != null && xText != undefined) {
		if (xText.indexOf("errormsg.asp?errorCd=0") >= 0) {
			top.window.location.href = "../../../../food/common/errormsg.asp?errorCd=0";
			return false;
		}
	}
	return true;
}

-->
</script>
<%
End Sub
%>