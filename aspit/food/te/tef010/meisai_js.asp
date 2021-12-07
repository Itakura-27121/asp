<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 19.11.11 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForMeisai() 
'*  機能概要    : 検索部用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'*              : Rev 19.11.11 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
Call cfChgNumToStr     'カンマ編集処理
Call cfChgStrToNum     'カンマ削除
Call cfFormatNumber    '文字列フォーマット
Call cfFmtPoint        '小数点フォーマット
Call csRoundNumber     '四捨五入
%>

<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: Enterキー押下時処理(PCのみ)
// ==========================================
$(document).bind("keydown",
  function (e) {
      if(cfEqDeviceType(G_CON_DEVICE_PC)) {
          if(cfIsKeyPressEnter(event)) {
			  //テキストボックスでEnterが押された場合
			  if ((event.srcElement.id).indexOf("idTxtInput") != -1) {				  
				  var xIdx = (event.srcElement.id).slice(10);
				  
				  //最後の行かどうか？
				  xIdx = Number(xIdx) + 1;
				  if (document.getElementById("idTxtInput" + xIdx) == undefined) {
					  //1行目へフォーカス移動
					  frmMeisai.idTxtInput0.focus();
				  } else {
				      // 次の行へフォーカス移動
				      document.getElementById("idTxtInput" + xIdx).focus();
				  }
			  } 
  	  	  }
  	  }
});


// ==========================================
// 機能概要: 平均売上金額・平均客数テキストからフォーカスロスト時の処理
// ==========================================
function asjTxtItemOnBlur(vIdx, vInputKind)
{
// vIdx:対象位置インデックス
// vInputKind:対象テキスト(平均売上金額・平均客数テキスト)

	var jObj;				// オブジェクト
	var jNumSeisu;			// 整数桁数
	var jNumShosu;			// 小数桁数


	asCurrency(vIdx, vInputKind);

    // 合計値を計算
		if (asjReCalcTotal(vInputKind) == false) {
		}

		// 構成比を再計算
		if (asjReCalcRatio(vInputKind) == false) {
		}
	
		// 客単価を再計算
		if (asjReCalcCustTransaction(vIdx) == false) {
		}
	}



// ==========================================
    // 機能概要: 未入力の場合の"0"のセット、カンマ編集
// ==========================================
function asCurrency(vIdx, vInputKind)
{
    // vIdx:対象位置インデックス
    // vInputKind:対象テキスト(平均売上金額・平均客数テキスト)

    var jObj;				// オブジェクト
    var jValue;				// 入力値
    var jNumSeisu;			// 整数桁数
    var jNumShosu;			// 小数桁数
    var jChkResult;
	
    // 入力されている値設定
    if (vInputKind == "Kingaku") {
        // 平均売上金額
        jObj = frmMeisai.txtSales[vIdx];
        jNumSeisu = 8;
        jNumShosu = 0;
    } else {
        // 平均客数
        jObj = frmMeisai.txtCustomers[vIdx];
        jNumSeisu = 6;
        jNumShosu = 0;
    }
	
    // 未入力の場合、"0"をセット
    if (jObj.value == "") {
        jObj.value = 0;
        document.frmKensaku.hidInputChkFlg.value = 0;
    }
	
    // 入力値フォーマット
    cfFormatNumber(jObj, jNumSeisu, jNumShosu, 1, false);
	
    document.frmKensaku.hidInputChkFlg.value = 0;
}


// ==========================================
// 機能概要: 入力チェック
// ==========================================
function asjChkInputItem(vIdx, vInputKind)
{
// vIdx:対象位置インデックス
// vInputKind:対象テキスト(平均売上金額・平均客数テキスト)

	var jObj;				// オブジェクト
	var jValue;				// 入力値
	var jNumSeisu;			// 整数桁数
	var jNumShosu;			// 小数桁数
	var jChkResult;
	
	// 入力されている値設定
	if (vInputKind == "Kingaku") {
		// 平均売上金額
		jObj = frmMeisai.txtSales[vIdx];
		jNumSeisu = 8;
		jNumShosu = 0;
	} else {
		// 平均客数
		jObj = frmMeisai.txtCustomers[vIdx];
		jNumSeisu = 6;
		jNumShosu = 0;
	}
	
	// 未入力の場合、"0"をセット
	if (jObj.value == "") {
		jObj.value = 0;
		document.frmKensaku.hidInputChkFlg.value = 0;
		return true;
	}
	
	jValue = jObj.value.split(",").join("");
	jObj.value = jValue;
	
	// 全角数値を半角数値に変換
	cfConvertToHankaku(jObj);
	
	jChkResult = 0;
	
	// マイナス値チェック
	if (!cfValidateMinus(jObj)) {
		document.frmKensaku.hidInputChkFlg.value = 1;
		return false;
	}
	
	// 数値、桁数チェック
	if (!cfValidateIsNumeric2(jObj, jNumSeisu, jNumShosu)) {
		document.frmKensaku.hidInputChkFlg.value = 1;
		return false;
	}
	
	// 入力値フォーマット
	cfFormatNumber(jObj, jNumSeisu, jNumShosu, 1, false);
	
	document.frmKensaku.hidInputChkFlg.value = 0;
	return true;
}

// ==========================================
// 機能概要: 合計値を再計算
// ==========================================
function asjReCalcTotal(vInputKind)
{
// vInputKind:対象テキスト(平均売上金額・平均客数テキスト)

	var jIdx;
	var jBoxCnt = frmMeisai.hidRecCount.value;
	var jValue;
	var jObj;				// オブジェクト
	var jDispObj;			// 合計オブジェクト
	var jCulcWork;			// 再計算用ワーク
	
	// 入力されている値設定
	if (vInputKind == "Kingaku") {
		// 平均売上金額
		jObj = frmMeisai.txtSales;
		jDispObj = idSumSales;
	} else {
		// 平均客数
		jObj = frmMeisai.txtCustomers;
		jDispObj = idSumCustomers;
	}

	jCulcWork = 0;
	for (jIdx = 0; jIdx <= jBoxCnt - 1; jIdx++) {
		jCulcWork = Number(jCulcWork) + Number(cfChgStrToNum(jObj[jIdx].value));
	}

	// 合計を画面に表示
	jDispObj.innerText = cfChgNumToStr(Number(jCulcWork));

	return true;
}

// ==========================================
// 機能概要: 構成比を再計算
// ==========================================
function asjReCalcRatio(vInputKind)
{
// vInputKind:対象テキスト(平均売上金額・平均客数テキスト)

	var jIdx;
	var jBoxCnt = frmMeisai.hidRecCount.value;
	var jValue;
	var jObj;				// オブジェクト
	var jSumObj;			// 合計値
	var jReCulcWork;		// 再計算用ワーク
	var jDispObj;			// 合計オブジェクト
	
	// 入力されている値設定
	if (vInputKind == "Kingaku") {
		// 金額構成比(%)
		jObj = frmMeisai.txtSales;
		jDispObj = idSalesRatio;
		jHidObj = frmMeisai.hidSalesRatio;
		jSumObj = cfChgStrToNum(idSumSales.innerText);
	} else {
		// 客数構成比(%)
		jObj = frmMeisai.txtCustomers;
		jDispObj = idCustRatio;
		jHidObj = frmMeisai.hidCustRatio;
		jSumObj = cfChgStrToNum(idSumCustomers.innerText);
	}

	jValue = 0;
	jReCulcWork = 0;
	for (jIdx = 0; jIdx <= jBoxCnt - 1; jIdx++) {
		if (jSumObj != 0) {
			jReCulcWork = cfChgStrToNum(jObj[jIdx].value);
			jValue = Number(jReCulcWork) / Number(jSumObj) * 100;
			jValue = Math.round(jValue * 100);
			jValue = Number(jValue) / 100;
			jValue = jValue.toFixed(2);
		} else {
			jValue = "0.00";
		}
		jDispObj[jIdx].innerText = jValue;
		// 登録用(割合に変換)
		jHidObj[jIdx].value = Number(jValue) / 100;
	}

	return true;
}

// ==========================================
// 機能概要: 客単価を再計算
// ==========================================
function asjReCalcCustTransaction(vIdx)
{
// vIdx:対象位置インデックス

	var jValue;				// 客単価計算値
	var jSalesValue;		// 金額計算用(カンマを取り除いたもの)
	var jCustomersValue;	// 客数計算用(カンマを取り除いたもの)
	var jBoxCnt = frmMeisai.hidRecCount.value;
	
	jSalesValue = cfChgStrToNum(frmMeisai.txtSales[vIdx].value);
	jCustomersValue = cfChgStrToNum(frmMeisai.txtCustomers[vIdx].value);
	
	jSalesValue = asjIsNumber(jSalesValue);
	jCustomersValue = asjIsNumber(jCustomersValue);
	
	if ((jSalesValue == 0) || (jCustomersValue == 0)){
		jValue = 0;
	} else {
		// 平均売上金額 / 平均客数
		jValue = Number(jSalesValue) / Number(jCustomersValue);
		// 四捨五入
		jValue = csRoundNumber(jValue, 1, 1);
	}
	
	idCustTransaction[vIdx].innerText = cfChgNumToStr(Number(jValue));

	// 客単価の合計
	jSalesValue = 0;
	jCustomersValue = 0;
	jValue = 0;
	for (jIdx = 0; jIdx <= jBoxCnt - 1; jIdx++) {
		jSalesValue = Number(jSalesValue) + Number(cfChgStrToNum(frmMeisai.txtSales[jIdx].value));
		jCustomersValue = Number(jCustomersValue) + Number(cfChgStrToNum(frmMeisai.txtCustomers[jIdx].value));
	}

	if (jSalesValue == 0 || jCustomersValue == 0){
		jValue = 0;
	} else {
		jValue = Math.round(jSalesValue / jCustomersValue);
	}

	idSumCustTransaction.innerText = cfChgNumToStr(Number(jValue));

	return true;
}

// ==========================================
// 機能概要: 更新処理実行
// ==========================================
function asjUpdateExec()
{
	var jIdx;
	var jBoxCnt = frmMeisai.hidRecCount.value;

	// 入力チェックでエラーがない場合のみ実施
	if(document.frmKensaku.hidInputChkFlg.value == 0) {

		for (jIdx = 0; jIdx <= jBoxCnt - 1; jIdx++) {
			// 入力チェック(平均売上金額)
			if (asjChkInputItem(jIdx, "Kingaku") == false) {
				return false;
			}

			// 入力チェック(平均客数)
			if (asjChkInputItem(jIdx, "txtCustomers") == false) {
				return false;
			}

			// 合計値を計算
			if (asjReCalcTotal("Kingaku") == false) {
				return false;
			}

			// 合計値を計算
			if (asjReCalcTotal("Kyakusu") == false) {
				return false;
			}
	
		}
	
		// 構成比を再計算
		if (asjReCalcRatio("Kingaku") == false) {
			return false;
		}

		// 構成比を再計算
		if (asjReCalcRatio("Kyakusu") == false) {
			return false;
		}

		// 「更新してもよろしいですか？」
		if (!confirm(MSG_COMF003)) {
			return false;
		}
	
		// Phase設定・submit処理
		asjAllCommandButtonDispChange(0);
		frmMeisai.hidPhase.value = '<%=P_CON_UPDATE%>';
		frmMeisai.submit();
	}
}

// ==========================================
// 機能概要: 数値でない場合、0をセットする
// ==========================================
function asjIsNumber(vValue){
  if(typeof(vValue) != 'number' && typeof(vValue) != 'string'){
    return 0;
  }
  
  if(vValue == ''){
    return 0;
  }
  
  if(isNaN(vValue)){
    return 0;
  }
  
  return vValue;
}

-->
</script>
<%
End Sub
%>