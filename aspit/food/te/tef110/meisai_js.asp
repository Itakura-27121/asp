<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForMeisai() 
'*  機能概要    : 検索部用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
Call cfChgNumToStr     'カンマ編集処理
Call cfChgStrToNum     'カンマ削除
Call cfFormatNumber    '文字列フォーマット
Call cfFmtPoint        '小数点フォーマット
%>

<script Language="JavaScript">
<!--

<% Call csFuncToHankaku %>
<% Call csFuncIsNumeric2 %>

// ==========================================
// 機能概要: Enterキー押下時処理(PCのみ)
// ==========================================
$(document).bind("keydown",
  function (e) {
      if(cfEqDeviceType(G_CON_DEVICE_PC)) {
          if(cfIsKeyPressEnter(event)) {
			  //当年予算金額でEnterが押された場合
			  if ((event.srcElement.id).indexOf("idTxtInput") != -1) {				  
				  var xIdx = (event.srcElement.id).slice(10);
				  
				  //最後の行かどうか？
				  xIdx = Number(xIdx) + 1;
				  if (document.getElementById("idTxtInput" + xIdx) == undefined) {
					  //1行目へフォーカス移動
					  frmMeisai.idTxtInput1.focus();
					  frmMeisai.idTxtInput1.select();
				  } else {
				      // 次の行へフォーカス移動
				      document.getElementById("idTxtInput" + xIdx).focus();
				      document.getElementById("idTxtInput" + xIdx).select();
				  }
			  } 
  	  	  }
  	  }
});


// ==========================================
// 機能概要: 予測金額テキストからフォーカスロスト時の処理
// ==========================================
function asjTxtItemOnBlur(vObjName, vShosu, xAvgFlg)
{
	// 値が0の場合、0(または0.00)をセットする
	var jVal = vObjName.value;
	
	if (jVal == "") {
		if (vShosu == 0){
			vObjName.value = "0";
		} else {
			vObjName.value = "0.00";
		}
	}
	
	// 全角数値を半角数値に変換
	if (csFuncToHankaku(vObjName)==false){
		return false;
	}
	
	//必要人数の編集
	cfFormatNumber(vObjName, 3, vShosu, 1, false);
	
	// 売上金額のフォーマット
	if (xAvgFlg == 1) {
		cfFormatNumber(vObjName, 8, 0, 1, false);
	}
}

// ==========================================
// 機能概要: 予測金額テキスト入力チェック
// ==========================================
function asjChkWorkerNum()
{
	var jIdx;
	var boxCnt = frmMeisai.hidRecCount.value;
	
	// 入力値(人数) のチェック
	for (jIdx = 0; jIdx <= boxCnt - 1; jIdx++) {
		if (asjChkInputItem(jIdx, "Ninzu") == false) {
			return false;
		}
	}
	
	// 売上平均金額のチェック(確定人数以外の場合)
	var jTempValue;
	
	if ('<%=apRequiredWorkerKbn%>' != "2") {
		for (jIdx = 0; jIdx <= 6; jIdx++) {
			// ﾃｷｽﾄﾎﾞｯｸｽの値を一時保存(ﾁｪｯｸ時、ｶﾝﾏを除去するため)
			jTempValue = frmMeisai.txtKingaku[jIdx].value;
			
			if (asjChkInputItem(jIdx, "Kingaku") == false){ 
				// エラー時、保存していた値を戻す
				frmMeisai.txtKingaku[jIdx].value = jTempValue;
				return false;
			}
		}
	}
	
	// チェックOK
	return true;
}

// ==========================================
// 機能概要: 入力チェック
// ==========================================
function asjChkInputItem(vIdx, vInputKind)
{
	var jNumSeisu;
	var jNumShosu;
	var jDefaultZero
	var jObj;
	var jValue
	
	// 初期値、整数、小数桁数設定
	if (vInputKind == "Kingaku") {
		// 平均売上金額の入力チェック
		jObj = frmMeisai.txtKingaku[vIdx];
		
		// 平均売上金額の場合、カンマを除去した値を一旦セット
		jObj.value = jObj.value.split(",").join("");
		
		jValue = jObj.value;
		jDefaultZero = "0";
		jNumSeisu = 8;
		jNumShosu = 0;
		
	} else {
		// 必要人員数の入力チェック
		jObj = frmMeisai.txtNinzu[vIdx];
		jValue = jObj.value;
		
		if ('<%=apRequiredWorkerKbn%>' == "2") {
			// 確定人数
			jDefaultZero = "0";
			jNumSeisu = 3;
			jNumShosu = 0;
		} else {
			// 標準生産性、勤怠実績、全員配置
			jDefaultZero = "0.00";
			jNumSeisu = 3;
			jNumShosu = 2;
		}
	}
	
	// 未入力の場合、"0.00"または"0"をセット
	if (jValue == "") {
		jObj.value = jDefaultZero;
	}
	
	// 全角数値を半角数値に変換
	if (csFuncToHankaku(jObj)==false){
		return false;
	}
	
	// 数値、桁数チェック
	if(!csFuncIsNumeric2(jObj, jNumSeisu, jNumShosu)){ 
		return false; 
	}
	
	// マイナス値チェック
	if (jValue < 0) {
		alert(MSG_ERR003_1);
		jObj.focus();
		return false;
	}
	
	// 入力値フォーマット
	cfFormatNumber(jObj, jNumSeisu, jNumShosu, 1, false);
	
	return true;
}

// ==========================================
// 機能概要: 更新処理実行
// ==========================================
function asjUpdateExec()
{
	// 入力チェック
	if (asjChkWorkerNum() == false) {
		return false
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

-->
</script>
<%
End Sub
%>