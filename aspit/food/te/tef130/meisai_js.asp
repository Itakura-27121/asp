<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細画面用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.6.7 新規作成 by 小川
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForMeisai() 
'*  機能概要    : 明細画面用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.6.7 新規作成 by 小川
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************
Call cfFormatNumber    '文字列フォーマット
%>
<script Language="JavaScript">
<!--

<% Call csFuncIsBlank %>       //必須チェック
<% Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<% Call csFuncIsNumeric2 %>    //数字、桁数チェック

// ==========================================
// 機能概要: Enterキー押下時処理(PCのみ)
// ==========================================
$(document).bind("keydown",
  function (e) {
      if(cfEqDeviceType(G_CON_DEVICE_PC)) {
          if(cfIsKeyPressEnter(event)) {
			  //当年予算金額でEnterが押された場合
			  if ((event.srcElement.id).indexOf("idTxtNinzu") != -1) {				  
				  var xIdx = (event.srcElement.id).slice(10);
				  
				  //最後の行かどうか？
				  xIdx = Number(xIdx) + 1;
				  if (document.getElementById("idTxtNinzu" + xIdx) == undefined) {
					  //1行目へフォーカス移動
					  frmMeisai.idTxtNinzu1.focus();
				  } else {
				      // 次の行へフォーカス移動
				      document.getElementById("idTxtNinzu" + xIdx).focus();
				  }
			  } 
  	  	  }
  	  }
});

// ==========================================
// 機能概要: 更新ボタン押下
// ==========================================
 function asjUpdateExecute(){
	
    // 明細画面の入力内容チェック
	if (!asjCheckInput()) {
		return;
	}
	
	// 「更新してもよろしいですか？」
	if (!confirm(MSG_COMF003)) {
		return false;
	}
	
	// ﾎﾞﾀﾝ制御、ﾌｪｰｽﾞ設定、submit処理
	asjAllCommandButtonDispChange(0);
	frmMeisai.hidPhase.value = '<%=P_CON_PHASE_UPDATE%>';
	frmMeisai.submit();
}
 

// ==========================================
// 機能概要: 明細画面の入力内容チェック処理
// @return true:チェック結果がOK、false:チェック結果がNG
// ==========================================
function asjCheckInput() {
    
    var jIdx
    var jRecCnt = frmMeisai.hidRecCnt.value;
    
    //最少人数のチェック
    for (jIdx = 0; jIdx <= jRecCnt - 1; jIdx++) {
		
		//ブランクチェック
		if (!csFuncIsBlank(frmMeisai.txtNinzu[jIdx], "最少人数")) {
			return false;
		}
		
		//最少人数を全角から半角へ変換
		if (!csFuncToHankaku(frmMeisai.txtNinzu[jIdx])) {
			return false;
		}
		
		//数値、桁数チェック
		if (!csFuncIsNumeric2(frmMeisai.txtNinzu[jIdx], 3, 0)) {
			return false;
		}
		
		// マイナス値チェック
		if (frmMeisai.txtNinzu[jIdx].value < 0) {
			alert(MSG_ERR003_1);
			frmMeisai.txtNinzu[jIdx].focus();
			return false;
		}
	}
    // チェックOK
	return true;
}


// ==========================================
// 機能概要: 必要人数ﾛｽﾄﾌｫｰｶｽ時編集処理
// ==========================================
function afFormatNinzu(xRow){
	
	//未入力時 デフォルト値(0.00)を表示
	if (frmMeisai.txtNinzu[xRow].value == ''){
		frmMeisai.txtNinzu[xRow].value = "0";
		return true
	}
	
	//全角数値を半角数値に変換
	if (csFuncToHankaku(frmMeisai.txtNinzu[xRow])==false){
		return false;
	}
	
	//必要人数の編集
	cfFormatNumber(frmMeisai.txtNinzu[xRow],3,0,1,false);
}

-->
</script>
<%
End Sub
%>