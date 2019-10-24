<!-- common_js.asp -->
<%
'************************************************************************
'*	ファイル名　: common_js.asp
'*  機能概要　　: 共通のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Common()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Common()
'*  機能概要　: 共通のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//Ajax開始処理
function asExexute_AjaxStart(){

	// Wait画像表示
//	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

}

//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
//	$("#Ajax_divWait").hide();
//	// Wait画像(ﾚｲﾔｰ)非表示
//	$("#Ajax_divWait_Second").hide();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMessage").html(jHtml);
}

//Right関数
function afRight(vObject,vLength){

var jLength = vObject.length;

	return ( vObject.substring(jLength-vLength,jLength) );
}


//値が""の場合、0にする
function asSetNullToZero(vValue){

	jValue = vValue;
	if (jValue == ""){
		jValue = 0;
	}
	return Number(jValue);
}

//値が0の場合、""にする
function asSetZeroToNull(vValue){

	jValue = vValue;
	if (Number(jValue) == 0){
		jValue = "";
	}
	return jValue;
}

//パスワードの文字妥当性チェック
function asCheckStringPassWord(vPassWord){

	var jLower  = 'qwertyuiopasdfghjklzxcvbnm';
	var jUpper  = 'QWERTYUIOPASDFGHJKLZXCVBNM';
	var jNumber = '1234567890';
	var jSign   = '-^;.!#$=+_';
	
	var jCheck = jLower + jUpper + jNumber + jSign;
	var jIdx;
	var jVal;
	
	for (jIdx=0; jIdx < vPassWord.length; jIdx++){
		jVal = vPassWord.charAt(jIdx);
		if (jCheck.indexOf(jVal) == -1){
			alert('パスワードには、半角英数字　および\n半角記号　' + jSign + '　以外使用できません。');
			return false;
		}
	}
	return true;
}


//-->
</script>
<%
End Sub
%>