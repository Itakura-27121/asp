<!-- setPassword_js.asp -->
<%
'************************************************************************
'*	ファイル名　: setPassword_js.asp
'*  機能概要　　: パスワード設定画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_SetPassword()
'************************************************************************
'*  関数名　　: Sub asJavaScript_SetPassword()
'*  機能概要　: パスワード設定画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.18 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//入力処理
function asSetPassWord_Input(){

	//入力チェック
	if (afCheckSetPassWord_Input()==false){return false;}

	//フェーズの設定
	document.frmInputPassWord.hidSetPassWord_hidPhase.value = '1';

	//実行処理
	document.frmInputPassWord.submit();
}

//削除処理
function asSetPassWord_Delete(){

	//パスワードを空に
	document.frmChangePassWord.txtPassWord.value = '';
	document.frmChangePassWord.txtPassWord_2.value = '';

	//フェーズの設定
	document.frmChangePassWord.hidSetPassWord_hidPhase.value = '2';

	//実行処理
	document.frmChangePassWord.submit();
}

//保存処理
function asSetPassWord_Save(){

	//入力チェック
	if (afCheckSetPassWord_Save()==false){return false;}

	//フェーズの設定
	document.frmChangePassWord.hidSetPassWord_hidPhase.value = '2';

	//実行処理
	document.frmChangePassWord.submit();
}

//入力時入力チェック
function afCheckSetPassWord_Input(){

	//桁数チェック
	if (cfValidateLength(document.frmInputPassWord.txtPassWord,8)==false){return false;}

	return true;
}


//保存時入力チェック
function afCheckSetPassWord_Save(){

	//ブランクチェック
	if (document.frmChangePassWord.txtPassWord.value==''){
		alert('新しいパスワードを入力してください');
		document.frmChangePassWord.txtPassWord.focus();
		return false;
	}
	if (document.frmChangePassWord.txtPassWord_2.value==''){
		alert('確認のため、新しいパスワードを再度入力してください');
		document.frmChangePassWord.txtPassWord_2.focus();
		return false;
	}

	//桁数チェック
	if (cfValidateLength(document.frmChangePassWord.txtPassWord,8)==false){return false;}

	//確認パスワードと合っているか
	if (document.frmChangePassWord.txtPassWord.value != document.frmChangePassWord.txtPassWord_2.value){
		alert('パスワードが一致しません。再度入力してください。');
		document.frmChangePassWord.txtPassWord.value = '';
		document.frmChangePassWord.txtPassWord_2.value = '';
		document.frmChangePassWord.txtPassWord.focus();
		return false;
	}
	
	//文字列に不正が無いか
	if (asCheckStringPassWord(document.frmChangePassWord.txtPassWord.value)==false){return false;}
	
	return true;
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