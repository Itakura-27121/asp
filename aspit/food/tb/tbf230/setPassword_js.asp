<!-- setPassword_js.asp -->
<%
'************************************************************************
'*	ファイル名　: setPassword_js.asp
'*  機能概要　　: パスワード設定画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_SetPassword()
'************************************************************************
'*  関数名　　: Sub asJavaScript_SetPassword()
'*  機能概要　: パスワード設定画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//削除処理
function asSetPassWord_Delete(){

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	//パスワードを空に
	document.frmSubWinPassWord.txtNewPassWord_1.value = '';
	document.frmSubWinPassWord.txtNewPassWord_2.value = '';

	//Ajax読込処理
	asAjaxSetPassword()
}

//保存処理
function asSetPassWord_Save(){

	//入力チェック
	if (afCheckSetPassWord_Save()==false){return false;}

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	//Ajax読込処理
	asAjaxSetPassword()
}

//保存時入力チェック
function afCheckSetPassWord_Save(){

	//ブランクチェック
	if (document.frmSubWinPassWord.txtNewPassWord_1.value==''){
		alert('新しいパスワードを入力してください');
		document.frmSubWinPassWord.txtNewPassWord_1.focus();
		return false;
	}
	if (document.frmSubWinPassWord.txtNewPassWord_2.value==''){
		alert('確認のため、新しいパスワードを再度入力してください');
		document.frmSubWinPassWord.txtNewPassWord_2.focus();
		return false;
	}

	//桁数チェック
	if (csFuncChkLength(document.frmSubWinPassWord.txtNewPassWord_1,8)==false){return false;}
	
	//確認パスワードと合っているか
	if (document.frmSubWinPassWord.txtNewPassWord_1.value != document.frmSubWinPassWord.txtNewPassWord_2.value){
		alert('パスワードが一致しません。再度入力してください。');
		document.frmSubWinPassWord.txtNewPassWord_1.value = '';
		document.frmSubWinPassWord.txtNewPassWord_2.value = '';
		document.frmSubWinPassWord.txtNewPassWord_1.focus();
		return false;
	}
	
	//文字列に不正が無いか
	if (asCheckStringPassWord(document.frmSubWinPassWord.txtNewPassWord_1.value)==false){return false;}
	
	return true;
}

//Ajax読込処理
function asAjaxSetPassword(){

	 //Ajax処理
	 $("#divPassWord").load("setPassword.asp"
	, {
	 hidKigyoCode      : document.frmSubWinPassWord.hidKigyoCode.value		//企業CD
	,hidTenpoCode      : document.frmSubWinPassWord.hidTenpoCode.value		//店舗CD
	,hidToDay          : document.frmSubWinPassWord.hidToDay.value			//本日日付
	,hidUserId         : document.frmSubWinPassWord.hidUserId.value			//ユーザID
	,txtSearchJugyouin : document.frmSubWinPassWord.txtSearchJugyouin.value	//検索用従業員CD
	,txtSetPassWord    : document.frmSubWinPassWord.txtNewPassWord_1.value	//パスワード
	,hidExeFlg         : document.frmSubWinPassWord.hidExeFlg.value			//実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)
	,hidPhase          : document.frmSubWinPassWord.hidPhase.value			//処理フェーズ
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})
}

//-->
</script>
<%
End Sub
%>