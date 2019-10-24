<!-- setGPSMaster_js.asp -->
<%
'************************************************************************
'*	ファイル名　: setGPSMaster_js.asp
'*  機能概要　　: GPS範囲設定画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_SetGPSMaster()
'************************************************************************
'*  関数名　　: Sub asJavaScript_SetGPSMaster()
'*  機能概要　: GPS範囲設定画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%
Call csFuncIsNumeric2()
%>

$(function(){

	//マスタの値を再セット
	$('#IDhidGPS_MasterLatitude').val( document.frmSubWinGPS.hidGPSMasterLatitude.value );	//マスタの緯度
	$('#IDhidGPS_MasterLongitude').val( document.frmSubWinGPS.hidGPSMasterLongitude.value );//マスタの経度
	$('#IDhidGPS_MasterRange').val( document.frmSubWinGPS.hidGPSMasterRange.value );		//マスタの許可範囲(半径○m)

});

//削除処理
function asSetGPS_Delete(){

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	//実行フェーズの設定
	document.frmSubWinGPS.hidPhase.value = 2;

	//Ajax読込処理
	asAjaxSetGPS()
}

//保存処理
function asSetGPS_Save(){

	//入力チェック
	if (afCheckSetGPS_Save()==false){return false;}

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	//実行フェーズの設定
	document.frmSubWinGPS.hidPhase.value = 1;

	//Ajax読込処理
	asAjaxSetGPS()
}

//保存時入力チェック
function afCheckSetGPS_Save(){


//許可範囲
	//数値・桁数チェック
	if (csFuncIsNumeric2(document.frmSubWinGPS.txtGPSRange, 4, 0)==false){return false;}
	
	//マイナスチェック
	if (document.frmSubWinGPS.txtGPSRange.value < 0){
		alert('マイナスは入力出来ません。');
		document.frmSubWinGPS.txtGPSRange.focus();
		return false;
	}
	
	//ブランクチェック
	if (document.frmSubWinGPS.txtGPSRange.value == ''){
		alert('許可範囲を入力してください。');
		document.frmSubWinGPS.txtGPSRange.focus();
		return false;
	}

//パスワード
	//桁数チェック
	if (csFuncChkLength(document.frmSubWinGPS.txtGpsPassWord,8)==false){return false;}

	//文字列に不正が無いか
	if (asCheckStringPassWord(document.frmSubWinGPS.txtGpsPassWord.value)==false){return false;}

	return true;
}

//Ajax読込処理
function asAjaxSetGPS(){

	 //Ajax処理
	 $("#divSetGPS").load("setGPSMaster.asp"
	, {
	 hidKigyoCode    : document.frmSubWinGPS.hidKigyoCode.value		//企業CD
	,hidTenpoCode    : document.frmSubWinGPS.hidTenpoCode.value		//店舗CD
	,hidUserId       : document.frmSubWinGPS.hidUserId.value		//ﾕｰｻﾞID
	,hidNowLatitude  : $('#IDhidGPS_NowLatitude').val()				//現在の緯度
	,hidNowLongitude : $('#IDhidGPS_NowLongitude').val()			//現在の経度
	,hidNowAccident  : $('#IDhidGPS_NowAccident').val()				//現在の誤差
	,hidMasterLatitude  : document.frmSubWinGPS.hidGPSMasterLatitude.value	//マスタの緯度
	,hidMasterLongitude : document.frmSubWinGPS.hidGPSMasterLongitude.value	//マスタの経度
	,hidMasterRange     : document.frmSubWinGPS.hidGPSMasterRange.value		//マスタの許可範囲(半径○m)
	,hidPhase        : document.frmSubWinGPS.hidPhase.value			//処理フェーズ
	,txtGPSRange     : document.frmSubWinGPS.txtGPSRange.value		//使用可能範囲
	,txtGpsPassWord  : document.frmSubWinGPS.txtGpsPassWord.value	//パスワード
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})
}


//パスワード変更画面(GPS設定画面)表示
function asOpenPassWordWindow_GPS(){

	//入力チェック
	//桁数チェック
	if (csFuncChkLength(document.frmSubWinGPS.txtGpsPassWord,8)==false){return false;}

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	 //Ajax処理
	 $("#divPassWord").load("setPassword.asp"
	, {
	 hidKigyoCode   : document.frmSubWinGPS.hidKigyoCode.value		//企業CD
	,hidTenpoCode   : document.frmSubWinGPS.hidTenpoCode.value		//店舗CD
	,hidUserId      : document.frmSubWinGPS.hidUserId.value			//ユーザID
	,txtSetPassWord : document.frmSubWinGPS.txtGpsPassWord.value	//パスワード
	,hidExeFlg      : 2	//実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
			cfOpenPopupSecond('divPassWord');
		}
	})
}


//-->
</script>
<%
End Sub
%>