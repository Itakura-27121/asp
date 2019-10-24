<!-- shukkinList_js.asp -->
<%
'************************************************************************
'*	ファイル名　: shukkinList_js.asp
'*  機能概要　　: 勤務者一覧のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*				: Rev 12.11.21 iOS6,Android4対応 by 高木
'*              : Rev 15.6.22 デバイス判定対応 by 吉村
'************************************************************************
%>

<%
Sub asJavaScript_shukkinList()
'************************************************************************
'*  関数名　　: Sub asJavaScript_shukkinList()
'*  機能概要　: 勤務者一覧のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*			  : Rev 12.11.21 iOS6,Android4対応 by 高木
'*            : Rev 15.6.22 デバイス判定対応（cfGetDeviceType→cfEqDeviceType） by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--


	//--------------------------------------------
	//----- 日付関連の設定 -----------------------
	//--------------------------------------------
	document.frmMain.hidToDay.value   = '<%=apstrToDay%>';					//本日日付
	document.frmMain.hidZenjitu.value = '<%=apstrZenjituToday%>';			//前日日付
	document.frmMain.hidChangeoverTime.value = '<%=apstrChangeoverTime%>';	//日付切替時間

	//現在のサーバ日付とローカルサーバー日付差分を取得
	$('#IDhidServerNowTime').val('<%= apstrServerDate %>');
	asGetDeltaLocalServerTime();


$(function(){

	//スクロールテーブル縦幅セット
	asTableScrollSet();

	//flickableできるように
	if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
		//PC以外(iOS Android)
		var jUserAgent = navigator.userAgent;
		if (jUserAgent.indexOf('Android 2') > 0 || jUserAgent.indexOf('OS 4') > 0 || jUserAgent.indexOf('OS 5') > 0){
			//Android 2、iOS 4、iOS 5 であれば
			$('#divScrollShukkinList').flickable();
			$('#divScrollYoteiList').flickable();
		}
	}

});


//勤務者一覧テーブルの表示・非表示処理
function asSwitchShukkinListTableDisplay(){

	if ($('#divShukkinListTable').css('display')=='none'){
		//表示させる
		asSetShukkinListTableDisplay(true);
	}else{
		//非表示にする
		asSetShukkinListTableDisplay(false);
	}

	//スクロール再セット
	asTableScrollSet();
}

//勤務者一覧テーブルの表示・非表示処理
function asSetShukkinListTableDisplay(vFlg){

	if (vFlg == true){
		$('#divShukkinListTable').show();
		//画像はCLOSEの画像に
		$('#imgShukkinListTableSwitchClose').hide();
		$('#imgShukkinListTableSwitchOpen').show();
	}else{
		$('#divShukkinListTable').hide();
		//画像はOPENの画像に
		$('#imgShukkinListTableSwitchOpen').hide();
		$('#imgShukkinListTableSwitchClose').show();
	}
}


//-->
</script>
<%
End Sub
%>