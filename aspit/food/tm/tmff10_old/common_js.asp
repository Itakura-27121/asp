<!-- common_js.asp -->
<%
'************************************************************************
'*	ファイル名　: common_js.asp
'*  機能概要　　: 共通のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Common()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Common()
'*  機能概要　: 共通のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {

/**********************
 ** 各ボタン押下処理 **
 **********************/

	//再検索ボタン押下
	$("#imgSearchAgain").click(function(){
		document.frmMain.hidPhase.value = '';			//フェーズをリセット
		document.frmMain.hidSearchDisplayFlg.value = '';//検索レイヤー表示	
		document.frmMain.hidPatternCode.value = '';		//パターンコードをリセット
		//submit
		document.frmMain.submit();
	});

	//新規登録ボタン押下
	$("#imgNew").click(function(){
		document.frmMain.hidPhase.value = <%= P_CON_PHASE_NEW %>;	//フェーズをセット
		document.frmMain.hidSearchDisplayFlg.value = '1';			//検索レイヤー非表示
		document.frmMain.hidPatternCode.value = '';					//パターンコードをリセット
		//submit
		document.frmMain.submit();
	});


	//複写登録ボタン押下
	$("#imgCopy").click(function(){
		document.frmMain.hidPhase.value = <%= P_CON_PHASE_COPY %>;	//フェーズをセット
		document.frmMain.hidSearchDisplayFlg.value = '1';			//検索レイヤー非表示
		//明細情報をセット
		asSetMeisaiDataToHidden();
		//submit
		document.frmMain.submit();
	});

	//更新ボタン押下
	$("#imgUpdate").click(function(){
		//入力チェック
		if (asCheckMeisai()==false){return false;}
		if (document.frmMain.hidPhase.value == '<%= P_CON_PHASE_SELECT %>'){
			//更新処理
			document.frmMain.hidPhase.value = <%= P_CON_PHASE_UPDATE %>;	//フェーズをセット
			//確認メッセージ
			if (confirm(MSG_COMF003)==false) {return false;}
		}else{
			//登録処理
			document.frmMain.hidPhase.value = <%= P_CON_PHASE_INSERT %>;	//フェーズをセット
			//確認メッセージ
			if (confirm(MSG_COMF002)==false) {return false;}
		}
		document.frmMain.hidSearchDisplayFlg.value = '1';			//検索レイヤー非表示
		//明細情報をセット
		asSetMeisaiDataToHidden();
		//submit
		document.frmMain.submit();
	});

	//削除ボタン押下
	$("#imgDelete").click(function(){
		//確認メッセージ
		if (confirm(MSG_COMF004)==false) {return false;}
		document.frmMain.hidPhase.value = <%= P_CON_PHASE_DELETE %>;	//フェーズをセット
		document.frmMain.hidSearchDisplayFlg.value = '1';				//検索レイヤー非表示
		//明細情報をセット
		asSetMeisaiDataToHidden();
		//submit
		document.frmMain.submit();
	});



/**********************
 ****** 初期処理 ******
 **********************/

	//パターン検索部レイヤ表示
	if (document.frmMain.hidSearchDisplayFlg.value!='1'){
		setTimeout( function() {
			//レイヤー表示
			cfOpenPopup('divSearchArea');
			if (document.frmMain.hidSearchExecuteFlg.value=='1'){
				//検索実行処理を行う
				asSearchBegin(document.frmMain.hidSearchHoukou.value, document.frmMain.hidSearchRecNm.value);
				document.frmMain.hidSearchExecuteFlg.value = '1';
			}
		}, 300);
	}


/**********************
 *** ボタン表示制御 ***
 **********************/
	$("#imgNew").toggle(<%= cfBoolToJs(apblnBtnNew) %>);
	$("#imgSearchAgain").toggle(<%= cfBoolToJs(apblnBtnSearchAgain) %>);
	$("#imgCopy").toggle(<%= cfBoolToJs(apblnBtnCopy) %>);
	$("#imgDelete").toggle(<%= cfBoolToJs(apblnBtnDelete) %>);
	$("#imgUpdate").toggle(<%= cfBoolToJs(apblnBtnUpdate) %>);

})

//-->
</script>
<%
End Sub
%>