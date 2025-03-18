<!-- common_js.asp -->

<%
'************************************************************************
'*  ファイル名	: common_js.asp
'*  機能概要	: 共通JavaScript関数
'*  備考		:
'*  更新履歴　　: Rev 12.10.22 新規作成 by tamura
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

Sub asCreateCommonJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateCommonJavascript() 
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値	  : 無し
'*  備考	  :
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%'	Call csFuncChkDate %>     　//日付の妥当チェック
<%'	Call csFuncDatecompare %>   //日付の比較

/*
	画面ロード時
*/
$(function () {
    //------------------------------------------------
    // 発注予測実行押下時処理
    //------------------------------------------------
    $("#imgMathYosoku").click(function () {
		asSetDispCnt($("#selKensu").val());
		// Wait画像表示
		$("#divUpdate").hide();	
		$("#divUpdate").html('')
		$("#Ajax_divWait").show();
		afMathPC(<%= P_CON_PHASE_MATH_YOSOKU %>)
		
    });
    //------------------------------------------------
    // 予測結果表示押下時処理
    //------------------------------------------------
    $("#imgMathResult").click(function () {
		asSetDispCnt($("#selKensu").val());
		// Wait画像表示
		$("#divUpdate").hide();	
		$("#divUpdate").html('')
		$("#divBatch").html('');
		afMathPC(<%= P_CON_PHASE_MATH_RESULT %>)
    });
    //------------------------------------------------
    // 更新ボタン押下時処理
    //------------------------------------------------
	$("#imgUpdate").click(function(){
		asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(0);		// 更新ボタン
		$("#btnSearchCopyDestPrev").hide();
		$("#btnSearchCopyDestNext").hide();
		$("#selPage").prop("disabled", true);
		
		//チェック処理
		if(afChkKoushin() == false){			
			asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
			asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
			asjSetImgUpdateDisplay(1);		// 更新ボタン
			$("#btnSearchCopyDestPrev").show();
			$("#btnSearchCopyDestNext").show();
			$("#selPage").prop("disabled", false);
			return false;
		}
		if(confirm(MSG_COMF003)){
			$("#divUpdate").hide();	
			$("#divUpdate").html('')
			//一つのhiddenにまとめ処理
			afMeisaiTogether();
			//更新処理
			afMeisaiProcess(<%= P_CON_PHASE_MATH_UPDATE %>);
		}else{
			asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
			asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
			asjSetImgUpdateDisplay(1);		// 更新ボタン
			$("#btnSearchCopyDestPrev").show();
			$("#btnSearchCopyDestNext").show();
			$("#selPage").prop("disabled", false);
		}
	});
	
    $("#imgBackToMenu").click(function () {
    	if($("#hidUpdateMsgFlg")=='undefined'){
			if(confirm("<%=Replace(MSG_COMF001, "{0}", P_CON_TITLE)%>")){
				frmMenu.submit();
			}
		}else{
			if($("#hidUpdateMsgFlg").val()==1){
				if(confirm("更新されていないデータは破棄されます。<%=P_CON_TITLE%>を続けますか？") == false) {
					frmMenu.submit();
				}
			}else{
				if(confirm("<%=Replace(MSG_COMF001, "{0}", P_CON_TITLE)%>")){
					frmMenu.submit();
				}
			}
		}
	});
})

/*
	Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
*/
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage"><%=MSG_ERR057%></span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}
/*
	処理中表示
*/
function asjDisplayProcessing(jHideCommand,jHideMeisai){
	//ボタン非表示
	if (jHideCommand){
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
		asjSetImgMathYosokuDisplay(0);  // 発注予測実行ボタン
		asjSetImgMathResultDisplay(0);	// 予測結果表示ボタン
		asjSetImgUpdateDisplay(0);		// 更新ボタン
	}
	
    //検索条件非表示
    $("#divKensaku").hide();

	//明細画面ひ表示
	$("#divMeisai").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(発注予測実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgMathYosokuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgMathYosoku").hide();
	}else{
		$("#imgMathYosoku").show();
	}
}
// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(予測結果表示)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgMathResultDisplay(jFlg){
	if (jFlg == 0){
		$("#imgMathResult").hide();
	}else{
		$("#imgMathResult").show();
	}
}
// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(更新)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgUpdateDisplay(jFlg){
	if (jFlg == 0){
		$("#imgUpdate").hide();
	}else{
		$("#imgUpdate").show();
	}
}
// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asCallBack_CommentSet(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
		return;
	}
	
	if (status == "success") {
		// 通信成功
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}

-->
</script>
<%
End Sub
%>