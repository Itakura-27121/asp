<!-- common_js.asp -->
<%
'************************************************************************
'*	ファイル名　: common_js.asp
'*  機能概要　　: 共通のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  　　　　    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>

<%
Sub asJavaScript_Common()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Common()
'*  機能概要　: 共通のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {

	//空白divの縦幅設定
	$('#divKensakuNull').height( $('#divKensaku').height()+5 );


	// Ajax開始時処理
	$("#divMeisai").ajaxStart( function(){

		if ($("#idMeisaiHtmlClearFlg").val()!=''){
			//明細クリア
			$("#divMeisai").html('');
		}
	});

	// Ajax終了処理
	$("#divMeisai").ajaxComplete( function(){
	
		if (document.frmShainAdd){
			if ($('#hidPhase').val() == '1'){
			//従業員追加の場合
				//明細画面再読込処理を行う
				asShainAddReLoad();
			}
		}
	});

})


//Ajax開始処理
function asExexute_AjaxStart(){

	//検索ﾎﾞﾀﾝ・更新ﾎﾞﾀﾝ・戻るﾎﾞﾀﾝ非表示
	$('#imgSearch').hide();
	$('#imgMailSend').hide();
	$('#imgUpdate').hide();
	$('#imgBackToPreURL').hide();
	
    //検索条件非表示
	$("#divKensaku").hide();
	asSetKensakuDisplay(false);
	
	// Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	//明細画面の実働点滅処理のリセット
	if ($("#divMeisai").html()!=''){
		if (typeof apExtFlg != "undefined"){
			if (apExtFlg){
				apExtFlg = false;
				asSetJitudouFromReset();
			}
		}
	}

}

//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	// Wait画像(ﾚｲﾔｰ)非表示
	$("#Ajax_divWait_Second").hide();
	
	//明細フラグはクリアしない
	$("#idMeisaiHtmlClearFlg").val('');

	if (status == "success") {
		// 通信成功
        if ($('#hidPageMove').val() != 0){
            //期間シフト入力からの遷移時
            if($('#hidInitFlg').val() == "0" && $('#hidMovePhase').val() == '3'){
                //遷移で初回検索実行時かつ、遷移前に『年月日⇔従業員』を行っている場合、同様の処理を行う
                if ($('#hidMoveHyojiJouken').val() == '1'){
	                $('#hidMoveHyojiJouken').val(2);
                }else{
	                $('#hidMoveHyojiJouken').val(1);
                }
                asSwitchDateToShain($('#hidMoveHyojiJouken').val(), $('#hidMoveSwitchShainCd').val(), $('#hidMoveSwitchDate').val());
                $('#hidInitFlg').val("1");
            }
        }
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
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span style="color: red; font-weight: bold;">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai_jouken").html(jHtml);
	$("#divMeisai_meisai").html('');
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	$("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
}

<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*	備考        : 
'*  更新履歴    : Rev 14.9.22 新規作成 by 内田
'************************************************************************
%>
function asDebugShowMap(vMap) {
<% If apblnConst_DebugMode Then %>
	try{
		var xKey;
		var xMsg = "{\n  ";
		var xFlg = true;
		for (xKey in vMap) {
			if (xFlg) {
				xMsg += xKey + " : " + vMap[xKey]
				xFlg = false;
			} else {
				xMsg += "\n, " + xKey + " : " + vMap[xKey]
			}
		}
		xMsg += "\n}"
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}

//-->
</script>
<%
End Sub
%>