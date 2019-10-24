<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: common_js.asp
'*  機能概要　　　: 共通JavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Common()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Common()
'*  機能概要　　: 共通のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


})

//●○●Ajax制御関数●○●

//Ajax初期処理
function asExecute_Start(){

	//コマンドボタン非表示
	$('.img_tff140').hide();

	//EXE実行DIVのHTML初期化
	$('#divShimeExe').html('');
	$('#divShimeExe').hide();

	//Wait画像表示
	$("#Ajax_divWait").show();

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
	$("#Ajax_divWait").hide();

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
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai_jouken").html(jHtml);
	$("#divMeisai_meisai").html('');
}



//-->
</script>
<%
End Sub
%>