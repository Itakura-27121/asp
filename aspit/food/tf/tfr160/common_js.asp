<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: common_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>

<%
Sub asCommonJavaScript()
'************************************************************************
'*  関数名　　　: Sub asCommonJavaScript()
'*  機能概要　　: 共通部のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>
<script Language="JavaScript">
<!--

//画面非表示処理(Ajax開始処理)
function asDisplayProcessing(vHideMeisaiJouken,vHideMeisaimeisai,vHideCommand){
	//ボタン非表示
	if (vHideCommand){
		$("#imgSearch").hide();
		$("#imgPreview").hide();
		<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			$("#imgDownload").hide();
		<% End If %>
		$("#imgPdfBase").hide();
	}
	
    //検索条件非表示
	$("#divKensaku").hide();
	asjSetSearchLayer();

	$("#divMeisaiForPDF").html('');
	$("#divMeisaiForPDF").hide();
	$("#divMeisaiDownload").html('');
	$("#divMeisaiDownload").hide();
	if (vHideMeisaiJouken){
		$("#divMeisai_jouken").html('');
	}
	if (vHideMeisaimeisai){
		$("#divMeisai_meisai").html('');
	}
		
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });
}

//画面非表示処理(明細部)
function asDisplayMeisaihid(){
	//ボタン非表示
	$('#btnPrevData').css("visibility","hidden");
	$('#btnNextData').css("visibility","hidden");
	if ($('#btnPDFAll').size != 0){
		$('#btnPDFAll').css("visibility","hidden");
	}
	$('#btnPDFSELECT').css("visibility","hidden");
	//セレクト使用不可
	$('#selTenpo_meisai').attr('disabled','disabled');
}

//画面表示処理(明細部)
function asDisplayMeisaidisp(){
	//ボタン表示
	if ($('#btnPDFAll').size != 0){
		$('#btnPDFAll').css("visibility","visible");
	}
	$('#btnPDFSELECT').css("visibility","visible");
	//セレクト使用可
	$('#selTenpo_meisai').attr('disabled','');
}

//Ajax終了処理
function csjExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ボタン表示
	$("#imgSearch").show();
	$("#imgPreview").show();
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		$("#imgDownload").show();
	<% End If %>
	$("#imgPdfBase").show();
	$("#imgSearchLayer").show();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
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
function asjSetTimeOutHtml(){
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