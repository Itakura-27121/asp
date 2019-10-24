<!-- Rev12.11.6 layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_UploadLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_UploadLayer() 
'*  機能概要	: レイヤーのJavascriptを出力する(アップロード)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<script type="text/javascript">
<!--

// アップロードレイヤーを初期表示にクリア
function asDisplayClear_UploadLayer(){

	$("#idUploadLayerMeisai").load 
		("../sff230/ajax_reload_layer_upload.asp"
		, { }
		, function(text, status) { }
		);
}

// アップロードレイヤーにメッセージを表示する
function afDisplayMessage_UploadLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='auto'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center' id='idTdUploadMessage' style='padding-top:15px; padding-bottom:10px;'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "<tr height='30px'>";
	xHtml = xHtml + "	<td class='cell_right' style='padding:0px;'>";
	xHtml = xHtml + "		<img id='imgUploadClear' src='<%= G_CON_IMG_BTN_SUB_CLEAR%>' alt='クリア' class='img_button'";
	xHtml = xHtml + "		 onclick='asDisplayClear_UploadLayer()';>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idUploadLayerMeisai").html(xHtml);

	// Wait画像非表示
	afAjaxWaitHide();
}

// アップロードレイヤーに処理率テーブルを表示する
function asDisplayProgress_UploadLayer(){

	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>"
	xHtml = xHtml + "	<tr>"
	xHtml = xHtml + "		<td class='cell_center' width='*'>"
	xHtml = xHtml + "			<span class='forMessage'>処理終了までしばらくお待ち下さい</span>";
	xHtml = xHtml + "		</td>"
	xHtml = xHtml + "	</tr>"
	xHtml = xHtml + "	<tr>"
	xHtml = xHtml + "		<td class='cell_center' width='*'>"
	xHtml = xHtml + "			<table width='100%' height='100%'>"
	xHtml = xHtml + "				<tr>"
	xHtml = xHtml + "					<td id='idTdProgress1' class='cell_center progress_1' width='0%'></td>"
	xHtml = xHtml + "					<td id='idTdProgress2' class='progress_2' width='100%'>&nbsp;</td>"
	xHtml = xHtml + "				</tr>"
	xHtml = xHtml + "			</table>"
	xHtml = xHtml + "		</td>"
	xHtml = xHtml + "	</tr>"
	xHtml = xHtml + "</table>"
	$("#idUploadLayerMeisai").html(xHtml);
}

// アップロードレイヤーにエラーファイルを表示する
function afErrorFile_UploadLayer() {
	var xHtml = $("#idTdUploadMessage").html();
	xHtml = xHtml + "<br>"
	xHtml = xHtml + "<br>"
	xHtml = xHtml + "<span class='forLinkText' onclick='frmUploadDownload.submit();'>";
	xHtml = xHtml +		$("#idUploadExeErrFileName").val();
	xHtml = xHtml + "</span>";
	$("#idTdUploadMessage").html(xHtml);

	xHtml = $("#idUploadLayerMeisai").html();
	xHtml = xHtml + "<form name='frmUploadDownload' target='_self' method='POST' action='file_download.asp'>";
	xHtml = xHtml +		"<input type='hidden' name='hidFileName' value='" + $("#idUploadExeErrFileName").val() + "'>"
	xHtml = xHtml +		"<input type='hidden' name='hidFilePath' value='" + $("#idUploadExeFilePath").val() + "'>"
	xHtml = xHtml + "</form>";
	$("#idUploadLayerMeisai").html(xHtml);
}

// 登録済見積書が存在する場合、メッセージ＆リンク表示
function asDisplayTourokuMitumori_UploadLayer(vResult){

	var jMitumori = $('#idUploadExeMitumoriNum').val();
	var jKaikei   = $('#idUploadExeKaikeiTanni').val();

	if ( jMitumori!='' && jKaikei!='' ){
	//見積書番号・会計単位どちらも存在する場合に、メッセージ＆リンク表示
		var xHtml = $("#idTdUploadMessage").html();
		if (vResult=='200'){
			xHtml = xHtml + "<br>"
			xHtml = xHtml + "<br>"
			xHtml = xHtml + "<br>"
			xHtml = xHtml + "<span class='forMessage'>一部データは正常に更新されました。</span>"
		}
		xHtml = xHtml + "<br>"
		xHtml = xHtml + "<span class='forLinkText' onclick='asExeTourokuMitumori_UploadLayer();'>";
		xHtml = xHtml +		"更新が行われた見積書の一覧を表示"
		xHtml = xHtml + "</span>";
		$("#idTdUploadMessage").html(xHtml);
	}
}

// 登録済見積書が存在する場合のリンク押下処理
function asExeTourokuMitumori_UploadLayer(){

	var jMitumori = $('#idUploadExeMitumoriNum').val();
	var jKaikei   = $('#idUploadExeKaikeiTanni').val();

	if ( jMitumori!='' && jKaikei!='' ){
	//見積書番号・会計単位どちらも存在する場合に、処理実行
		//いったん検索条件をクリア
		$('#rdoMeisaiKubun_1').attr('checked', true);
		$('#rdoMeisaiKubun_1').click();
		$('#rdoOutputTanni_1').click();
		$('[name=imgClear_A]').click();
		//見積書番号・会計単位をセット
		$('#rdoMitumoriNumberKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>').click();
		$('#txtMitumoriNumberMulti').val(String(jMitumori).replace(',', '\r\n'));
		$('#selSearchTarget').val(jKaikei);
		//レイヤー閉じる
		$('#idUploadLayerClose').click();
		//検索実行させる
		$('[name=imgCmdSearch]').click();
	}
}

// アップロードボタン押下処理
function asClickUploadButton(){

	// 入力チェック
	if ( $("#idUploadFile").val()=='' ){
		alert(MSG_ERR001_1.replace("{0}","ファイル名"));
		return false;
	}
	if (asGetExtention($("#idUploadFile").val())!= 'csv'){
		alert('csv形式のファイルを指定してください。');
		return false;
	}

	// 送信ボタン使用不可(非表示)
	$("#imgUploadSend").hide();

	// ファイルをアップロード＆Exe実行
	document.frmUpload.submit();
}

// ファイル名から拡張子を取得する
function asGetExtention(fileName) {
	var jReturn = '';
	if (!fileName) {
		return jReturn;
	}
	var jFileTypes = fileName.split(".");
	var jLen = jFileTypes.length;
	if (jLen === 0) {
		return jReturn;
	}
	jReturn = jFileTypes[jLen - 1];
	return jReturn;
}


// アップロード処理率の読込処理
function afAjax_ReloadUploadLayer(vPhase) {
	
	if (vPhase==1){
		afAjaxWaitForUploadShow();
	}
	// Ajax処理
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadLayerForProgress").load
		(  "../sff230/ajax_reload_upload_exe.asp"
		 , {  hidSessionId    : document.frmUploadForProgress.hidSessionId.value
			, hidWorkDateTime : document.frmUploadForProgress.hidWorkDateTime.value
			, hidPhase        : vPhase
			}
         , function(text, status) {afAjax_ReloadUploadLayer_CallBack(text, status);}
        );
}
function afAjax_ReloadUploadLayer_CallBack(text, status) {
	// セッションチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	var jResult = String($("#idUploadExeShoriJokyou").val());

	// 結果に応じてメッセージ表示
	if (status == "success") {
		switch ( jResult ) {
			case '100':	// バッチ処理正常完了
				afDisplayMessage_UploadLayer("正常に更新されました。");
				// 登録済見積書が存在する場合、メッセージ＆リンク表示
				asDisplayTourokuMitumori_UploadLayer('100');
				afAjaxWaitForUploadHide();
				break;
			case '200':	// ファイルチェックエラー
				afDisplayMessage_UploadLayer("エラーが発生したためアップロードが完了していないデータが存在します。<br>詳細については以下ファイルを参照して下さい。");
				afErrorFile_UploadLayer();
				// 登録済見積書が存在する場合、メッセージ＆リンク表示
				asDisplayTourokuMitumori_UploadLayer('200');
				afAjaxWaitForUploadHide();
				break;
			case '998':	// 対象データ無し
				afDisplayMessage_UploadLayer("<%= P_CON_MSG_UPLOAD_DATA_NONE%>");
				afAjaxWaitForUploadHide();
				break;
			case '999':	// エラー
				afDisplayMessage_UploadLayer("<%= MSG_ERR001%>");
				afAjaxWaitForUploadHide();
				break;
			default:	// バッチ処理中
				if (0 <= parseInt(jResult) && parseInt(jResult) < 100){
					asSetUploadProgress(parseInt(jResult));
					setTimeout( function() {
						afAjax_ReloadUploadLayer(0);
					}, 2000);
				}else{
					afDisplayMessage_UploadLayer("<%= MSG_ERR001%>");
					afAjaxWaitForUploadHide();
				}
				break;
		}
	} else {
		afDisplayMessage_UploadLayer("<%= MSG_ERR001%>");
		afAjaxWaitForUploadHide();
	}
}

// アップロード処理率の更新
// vVal:処理率
function asSetUploadProgress(vVal){

	$("#idTdProgress1").html(vVal + "%");
	$("#idTdProgress1").width(vVal + "%");
	$("#idTdProgress2").width((100-vVal) + "%");
}

// アップロード時の背景表示
function afAjaxWaitForUploadShow() {
	$("#idAjaxWaitBlock_ForUpload").show();
	//$("#idAjaxWaitBlockIFrame_ForUpload").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame_ForUpload").css("display", "block");
	//閉じるボタン非表示
	$("#idUploadLayerClose").hide();
}
// アップロード時の背景非表示
function afAjaxWaitForUploadHide() {
	$("#idAjaxWaitBlock_ForUpload").hide();
	//$("#idAjaxWaitBlockIFrame_ForUpload").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame_ForUpload").css("display", "none");
	//閉じるボタン表示
	$("#idUploadLayerClose").show();
}


// -->
</script>
<%
End Sub
%>
