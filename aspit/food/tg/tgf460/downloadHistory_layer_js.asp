<!-- downloadHistory_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_HistoryLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_HistoryLayer() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmConfig");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	
	<%'定期出力実行履歴のパターン選択時'%>
	$("#idPatternList").change(function(){
	    asChangePatternSelect();
	})      

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

function asChangePatternSelect() {

 	var xDataMap = {
		  intPatternCd      : $("#idPatternList").val()
	} 
	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayerMeisai").load
		(  "../tgf460/downloadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);	  
}

function asDownloadFile(vPatternCd, vDate) {
	frmDownload.hidPatternCd.value = vPatternCd;
	frmDownload.hidDate.value = vDate;
	frmDownload.submit();
	
}
// -->
</script>
<%
End Sub
%>
