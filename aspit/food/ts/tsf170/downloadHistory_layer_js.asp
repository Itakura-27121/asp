<!-- downloadHistory_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_HistoryLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_HistoryLayer() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 関数定義の移動 by 吉村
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

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmConfig");
	
	<%'定期出力実行履歴のパターン選択時'%>
	$("#idPatternList").change(function(){
	    asChangePatternSelect_DownloadHistoryLayer();
	})      

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

// -->
</script>
<%
End Sub
%>
