<!-- confirm_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Confirm()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Confirm() 
'*  機能概要    : 食材承認画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'************************************************************************
Dim xIdx
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdBackToPreUrl":	// 『戻る』（コマンド）
				<%'一番上にScrollさせる %>
				$(window).scrollTop(0);
				
				<%'元の画面に戻る %>
				$("#hidShoriMode").val($("#hidBeforeShoriMode").val());
				$("#hidIsReturn").val(1);
				if($("#hidDefaultDataMode").val() != 0){
				    //食材承認一覧から遷移時にデータモードが切り替わることがあるので
				    //戻るときは初期表示時の値に戻す
				    $("#hidDataMode").val($("#hidDefaultDataMode").val());
				}
				frmMeisai.submit();
				break;
			case "imgCmdApprove":	// 『承認』（コマンド）
			case "imgCmdReject":	// 『却下』（コマンド）
			case "imgCmdUpdate":	// 『更新』（コマンド）
			case "imgCmdDelete":	// 『削除』（コマンド）
				switch (xName) {
					case "imgCmdApprove":	// 『承認』（コマンド）
						frmMeisai.submit();
						break;
					case "imgCmdReject":	// 『却下』（コマンド）
						cfValidateSQL_ById("txtRejectReason");
						if (!cfValidateZenkakuLength_ById("txtRejectReason", 300)) {
							break;
						}
						frmMeisai.submit();
						break;
					case "imgCmdUpdate":	// 『更新』（コマンド）
						frmMeisai.submit();
						break;
					case "imgCmdDelete":	// 『削除』（コマンド）
						frmMeisai.submit();
						break;
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	<%'リンク押下時の処理 %>
	$("#idLinkGyotaiTenpoList").click(asOpenGyotaiTenpoListWindow);
	
	<%'アンロード時の処理 %>
	$(window).unload(asOnUnload);
	
	<%'リセット %>
	asInitialize_confirm();
	
	<%' コマンドボタンの表示制御 %>
	$("img[name=imgCmdBackToPreUrl]").show();
	<% If apblnShowCommandButton Then %>
	$("img[name=<% = apstrCommandName %>]").show();
	<% End If %>
	
	<%' コマンド部の横幅調整 %>
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<% If apstrCommandName = "imgCmdReject" And apintRejectReasonCnt <> 0 Then %>
<%
'************************************************************************
'*  JS関数名    : asOnChangeRejectReason()
'*  機能概要    : 却下理由セレクトの変更時処理
'*  引数        : vValue : 選択された却下理由CD
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************

%>
var aparrRejectReasonTbl = new Array();
<% For xIdx = 0 To UBound(aparrRejectReasonTbl, 2) %>
aparrRejectReasonTbl["<% = aparrRejectReasonTbl(0, xIdx) %>"] = "<% = Replace(Replace(aparrRejectReasonTbl(2, xIdx), vbCr, "\r"), vbLf, "\n") %>";
<% Next %>
function asOnChangeRejectReason(vValue) {
	if (vValue == "") {
		return;
	}
	$("#txtRejectReason").val(aparrRejectReasonTbl[vValue]);
}
<% 
End If %>

<%
'************************************************************************
'*  JS関数名    : asInitialize_confirm()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asInitialize_confirm() {
	//alert("hidEnableTanka_2="+$("#hidEnableTanka_2").val());
	//alert("hidEnableTanka_3="+$("#hidEnableTanka_3").val());
}


// -->
</script>
<%
End Sub
%>
