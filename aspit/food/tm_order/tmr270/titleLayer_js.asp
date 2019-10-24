<!-- titleLayer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_TitleLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TitleLayer() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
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
		
			case "imgCmdTouroku": //登録ボタン
			    // 入力登録内容をチェック
				if (asCheckInput_L() == false) {break;};
				
				//登録処理
				if (confirm('登録します。よろしいですか？')==true){
				    asTitle_Ajax(0);
				}
				break;
			
			case "imgCmdDelete": //削除ボタン
			    // 入力登録内容をチェック
				if (asCheckInput_L() == false) {break;};
				
				//削除処理
				if (confirm('削除します。よろしいですか？')==true){
				    asTitle_Ajax(1);
				}
				break;
			
			case "imgCmdUpdate": //更新ボタン
			    // 入力登録内容をチェック
				if (asCheckInput_L() == false) {break;};
				
				//更新処理
				if (confirm('更新します。よろしいですか？')==true){
				    asTitle_Ajax(2);
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
        
	// コマンド部の横幅調整	
	csSetCommandWidth();
		
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckInput_L
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asCheckInput_L(){  
    
    //■タイトルコード
    <% '半角変換 %>
	cfConvertToHankaku_ById("idTitleCode");    
    <% '数値チェック %>
    if (!cfValidateIsCode_jQueryObj($("#idTitleCode"))) {
		return false;
	}
	<% '必須チェック %>
    if (!cfValidateIsBlank_jQueryObj($("#idTitleCode"), "タイトルコード")) {
		return false;
	}
	
    //■タイトル略称
    <% 'SQL文字変換 %>
    cfValidateSQL_jQueryObj($("#idTitleRyaku"));	
	<% '桁数チェック %>
	if (!cfValidateZenkakuLength_jQueryObj($("#idTitleRyaku"), 30)) {
		return false;
	}
    <% '必須チェック %>
    if (!cfValidateIsBlank_jQueryObj($("#idTitleRyaku"), "タイトル略称")) {
		return false;
	}
	
	//■タイトル１
	<% 'SQL文字変換 %>
    cfValidateSQL_jQueryObj($("#idTitle1"));
	<% '桁数チェック %>
	if (!cfValidateZenkakuLength_jQueryObj($("#idTitle1"), 60)) {
		return false;
	}

	//■タイトル２
	<% 'SQL文字変換 %>
    cfValidateSQL_jQueryObj($("#idTitle2"));
	<% '桁数チェック %>
	if (!cfValidateZenkakuLength_jQueryObj($("#idTitle2"), 60)) {
		return false;
	}
	
	return true
}


<%
'************************************************************************
'*	JS関数名    : asTitle_Ajax
'*	機能概要    : タイトル操作(ajax)
'*	引数        : vMode (0:登録 1:削除 2:更新)
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asTitle_Ajax(vMode) {
    
	// 明細Divを非表示
	$("#divTitleInput").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});		
		
	var xDataMap = {
		  strLogName    : "<%= apstrLogName %>"                             // ログ名	
		, intTitleCode  : $("#idTitleCode").val()                           // タイトルコード
		, strTitleRyaku : afAjaxSearch_EscapeSJIS($("#idTitleRyaku").val()) // タイトル略称
		, strTitle1     : afAjaxSearch_EscapeSJIS($("#idTitle1").val())     // タイトル１
        , strTitle2     : afAjaxSearch_EscapeSJIS($("#idTitle2").val())     // タイトル２
		, intMode       : vMode                                             // 処理ﾓｰﾄﾞ
	}
	asDebugShowMap(xDataMap)
	$("#divTitleList_L").load
		(  "../tmr270/title_ajax_vbs.asp"
		  , xDataMap
		  , function(text, status) {asTitle_Ajax_CallBack(text, status,vMode);}
		);
}
function asTitle_Ajax_CallBack(text, status,vMode) {
    var xMessage
    
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {	
		switch (text) {		
		case 'err':	// エラー
		    afShowMessage_L("<%= MSG_ERR001%>");
			break;
		case 'Insert_Err':  //重複エラー
		    xMessage= "<%= MSG_ERR042 %>".replace('{0}','タイトル')
		    xMessage= xMessage.replace('{1}',$("#idTitleCode").val())
		    afShowMessage_L(xMessage);
			break;
		case 'Update_Err':  //対象無しエラー
		    xMessage= "<%= MSG_ERR043 %>".replace('{0}','タイトル')
		    xMessage= xMessage.replace('{1}',$("#idTitleCode").val())
		    afShowMessage_L(xMessage);
			break;
		default:	// 正常終了
			// 明細Divを表示化
			switch(vMode){
			case <%= P_CON_TITLE_INSERT %>:			    
			    afShowMessage_L("登録が終了しました。");
			    break;
			case <%= P_CON_TITLE_DELETE %>:
			    afShowMessage_L("削除が終了しました。");
			    break;
			case <%= P_CON_TITLE_UPDATE %>:
			    afShowMessage_L("更新が終了しました。");
			    break;
			}
			
			//画面に検索結果が残っている場合、再検索をして最新の明細に変更
			// 検索時の条件で再検索
			$("#hidPageHoukou").val(0);
			asTitleSearch_Before();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage_L("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		    $("#divTitleList_L").html(text);
		    $("#divTitleList_L").show();
		<% End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>