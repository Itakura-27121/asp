<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2012/11/1 Ver 001 版数を001とする by 井上
'************************************************************************
%>

<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

Sub asCreateJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
%>
<script Language="JavaScript">
<!--

/**
 *機能概要：コマンドボタン定義
 */
$(function() {

	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		//更新ボタン非表示
		$("#imgUpdate").toggle(false);
		//更新処理実行
		document.forms.frmMeisai.submit();
		return true;
	});
	
})
-->
</script>
<%
End Sub
%>