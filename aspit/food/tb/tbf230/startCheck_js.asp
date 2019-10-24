<!-- startCheck_js.asp -->
<%
'************************************************************************
'*	ファイル名　: startCheck_js.asp
'*  機能概要　　: 起動時チェックのJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_StartCheck()
'************************************************************************
'*  関数名　　: Sub asJavaScript_StartCheck()
'*  機能概要　: 起動時チェックのJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
	Call csSetCookie()
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

	//Cookie設定
	csSetCookie('CookieTimeRecorderId', '<%= apstrCookieId %>');

})

//-->
</script>
<%
End Sub
%>