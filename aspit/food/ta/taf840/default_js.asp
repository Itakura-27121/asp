<!-- Rev 11.7.13 default_js.asp -->

<%
Sub asCreateJavascript()
'************************************************************************
'*  関数名　　	: Sub asCreateJavascript() 
'*  機能概要　	: ｺﾏﾝﾄﾞ部用JavaScript関数
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'************************************************************************
%>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//body onload
//$(function(){
  $(document).ready(function(){
  	// コマンドボタン表示制御
<%	if apstrViewFlg = 1 then
%>		$("#imgKensaku").toggle(false);
		$("#imgUpdate").toggle(false);
<%	else
%>		if (<%= apintErrCd %> <= 30){ 
			$("#imgKensaku").toggle(true);
<%			if apintShoriMode = "1" and apintErrCd = 0 then	
%>				$("#imgUpdate").toggle(true);
<%			else
%>				$("#imgUpdate").toggle(false);
<%			end if	
%>		
			afGetYoubi();
		}else{
			$("#imgKensaku").toggle(false);
		}
<%	end if
%>		
	
  });
  
//-->
</script>
<%
End Sub
%>