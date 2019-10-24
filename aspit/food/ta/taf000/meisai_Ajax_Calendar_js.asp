<!-- meisai_Ajax_Calendar_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub asMeisaiCalendarJavascript_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asMeisaiCalendarJavascript_ForAndroidSmartPhone() 
'*  機能概要	: ｶﾚﾝﾀﾞｰ明細画面のJavascriptを生成する(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 14.6.26   新規作成 by tamura
'************************************************************************
	
%>
<script type="text/javascript">
<!--

$(function(){
	<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>
		<%'iframe の高さ調整 Androidのみ%>
		window.parent.document.getElementById("idDivWrapper").style.height= $("#idPortalIframeHeight").val();
	<%end if%>
})

// -->
</script>
<%
End Sub
%>