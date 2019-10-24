<!-- default_js.asp Rev 11.6.2 -->

<%
Sub asCreateJavascript()
'************************************************************************
'*  関数名　　	: Sub asCreateJavascript() 
'*  機能概要　	: ｺﾏﾝﾄﾞ部用JavaScript関数
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.6.2 新規作成　by takaki
'*  		    : Rev 15.2.17 売上入力改修 日報コメント入力機能追加 by 田中
'*  		    :             (バグ修正)検索押下時、検索条件開く/閉じる制御不具合
'*  		    :             を修正。
'************************************************************************
%>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//body onload
$(function(){
<%	if apstrViewFlg = 1 then
%>		$("#imgKensaku").toggle(false);
<%	else
%>		$("#imgKensaku").toggle(true);
<%	end if
%>
	if (<%= apintErrCd %> == 0){ 
		var xTenpoKbn = frmKensaku.hidTenpoKbn.value
		var xJyoken = $("input:radio[name='rdoJyoken']:checked").val();

		if (xTenpoKbn == 1){
			if (xJyoken == 3){
				document.getElementById('idTenpo').style.display = "";
			}else{
				afGetYoubi();
				document.getElementById('idTenpo').style.display = "none";
			}
		}
		if (<%= apintKensakuOn%> == 1){
	        document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
	        document.getElementById("imgSearchLayer").alt = '出力条件を表示します';
	        $("*[name=hidKensakuDisp]").val(0);
		}
		if (<%= apintHidstr%> == 1){
	        document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
	        document.getElementById("imgSearchLayer").alt = '出力条件を表示します';
	        $("*[name=hidKensakuDisp]").val(0);
		}
	}else{
		$("#imgKensaku").toggle(false);
	}
})

//-->
</script>
<%
End Sub
%>