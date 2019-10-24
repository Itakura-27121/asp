<!-- title_js.asp Rev 11.6.15 -->
<%
'************************************************************************
'*  ファイル名　  : title_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.6.17 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascript_title()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_title() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(title.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//出力条件指定ﾎﾞﾀﾝｸﾘｯｸ時処理
	$("#imgSearchLayer").click(function () {
	　	$("#idTenpoSelector").css("display","");
		$("#divKensaku").toggle()
		asSetSearchLayer();
	});
    
})

/***
 * 機能概要:: title部出力条件指定ボタン押下
 ***/
function asjChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asjSetKensakuDisplay(1);
		$("#idTenpoSelector").css("display","");
	}else{
		//非表示にする
		asjSetKensakuDisplay(0);
		$("#idTenpoSelector").css("display","");
	}
}

-->
</script>
<%
End Sub
%>
