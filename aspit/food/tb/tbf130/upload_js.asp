<!-- upload_js.asp -->
<%
'************************************************************************
'*	ファイル名　: upload_js.asp
'*  機能概要　　: アップロード画面JavaScriptを表示
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Upload()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Upload()
'*  機能概要　: アップロード画面部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function(){

	$('#btnReset').click(function () {
	//リセット処理
		document.frmUpLoad.reset();
	});

	$('#btnUpload').click(function () {
	//送信処理
		if (afCheckFileName()==true){
			//ボタン非表示制御
			$('#imgFileDL').hide();
			$('#btnUpload').hide();
			$('#btnReset').hide();
			//送信
			document.frmUpLoad.submit();
		}
	});

});


//送信ﾌｧｲﾙﾁｪｯｸ
function afCheckFileName(){

	//ファイル名必須チェック
	if(!csFuncIsBlank(frmUpLoad.upLoadFile,"ファイル名")){return false;}

	//ファイル名チェック
	xFileName = $("#upLoadFile").val().substring($("#upLoadFile").val().lastIndexOf("\\")+1, $("#upLoadFile").val().length);
	if (xFileName != 'kintaiyotei.csv'){
		alert("ファイル名が<kintaiyotei.csv>ではありません！");
		return false;
	}

	return true;
}


<%
Call csFuncIsBlank()
%>

//-->
</script>
<%
End Sub
%>