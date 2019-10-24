<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'************************************************************************
%>

<%
Sub asTitleJavaScript()
'************************************************************************
'*  関数名　　　  : Sub asKensakuJavaScript()
'*  機能概要　　  : 検索画面のJavaScript作成
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　　: Rev 12.1.5 新規作成 by 西野
'************************************************************************

%>
<script Language="JavaScript">
<!--

//=======================================================================
//  機能概要　　  : 出力条件変更ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeKensakuDisplay(){
	if (document.getElementById('divKensakuList').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	}else{
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

//=======================================================================
//  機能概要　　  : 検索部の表示･非表示切替
//=======================================================================
function asSetKensakuDisplay(vFlg){
	if (vFlg == 0){
		document.getElementById('divKensakuList').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
		$("#idTenpoSelector").css("display","none");
		$("#idBushoSelector").css("display","none");
		//空白divを表示
		//$('#divKensakuNull').show();
		
	}else{
		document.getElementById('divKensakuList').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
		$("#idTenpoSelector").css("display","block");
		$("#idBushoSelector").css("display","block");
		//空白divを非表示に
		//$('#divKensakuNull').hide();
	}
}

//-->
</script>
<%
End Sub
%>