<!-- title_js.asp -->
<%
'************************************************************************
'*	ファイル名　: title_js.asp
'*  機能概要　　: タイトル画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Title()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Command()
'*  機能概要　: タイトル部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//出力条件変更ﾎﾞﾀﾝｸﾘｯｸ処理
function asChangeKensakuDisplay(){

	if ($('#divKensaku').css('display') == 'none'){
		//表示させる
		asSetKensakuDisplay(true);
	}else{
		//非表示にする
		asSetKensakuDisplay(false);
	}
}

//検索部の表示･非表示ﾎﾞﾀﾝ
//vFlg【true:表示 false:非表示】
function asSetKensakuDisplay(vFlg){
	if (vFlg == true){
		$('#divKensaku').show();
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
		//空白divを非表示に
		$('#divKensakuNull').hide();
	}else{
		$('#divKensaku').hide();
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '検索条件を開く'
		//空白divを表示
		$('#divKensakuNull').show();
	}
}


//-->
</script>
<%
End Sub
%>