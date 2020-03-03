<!-- Rev 20.1.20 title_js.asp -->

<%
Sub asCreate_TitleJavascript()
'************************************************************************
'*  ファイル名　: asCreate_TitleJavascript
'*  機能概要　　: タイトル部JavaScript関数
'*  引数　　　	: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 20.1.20  No.19_035 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--
//--- 出力条件変更ボタンクリック処理
function asChangeKensakuDisplay(){
	if (document.getElementById("divKensaku").style.display == 'none'){
		//表示させる
		$("#divKensaku").show();
		//画像はCLOSEの画像に
		$('#imgSearchLayer').attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
		$('#imgSearchLayer').attr("alt","出力条件を非表示にします");
		$("*[name=hidKensakuDisp]").val(1);
	}else{
		//非表示にする
		$("#divKensaku").hide();
		//画像はOPENの画像に
        $("#imgSearchLayer").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
        $("#imgSearchLayer").attr("alt","出力条件を表示します");
		$("*[name=hidKensakuDisp]").val(0);
	}
}
//-->
</script>
<%
End Sub
%>