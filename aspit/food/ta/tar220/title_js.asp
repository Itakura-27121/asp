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
    $(function () {
        //------------------------------------------------
        // 出力条件指定(出力条件変更)押下時処理
        //------------------------------------------------
        $("#idSearchLayer").click(function () {
            $("#divKensaku").toggle()
			if ($("#divKensaku").is(':visible')){
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
			    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
				$("#idTenpoSelector").css("display","");
				$("#idKigyoSelector").css("display","");
			}else{
			    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
			    $("#idSearchLayer").attr("alt","出力条件を表示します");
			}
        });
    })

</script>
<%
End Sub
%>
