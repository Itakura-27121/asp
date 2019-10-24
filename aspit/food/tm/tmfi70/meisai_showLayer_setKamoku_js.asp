<!-- Rev 11.6.20 meisai_showLayer_setKamoku_js.asp -->

<%
'************************************************************************
'*  モジュール名	: meisai_showLayer_setKamoku_js.asp
'*  機能概要		: 科目セット処理
'*  備考			: 
'*  更新履歴		: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asIncludeKamokuNameSet_Insert()
'************************************************************************
'*  関数名		: Sub asIncludeKamokuNameSet_Insert()
'*  機能概要	: 大分類変更時、科目をセット
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	$("#idDaiBunruiSelector").change(function(){
		var xStr = $("#idDaiBunruiSelector").val();
		var xDaibunruiCd = parseInt(xStr.substring(8), 10);
		var xKigyoCd = xStr.substring(0,8);
		
		asjLayerKamokuSet(xKigyoCd, xDaibunruiCd);
	});
    
})
//-->
</script>
<%
End Sub
%>

<%
Sub asIncludeKamokuNameSet_Update(vKigyoCd, vDaibunruiCd)
'************************************************************************
'*  関数名		: Sub asIncludeKamokuNameSet_Update()
'*  機能概要	: 科目名称セット
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	var xDaibunruiCd = <%=vDaibunruiCd%>;
	var xKigyoCd = <%=vKigyoCd%>;
		
	asjLayerKamokuSet(xKigyoCd, xDaibunruiCd);
    
})
//-->
</script>
<%
End Sub
%>

<%
Sub asIncludeKamokuHeader()
'************************************************************************
'*  関数名		: Sub asIncludeKamokuHeader()
'*  機能概要	: 部門セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*	JS関数名    : asjLayerKamokuSet
'*	機能概要    : 大分類変更時、科目をセット(ajax)
'*	引数        : vDaibunruiCd(大分類コード)
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjLayerKamokuSet(vKigyoCd, vDaibunruiCd) {
	// Ajax実行
	$("#idDaibunruiLayerMeisai").load
		(  "../tmfi70/meisai_ajax_showLayer_setKamoku.asp"
		 , {  strLogName        : "<% = apstrLogName %>"
		    , hidSelKigyo       : vKigyoCd
		    , hidSelDaibunrui   : vDaibunruiCd
		   }
         , function(text, status) {asjLayerKamoku_CallBack(text, status);}
        );
}

<%
'************************************************************************
'*	JS関数名    : asjLayerKamoku_CallBack
'*	機能概要    : コールバック(レイヤー)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
function asjLayerKamoku_CallBack(text, status) {
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				$("#idDaibunruiLayerMeisai").show();
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asjSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


//-->
</script>
<%
End Sub
%>
