<!-- Rev11.10.11 common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml() 
'*  版数		: 001
'*  機能概要	: 各画面共通のJavascriptを出力する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev11.10.11 新規作成 by 土井
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If agintDefault_ErrCd <> 0 Then Exit Sub
	
%>
<script type="text/javascript">
<!--

//検索実行()
function asKensakuClick(xCategoryNo, xKomokuNo) {
	//hidden項目の設定
	document.frmMeisai.hidDataCategory.value = xCategoryNo;
	document.frmMeisai.hidKomokuCategory.value = xKomokuNo;	
	//submit処理
	document.frmMeisai.submit();
}

// レイヤーを表示する
function afDisplayLayer(xLayerId) {
	cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

// 指定メッセージを表示する
function afDisplayMessage(xMsg) {
	$("#spanJyokenMessage").html(xMsg);
	$("#idJyokenMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

// ajaxWait画像の表示
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show();
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idJyokenMessageBlock").hide();
}


// ajaxWait画像の非表示
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	$("#idAjaxWaitBlockIFrame").hide();
}


//-------------------------------------------------------------
// Ajax:検索実行(明細表示)
//-------------------------------------------------------------
function afAjax_ExecuteSearch_Display() {
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAjaxResultBlock").load
		(  "../sff050/ajax_execute_search_display.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidMeisaiKubun    : $("#hidMeisaiKubun" ).val()
			, hidSearchTarget   : $("#hidSearchTarget").val()
			, hidOrderKubun     : $("#hidOrderKubun").val()
			, hidOrderTarget    : $("#hidOrderTarget").val()
			, hidWorkInitFlag   : $("#hidWorkInitFlag").val()
			<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
			, hidJyokenId       : '<%= apJyoken_JyokenId%>'
			, hidWorkDeleteFlag : '1'
			<%Call asCreateHtml_AjaxPost_AllJyoken()%>
			<%Else%>
			, hidJyokenId       : '0'
			, hidWorkDeleteFlag : '0'
			<%Call asCreateHtml_AjaxPost_Temp()%>
			<%End If%>
		   }
         , function(text, status) {afAjax_ExecuteSearch_Display_CallBack(text, status);}
        );
}
function afAjax_ExecuteSearch_Display_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	if (status == "success") {
		switch (parseInt(text)) {
			case -99:	// エラー
				afDisplayMessage("<%= MSG_ERR001%>");
				break;
			case -10:	// 検索データ無し
				afDisplayMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				if (parseInt(text) > <%= P_CON_MAX_MEISAI_COUNT%>) {
					<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
					// 表示可能明細数をオーバーした場合 ⇒ 条件の追加入力画面に遷移
					$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_JYOKEN%>" );
					$("#hidMeisaiCount").val(text);
					frmReload.submit();
					<%Else%>
					// 表示可能明細数をオーバーした場合 ⇒ メッセージ表示
					afAjaxWaitHide();
					var xCount = ""; // 数値の書式化
					while (text.length > 3) {
						xCount = ("," + text.slice(-3) + xCount);
						text = text.substr(0, (text.length-3));
					}
					xCount = text + xCount
					afDisplayMessage("検索結果が<%= FormatNumber(P_CON_MAX_MEISAI_COUNT, 0, 0, 0, -1)%>件を超える(件数：" + xCount + ")為、条件を絞り込んでください");
					<%End If%>
				} else {
					// 表示可能明細数の範囲内の場合 ⇒ 明細表示画面を再読み込み
					$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_MEISAI%>");
					$("#hidCurrentPage").val( "1" );
					$("#hidMeisaiCount").val(text);
					frmReload.submit();
				}
				break;
		}
	} else {
		// ajaxエラー
		afDisplayMessage("<%= MSG_ERR001%>");
	}
}

// -->
</script>
<%
End Sub
%>
