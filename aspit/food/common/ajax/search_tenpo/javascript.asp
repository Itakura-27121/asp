<%
'************************************************************************
'*  ???W???[????	: javascript.asp.asp
'*  ?A??			: 001
'*  ?@?\?T?v		: 共通JavaScript
'*  ?o?l			:
'*  ?X?V???d		: 2011/03/17 Ver 001 ?V?K?i??E by ?e?O
'*          		: Rev 12.11.16 iOS6のPOSTキャッシュ防止 by 吉村
'************************************************************************
%>

<%
Sub asSearchTenpo_JavaScript(xKigyoCode, xSelectId, xDivIdReturnPage, xMeisaiPageName)
'************************************************************************
'*  関数名		: Function asSearchTenpo_JavaScript()
'*  版数		: 001
'*  機能概要	: 店舗検索画面のJavascriptを設定
'*  引数		: xKigyoCode       : 企業CD
'*				: xSelectId        : 選択対象セレクトボックスのID
'*				: xDivIdReturnPage : 戻る押下時の遷移先DivのID
'*				: xMeisaiPageName  : 明細ページ名 
'*				:  : 戻る押下時の遷移先DivのID
'*  備考		:
'*  更新履歴	: 2011/03/17 Ver 001 新規作成 by 鈴木
'*          	: Rev 12.11.16 iOS6のPOSTキャッシュ防止 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

//------------------------------------------
// 検索押下処理
//------------------------------------------
function cfSearchTenpo_BeginSearch(xHoukou, xStartNum) {
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#tblSearchTenpo_SearchBtn").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSearchTenpo.txtSearchTenpo_CodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSearchTenpo.txtSearchTenpo_CodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSearchTenpo.txtSearchTenpo_CodeFrom","document.frmSearchTenpo.txtSearchTenpo_CodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSearchTenpo.txtSearchTenpo_Name" %>
	
	// Wait画像表示
	$("#divSearchTenpo_Wait").show();
	// 明細Div以下をクリア
	$("#divSearchTenpo_MeisaiBlock").html("");
	// 検索ボタンを使用不可に
    $("#tblSearchTenpo_SearchBtn").css("opacity", "0.3");
    
	// 検索入力値を取得
	var xDispMaxCnt    = $("#selSearchTenpo_Kensu").val();
	var xCodeFrom      = $("#txtSearchTenpo_CodeFrom").val();
	var xCodeTo        = $("#txtSearchTenpo_CodeTo").val();
	var xName          = $("#txtSearchTenpo_Name").val();
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	$("#divSearchTenpo_MeisaiBlock").load
		(  "../../common/ajax/search_tenpo/<%= xMeisaiPageName%> table"
		
		 , {  KigyoCode     : <%= xKigyoCode%>
		    , DispMaxCnt    : xDispMaxCnt
		    , CodeFrom      : xCodeFrom
		    , CodeTo        : xCodeTo
		    , Name          : EscapeSJIS(xName)
		    , KensakuHoukou : xHoukou
		    , StartNum      : xStartNum
		    , nocache       : new Date().getTime()	<% 'iOS6のPOSTキャッシュ防止でタイムスタンプ追加 %>
           }
         , function(text, status) {cfSearchTenpo_CallBack(text, status);}
        );
    
}

//------------------------------------------
// 非同期通信終了時処理(loadのコールバック)
//------------------------------------------
function cfSearchTenpo_CallBack(text, status) {
	// Wait画像非表示
	$("#divSearchTenpo_Wait").hide();
	if (status == 'success') {
		// 通信成功
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
	// 検索ボタンを使用可能に
    $("#tblSearchTenpo_SearchBtn").css("opacity", "1");
}

//------------------------------------------
// 店舗選択時処理
//------------------------------------------
function cfSearchTenpo_Select(xCode) {
	$("#<%=xSelectId%>").val(xCode);
	if (document.getElementById("<%=xSelectId%>").onchange != null) {
		document.getElementById("<%=xSelectId%>").onchange();
	}
	cfSearchTenpo_Clear();
	cfSearchTenpo_Return();
}

// 元のページに戻る
function cfSearchTenpo_Return() {
	cfSlidePage("divSearchPage_Tenpo", "<%= xDivIdReturnPage%>", "right");
}
// ページをクリアする
function cfSearchTenpo_Clear() {
	$("#divSearchTenpo_MeisaiBlock").html("");
	$("#divSearchTenpo_Wait").hide();
	document.frmSearchTenpo.reset();
}

-->
</script>
<%
End Sub
%>