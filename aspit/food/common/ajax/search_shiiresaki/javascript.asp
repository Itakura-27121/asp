<!--javascript.asp-->
<%
'************************************************************************
'*  ???W???[????	: javascript.asp.asp
'*  ?A??			: 001
'*  ?@?\?T?v		: 共通JavaScript
'*  ?o?l			:
'*  ?X?V???d		: 2011/03/17 Ver 001 ?V?K?i??E by ?e?O
'*  更新履歴　　　　: Rev 11.10.28 ｻﾞｰ対応(GSF042)を追加 by 神田
'*          　　　　: Rev 12.11.16 iOS6のPOSTキャッシュ防止 by 吉村
'************************************************************************
%>

<%
Sub asSearchShiiresaki_JavaScript(xKigyoCode, xTenpoCodeId, xSelectId, xDivIdReturnPage, xMeisaiPageName)
'************************************************************************
'*  関数名		: Function asSearchShiiresaki_JavaScript()
'*  版数		: 001
'*  機能概要	: 店舗検索画面のJavascriptを設定
'*  引数		: xKigyoCode       : 企業CD
'*				: xTenpoCodeId     : 店舗CDをvalueに持つ部品のID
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
function cfSearchShiiresaki_BeginSearch(xHoukou, xStartNum) {
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#tblSearchShiiresaki_SearchBtn").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSearchShiiresaki.txtSearchShiiresaki_CodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSearchShiiresaki.txtSearchShiiresaki_CodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSearchShiiresaki.txtSearchShiiresaki_CodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSearchShiiresaki.txtSearchShiiresaki_CodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSearchShiiresaki.txtSearchShiiresaki_CodeFrom","document.frmSearchShiiresaki.txtSearchShiiresaki_CodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSearchShiiresaki.txtSearchShiiresaki_Name" %>
	
	// Wait画像表示
	$("#divSearchShiiresaki_Wait").show();
	// 明細Div以下をクリア
	$("#divSearchShiiresaki_MeisaiBlock").html("");
	// 検索ボタンを使用不可に
    $("#tblSearchShiiresaki_SearchBtn").css("opacity", "0.3");
    
	// 検索入力値を取得
	var xDispMaxCnt    = $("#selSearchShiiresaki_Kensu").val();
	var xCodeFrom      = $("#txtSearchShiiresaki_CodeFrom").val();
	var xCodeTo        = $("#txtSearchShiiresaki_CodeTo").val();
	var xName          = $("#txtSearchShiiresaki_Name").val();
	var xKigyoCd       = <%= xKigyoCode%>;
	// 店舗CD取得
	var xTenpoCode     = $("#<%= xTenpoCodeId%>").val();
	var xAllTenpoCode
	
	//企業CDのSelectBoxがあるかどうかチェック
	if ($("#idSelKigyo").length){
		//存在する場合は、選択した企業CDを渡す
		xKigyoCd = $("#idSelKigyo").val();
	}
	
	//SelectBoxにある全ての店舗CDを取得
	var jIdx
	var jObject = document.getElementById("<%= xTenpoCodeId%>")
	for (jIdx=0; jIdx < jObject.length; jIdx++){
		if (jIdx == 0){
			xAllTenpoCode = jObject[jIdx].value;
		}else{
			xAllTenpoCode = xAllTenpoCode + ',' + jObject[jIdx].value;
		}
	}
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	$("#divSearchShiiresaki_MeisaiBlock").load
		(  "../../common/ajax/search_shiiresaki/<%= xMeisaiPageName%> table"
		
		 , {  KigyoCode     : xKigyoCd
		    , TenpoCode     : xTenpoCode
		    , DispMaxCnt    : xDispMaxCnt
		    , CodeFrom      : xCodeFrom
		    , CodeTo        : xCodeTo
		    , Name          : EscapeSJIS(xName)
		    , KensakuHoukou : xHoukou
		    , StartNum      : xStartNum
		    , AllTenpoCode  : xAllTenpoCode
		    , nocache       : new Date().getTime()	<% 'iOS6のPOSTキャッシュ防止でタイムスタンプ追加 %>
           }
         , function(text, status) {cfSearchShiiresaki_CallBack(text, status);}
        );
    
}

//------------------------------------------
// 非同期通信終了時処理(loadのコールバック)
//------------------------------------------
function cfSearchShiiresaki_CallBack(text, status) {
	// Wait画像非表示
	$("#divSearchShiiresaki_Wait").hide();
	if (status == 'success') {
		// 通信成功
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
	// 検索ボタンを使用可能に
    $("#tblSearchShiiresaki_SearchBtn").css("opacity", "1");
}

//------------------------------------------
// 店舗選択時処理
//------------------------------------------
function cfSearchShiiresaki_Select(xCode) {
	$("#<%=xSelectId%>").val(xCode);
	if (document.getElementById("<%=xSelectId%>").onchange != null) {
		document.getElementById("<%=xSelectId%>").onchange();
	}
	cfSearchShiiresaki_Clear();
	cfSearchShiiresaki_Return();
}

// 元のページに戻る
function cfSearchShiiresaki_Return() {
	cfSlidePage("divSearchPage_Shiiresaki", "<%= xDivIdReturnPage%>", "right");
}
// ページをクリアする
function cfSearchShiiresaki_Clear() {
	$("#divSearchShiiresaki_MeisaiBlock").html("");
	$("#divSearchShiiresaki_Wait").hide();
	document.frmSearchShiiresaki.reset();
}

-->
</script>
<%
End Sub
%>