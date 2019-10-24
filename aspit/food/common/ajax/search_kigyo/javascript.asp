<!-- javascript.asp -->
<%
'************************************************************************
'*  ファイル名　　: javascript.asp
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.14 新規作成 by 神田
'*          　　　: Rev 12.11.16 iOS6のPOSTキャッシュ防止 by 吉村
'************************************************************************
%>

<%
Sub asSearchKigyo_JavaScript(xShiireCode, xSelectId, xDivIdReturnPage, xMeisaiPageName)
'************************************************************************
'*  関数名　　: Sub asSearchKigyo_JavaScript()
'*  機能概要　: 企業検索画面のJavascriptを設定
'*  引数　　　: xShiireCode      : 仕入先CD
'*  　　　　　: xSelectId        : 選択対象セレクトボックスのID
'*  　　　　　: xDivIdReturnPage : 戻る押下時の遷移先DivのID
'*  　　　　　: xMeisaiPageName  : 明細ページ名
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.14 新規作成 by 神田
'*          　: Rev 12.11.16 iOS6のPOSTキャッシュ防止 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

//------------------------------------------
// 検索押下処理
//------------------------------------------
function cfSearchKigyo_BeginSearch(xHoukou, xStartNum) {
	
	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#tblSearchKigyo_SearchBtn").css("opacity") != "1") {
		return;
	}
	
	// 全角から半角へ変更(From)
	<% csToHankaku  "document.frmSearchKigyo.txtSearchKigyo_CodeFrom" %>
	// 数値チェック(From)
	<% csIsCode     "document.frmSearchKigyo.txtSearchKigyo_CodeFrom" %>
	// 全角から半角へ変更(To)
	<% csToHankaku  "document.frmSearchKigyo.txtSearchKigyo_CodeTo" %>
	// 数値チェック(To)
	<% csIsCode     "document.frmSearchKigyo.txtSearchKigyo_CodeTo" %>
	// 大小比較チェック
	<% csNumcompare "document.frmSearchKigyo.txtSearchKigyo_CodeFrom","document.frmSearchKigyo.txtSearchKigyo_CodeTo" %>
	// 名称検索SQLチェック
	<% csChkSQL     "document.frmSearchKigyo.txtSearchKigyo_Name" %>
	
	// Wait画像表示
	$("#divSearchKigyo_Wait").show();
	// 明細Div以下をクリア
	$("#divSearchKigyo_MeisaiBlock").html("");
	// 検索ボタンを使用不可に
    $("#tblSearchKigyo_SearchBtn").css("opacity", "0.3");
    
	// 検索入力値を取得
	var xDispMaxCnt    = $("#selSearchKigyo_Kensu").val();
	var xCodeFrom      = $("#txtSearchKigyo_CodeFrom").val();
	var xCodeTo        = $("#txtSearchKigyo_CodeTo").val();
	var xName          = $("#txtSearchKigyo_Name").val();
	var xShiireCd      = <%= xShiireCode%>;
	
	// ajax設定
	$.ajaxSetup({timeout:10000, type:"GET"});
	// 明細ページ読込み開始
	$("#divSearchKigyo_MeisaiBlock").load
		(  "../../common/ajax/search_kigyo/<%= xMeisaiPageName%> table"
		
		 , {  ShiireCode    : xShiireCd
		    , DispMaxCnt    : xDispMaxCnt
		    , CodeFrom      : xCodeFrom
		    , CodeTo        : xCodeTo
		    , Name          : EscapeSJIS(xName)
		    , KensakuHoukou : xHoukou
		    , StartNum      : xStartNum
		    , nocache       : new Date().getTime()	<% 'iOS6のPOSTキャッシュ防止でタイムスタンプ追加 %>
           }
         , function(text, status) {cfSearchKigyo_CallBack(text, status);}
        );
    
}

//------------------------------------------
// 非同期通信終了時処理(loadのコールバック)
//------------------------------------------
function cfSearchKigyo_CallBack(text, status) {
	// Wait画像非表示
	$("#divSearchKigyo_Wait").hide();
	if (status == 'success') {
		// 通信成功
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
	// 検索ボタンを使用可能に
    $("#tblSearchKigyo_SearchBtn").css("opacity", "1");
}

//------------------------------------------
// 店舗選択時処理
//------------------------------------------
function cfSearchKigyo_Select(xCode) {
	$("#<%=xSelectId%>").val(xCode);
	if (document.getElementById("<%=xSelectId%>").onchange != null) {
		document.getElementById("<%=xSelectId%>").onchange();
	}
	cfSearchKigyo_Clear();
	cfSearchKigyo_Return();
}

// 元のページに戻る
function cfSearchKigyo_Return() {
	cfSlidePage("divSearchPage_Kigyo", "<%= xDivIdReturnPage%>", "right");
}
// ページをクリアする
function cfSearchKigyo_Clear() {
	$("#divSearchKigyo_MeisaiBlock").html("");
	$("#divSearchKigyo_Wait").hide();
	document.frmSearchKigyo.reset();
}

-->
</script>
<%
End Sub
%>