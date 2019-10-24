<!-- crw_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: crw_js.asp
'*  機能概要	: 明細画面用JavaScript
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>

<%
Sub asCreateJavascript_crw()
'************************************************************************
'*  関数名		: Sub asCreateJavascript_crw() 
'*  機能概要	: JavaScript関数
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function (){

	//--- 選択データプレビュー押下
	$("#btnPDFSELECT").click(function(){
		asjPreviewSelectData();
	});
	
	//--- 前のページ押下
	$("#btnSearchCopyDestPrev").click(function(){
		asjMovePrevPage();
	});

	//--- 次のページ押下
	$("#btnSearchCopyDestNext").click(function(){
		asjMoveNextPage();
	});
	
	//--- ページセレクト変更時
	$("#selPage").change(function(){
		asjMovePage($(this).val());
	});

	//--- 全選択押下時
	$("#idChkAllSelect").click(function(){
		csChkChgVal(true);
	});

	//--- 選択解除押下時
	$("#idChkAllDeselect").click(function(){
		csChkChgVal(false);
	});
		
})
//==================
//	ページ遷移関連
//==================
/*
 * 前のページ
 */
function asjMovePrevPage(){
	var xRcdNumber = $("#hidRcdNumber_crw").val();
	asjSearch(2, xRcdNumber, <%= P_CON_PHASE_CHANGEPAGE %>);
}
/*
 * 次のページ
 */
function asjMoveNextPage(){
	var xRcdNumber = $("#hidRcdNumber_crw").val();
	asjSearch(1, xRcdNumber, <%= P_CON_PHASE_CHANGEPAGE %>);
}
/*
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#selKensu").val();
	asjSearch(1, xDispMaxCnt * (xPage - 2), <%= P_CON_PHASE_CHANGEPAGE %>);
}
//==================
//	帳票表示
//==================
/*
 * 選択データ出力
 */
function asjPreviewSelectData(){

	var xDispMaxCnt = $("#selKensu").val();
	asjSearch(1, xDispMaxCnt * ($("#selPage").val() - 2), <%= P_CON_PHASE_SELECT_PREVIEW %>);
}
//================
//	一覧表示処理
//================
/*
 * 一覧表示処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch(xHoukou, xRcdNumber, jPhase) {
var jTargetNm = "";

	if (jPhase == 4){
		jTargetNm = "#divMeisaiForPDF";
	}else{
		jTargetNm = "#divMeisai";
	}

	//--- 作成日時、検索方向、開始位置ﾚｺｰﾄﾞ位置のｾｯﾄ
	$("#hidCreateDate").val($("#hidCreateDate_crw").val());
	$("#hidKensakuHoukou").val(xHoukou);
	$("#hidRcdNumber").val(xRcdNumber);
	
	//--- 表示ページ内の選択済みﾚｺｰﾄﾞ情報ｾｯﾄ
	var jchkSelects = new Array;
	$("input[name=chkSelect]:checked").map(function(){
		jchkSelects.push($(this).val());
	});
	$("#hidItems").val(jchkSelects);

	//--- 表示ページ内の全ﾚｺｰﾄﾞ情報ｾｯﾄ
	var jAllItems = new Array;
	$("input[name=chkSelect]").map(function(){
		jAllItems.push($(this).val());
	});
	$("#hidAllItems").val(jAllItems);

	// Wait画像表示
	$("#idAjaxWaitGif").show();
		
	asjload(jTargetNm, jPhase);	
}
/*
	備考入力画面表示
*/
function asjOpenCommentSet(jLinkItems,jRowIndex,jDataFlg,jComment){
//--- jRowIndex:行index
//--- jDataFlg:備考ﾃﾞｰﾀの有無(ﾃﾞｰﾀ　0:なし、1:あり)

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	//表示エリアをｸﾘｱ
	$("#idCommentSetArea").html('');

	$("#idCommentSetArea").load
		(  "../thr350/commentset_ctrl.asp"
		, {
			hidPhase		: 0
			,hidLinkItems	: jLinkItems
			,hidRowIndex	: jRowIndex
			,hidDataFlg		: jDataFlg
			,hidComment		: EscapeSJIS(jComment)
		  }
		, function(text, status) {
			asCallBack_CommentSet(text, status);
			cfOpenPopup("idCommentSetArea");
		  }
		);
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asCallBack_CommentSet(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　}
	
	if (status == "success") {
		// 通信成功
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}
}

-->
</script>
<%
End Sub
%>