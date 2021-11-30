<!-- commontset_js.asp -->
<%
'************************************************************************
'*  ファイル名  : commontset_js.asp
'*  機能概要    : 備考入力画面用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.2.2 新規作成 by 高木
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No19 by 吉村
'************************************************************************

Sub asCreateJavascript_Comment()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_Comment() 
'*  機能概要    : 備考入力画面用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.2.2 新規作成 by 高木
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No19 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)
<%	Call csFuncChkBracket %>    //中括弧有無チェック(中括弧"{}"は使用不可)

var jRowIndex	= 0;
var jCommentVal	= "";

$(function () {
	
	/*
	 *  更新ボタン押下時処理
	 */
	$("#imgSubUpdate").click(function(){
		asjUpdate();
	});

	/*
	 *  削除ボタン押下時処理
	 */
	$("#imgSubDelete").click(function(){
		asjDelete();
	});

	/*
	 *  閉じる(サブウィンドウ)ボタン押下時処理
	 */
	$(".btnSubClose").click(function(){

	    cfClosePopup();
	});
	
	/*
	 *  初期表示時の制御
	 */
	asjOnload();
		
})

/*
 *  初期表示時処理
 */
function asjOnload(){
	//--- ﾎﾞﾀﾝ制御
	if (<%= Request("hidDataFlg") %> == 0){
		$("#imgSubDelete").toggle(false);	//--- 削除ﾎﾞﾀﾝ
	}
}

//=================================================
// 更新処理（登録）
//=================================================
function asjUpdate() {
			
	//-- 入力チェック
	if (!asjInputChk_Comment()){
		return false;
	}

	//確認メッセージ
	if (!confirm(MSG_COMF003)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_comment").show();
	
	jRowIndex = $("#hidRowIndex").val();

    //更新実行
	$("#idAfterUpdateArea").load
		("../thr350/commentset_ctrl.asp"
			,{
			  hidPhase		: <%= P_CON_PHASE_UPDATE_COM %>
			 ,hidLinkItems	: $("#hidLinkItems").val()
			 ,hidComment	: EscapeSJIS($("#txtComment").val())
			 ,hidRowIndex	: jRowIndex

			 }
			,function(text, status){afCallBack_afterUpdate_comment(text,status,jRowIndex);}
		);
		
}

//=================================================
// 削除処理
//=================================================
function asjDelete() {

    //確認メッセージ
    if (!confirm(MSG_COMF004)){return;}

	// Wait画像表示
	$("#idAjaxWaitGif_comment").show();

	var jRowIndex = $("#hidRowIndex").val();

    //更新実行
	$("#idAfterUpdateArea").load
		("../thr350/commentset_ctrl.asp"
			,{
			  hidPhase		: <%= P_CON_PHASE_DELETE_COM %>
			 ,hidLinkItems	: $("#hidLinkItems").val()
			 ,hidComment	: EscapeSJIS($("#txtComment").val())
			 ,hidRowIndex	: jRowIndex

			 }
			,function(text, status){afCallBack_afterUpdate_comment(text,status,jRowIndex);}
		);
}

//=================================================
// コールバック
//=================================================
function afCallBack_afterUpdate_comment(text, status, jRowIndex) {

	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	// Wait画像表示
	$("#idAjaxWaitGif_comment").hide();

	if (status == "success") {
		// 通信成功
		var xReturnCode	= $(text).find("#hidReturnCode").val();
		var xMsgtext, xMsgtext1, xMsgtext2, xMsgtext3;

		xMsgtext1 = "";
		xMsgtext2 = "";
		xMsgtext3 = "";
		xMsgtext1 = xMsgtext1 + "<table width='100%'>";
		xMsgtext1 = xMsgtext1 + "<tr height='200px'>";
		xMsgtext1 = xMsgtext1 + "	<td width='100%' align='center' valign='middle'>";
		xMsgtext3 = xMsgtext3 + "	</td>";
		xMsgtext3 = xMsgtext3 + "</tr>";
		xMsgtext3 = xMsgtext3 + "</table>";
		
		if (xReturnCode == 0) {
		// 正常終了

			//--- 画面表示入換え
			$("#idComment_" + jRowIndex).html(text);

			//--- 表示エリアをｸﾘｱ
			$("#idAfterUpdateArea").html('');
			$("#idCommentSet").html('');

			xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_INF003 %></span>";
			xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

			//--- 更新完了メッセージ表示
			$("#idCommentSet").html(xMsgtext);

		} else {
		// エラー
			//--- 表示エリアをｸﾘｱ
			$("#idCommentSet").html('');

			xMsgtext2 = xMsgtext2 + "		<span style='color: red; font-weight: bold;'><% = MSG_ERR001 %></span>";
			xMsgtext  = xMsgtext1 + xMsgtext2 + xMsgtext3;

			//--- エラーメッセージ表示
			$("#idCommentSet").html(xMsgtext);
		}
		
	} else {
	// ajaxエラー
		alert(MSG_ERR010);		
	}
}
/*
	入力チェック
*/
function asjInputChk_Comment(){
	
	//-- SQL文チェック(禁則文字チェック)
	csFuncChkSQL(frmComment.txtComment)

    //-- 文字ﾁｪｯｸ（"{}"使用不可）
	csFuncChkBracket(frmComment.txtComment)
	
	//-- 桁数チェック
	if (!csFuncChkLength(frmComment.txtComment,frmComment.txtComment.maxLength)){return false};

	//-- 改行ﾁｪｯｸ
	if (!asjChkLineBreakCnt($("#txtComment"))){
		return false;
	}
	
	return true;
}
/*
	改行チェック
*/
function asjChkLineBreakCnt(jObj){
	
	var jVal= jObj.val();
	jNum = jVal.match(/\r\n|\n/g);

	if (jNum == null){
//		alert("改行なし")
	}else{
//alert("改行ｶｳﾝﾄ："+jNum.length)
		if (jNum.length > 6){
			alert("※改行を使用する場合は ６回 までです。");
			$("#txtComment").focus();
			return false;
		}
	}
	
	return true;
}

-->
</script>
<%
End Sub
%>

