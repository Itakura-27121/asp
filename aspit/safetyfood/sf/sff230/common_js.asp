<!-- Rev24.8.5 common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 各画面共通のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 24.8.5  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If agintDefault_ErrCd <> 0 Then Exit Sub
	
%>
<script type="text/javascript">
<!--

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag  = document.createElement("script");
	script_tag.type = "text/javascript";
	script_tag.src  = "../sff230/ajax.js";
	$("body").append(script_tag);
});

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
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block")
	.height($(document).height());
	// メッセージ表示部を非表示に
	$("#idJyokenMessageBlock").hide();
}


// ajaxWait画像の非表示
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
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
		(  "../sff230/ajax_execute_search_display.asp"
		 , {  hidSessionId      : '<%= Session.SessionID%>'
			, hidWorkDateTime   : '<%= agstrDefault_WorkDateTime%>'
			, hidKaikeiTanni    : $("#hidKaikeiTanni" ).val()
			, hidMeisaiKubun    : $("#hidMeisaiKubun" ).val()
			, hidSearchTarget   : $("#hidSearchTarget").val()
			, hidOutputTanni    : $("#hidOutputTanni").val()
			, hidOutputOrder    : $("#hidOutputOrder").val()
			, hidOrderKubun     : $("#idselOrderKubun").val()
			, hidWorkInitFlag   : $("#hidWorkInitFlag").val()
			<%If agintDefault_ShoriMode = P_CON_SHORI_MODE_JYOKEN Then%>
			, hidJyokenId       : '<%= apJyoken_JyokenId%>'
			, hidWorkDeleteFlag : '1'
			<%Call asCreateHtml_AjaxPost_AllJyoken()%>
			<%Else%>
			, hidJyokenId       : '0'
			, hidWorkDeleteFlag : '0'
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

// 小文字を大文字に変換
function afConvertStringSmallToBig(text) {
	text = text.replace('ぁ', 'あ');
	text = text.replace('ぃ', 'い');
	text = text.replace('ぅ', 'う');
	text = text.replace('ぇ', 'え');
	text = text.replace('ぉ', 'お');
	text = text.replace('ゃ', 'や');
	text = text.replace('ゅ', 'ゆ');
	text = text.replace('ょ', 'よ');
	text = text.replace('っ', 'つ');
	text = text.replace('ァ', 'ア');
	text = text.replace('ィ', 'イ');
	text = text.replace('ゥ', 'ウ');
	text = text.replace('ェ', 'エ');
	text = text.replace('ォ', 'オ');
	text = text.replace('ヵ', 'カ');
	text = text.replace('ヶ', 'ケ');
	text = text.replace('ャ', 'ヤ');
	text = text.replace('ュ', 'ユ');
	text = text.replace('ョ', 'ヨ');
	text = text.replace('ッ', 'ツ');
	text = text.replace('ｧ', 'ｱ');
	text = text.replace('ｨ', 'ｲ');
	text = text.replace('ｩ', 'ｳ');
	text = text.replace('ｪ', 'ｴ');
	text = text.replace('ｫ', 'ｵ');
	text = text.replace('ｬ', 'ﾔ');
	text = text.replace('ｭ', 'ﾕ');
	text = text.replace('ｮ', 'ﾖ');
	text = text.replace('ｯ', 'ﾂ');
	return text;
}

//機能概要 コードチェック(数字のみ許可)
function afValidateIsCode(xObj) {
	var xValue=xObj.value;
	var i=0;
	var xChkNum;
	
	if (typeof(xNum) == "undefined"){
		xChkNum = 1;
	}else{
		xChkNum = xNum;
	}
	//半角全角スペースを削除
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	//NULLはOK
	if (xValue == ""){
		xObj.value = xValue;
	}else{
		if (xValue=="" && xObj.value!=""){
			xValue = "0";
		}
		for (i=0; i<xValue.length; i++)
		{
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				//ロックされていない場合のみセットフォーカス
				if(xObj.disabled == false){
					if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
						//Android無限ループ対応
						setTimeout(function(){$(xObj).focus();}, 600);
					}else{
						$(xObj).focus();
					}
				}
				return false;
			}
		}
		xObj.value = xValue;
	}
	return true;
}


/******************************************
**  画面レイアウト関数
*******************************************/
// 空白設定
function asSetSpaceForIPad(){

	if ($("#idSpaceForIPad").length){
		$("#idSpaceForIPad").hide();
		$("#idSpaceForIPad").height(0);
		var windoHeight  = 0;
		var bodyHeight   = 0;
		var headerHeight = 0;
		var mainHeight   = 0;
		//ｳｨﾝﾄﾞｳｻｲｽﾞ取得
		windoHeight = $(window).height();
		//bodyｻｲｽﾞ取得
		mainHeight   = $(".divMain").height();
		headerHeight = $(".divHeader").height();
		bodyHeight   = parseInt(mainHeight) + parseInt(headerHeight);
		
		if (bodyHeight + 20 < windoHeight){
			$("#idSpaceForIPad").height(windoHeight - bodyHeight + 20);
			$("#idSpaceForIPad").show();
		}
	}
}

/******************************************
**  見積書発行・連絡票出力用関数(sff220用)
*******************************************/
// ajaxWait画像の表示
function asjShowAjaxWait() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idJyokenMessageBlock").hide();
}


// ajaxWait画像の非表示
function asjHideAjaxWait() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}

function asjShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idJyokenMessageBlock").show();
}
function asjHideMessage() {
	$("#spanJyokenMessage").html("");
	$("#idJyokenMessageBlock").hide();
}

// -->
</script>
<%
End Sub
%>
