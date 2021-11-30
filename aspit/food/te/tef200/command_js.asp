<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名  : command_js.asp
'*  機能概要    : コマンドボタンJavaScript関数を作成
'*  備考        :
'*  更新履歴    : Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名      : Sub asJavaScript_Command()
'*  機能概要    : コマンド画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//Androidスマホで更新ボタンがページ外になるバグ対応
	$('div.divCommand').width('100%');

	//レイヤー非表示時の設定
	$(".PopupBackgroundWrapper").live("click", function(){
		asSetAllButton(true);
	});

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch").click(function () {

		//入力チェック
		if ( afKensakuCheck()==false ){return false;}

		//検索実行確認メッセージ
		if ($('#divMeisaiJouken').length){
			if ($('#divMeisaiJouken').html() != '' && $('#imgUpdate').css('display')!='none'){
				//一度検索実行されている
				if (confirm('変更内容はクリアされます。よろしいですか？')==false){
					return false;
				}
			}
		}

		//検索条件の保持
		var jDateFrom = $('#idSelYearFrom').val() + '/' + $('#idSelMonthFrom').val() + '/' + $('#idSelDateFrom').val();
		var jDateTo   = $('#idSelYearTo').val() + '/' + $('#idSelMonthTo').val() + '/' + $('#idSelDateTo').val();
		$('#idhidSelDateFrom').val(jDateFrom);
		$('#idhidSelDateTo').val(jDateTo);

		//明細条件のリセット
		$('#divMeisaiJouken').show();

		//処理実行
		asLoadExecute('#divMeisaiJouken',<%= P_CON_PHASE_SEARCH %>);
	});

	//------------------------------------------------
	// 更新押下時処理
	//------------------------------------------------
	$("#imgUpdate").click(function () {

		//確認メッセージ
		if (confirm(MSG_COMF003)==false){return false;}

		$('#divMeisaiJouken').hide();

		//処理実行
		asLoadExecute('#divMeisai',<%= P_CON_PHASE_UPDATE %>);
	});

})

//全ての行のボタンの表示非表示設定
function asSetAllButton(vFlag){

	if (vFlag){
	//表示する
		$('button').show();
		//明細ボタン表示
		asSetVisibleMeisaiButton(true);
		//前週・翌週ボタン表示制御
		asSetEnabledPrevNextButton();
		//コマンドボタン表示
		asDisplayCommandImage(true);
		//出力条件ボタン表示
		$("#imgSearchLayer").show();
		
		$('#divMeisai').show();
		
	}else{
	//非表示する
		$('button').hide();
		//明細ボタン表示
		asSetVisibleMeisaiButton(false);
		//コマンドボタン非表示
		asDisplayCommandImage(false);
		//出力条件ボタン非表示
		$("#imgSearchLayer").hide();
		
		$('#divMeisai').hide();
	}
}


//=================================================
// 検索処理
//=================================================
function asLoadExecute(vTarget, vPhase){

	//検索画面非表示
	if ($('#divKensakuFrame').is(':visible')){
		$('#imgSearchLayer').click();
	}

	//値の取得
	var jClickDate  = '';
	var jSpanText   = '';
	var jKinmuKubun = '';
	var jShkkinOKFlg = '';
	if ( $('[name=hidClickDate]').length ){
		jClickDate = $('[name=hidClickDate]').map(function(i,e){ return $(e).val()} ).get().join(',');
	}
	if ( $('[name=spnShinseiContent]').length ){
		jSpanText = $('[name=spnShinseiContent]').map(function(i,e){ return $(e).html()} ).get().join(',');
	}
	if ( $('[name=hidKinmuKubun]').length ){
		jKinmuKubun = $('[name=hidKinmuKubun]').map(function(i,e){ return $(e).val()} ).get().join(',');
	}
	if ( $('[name=hidShukkinOKFlag]').length ){
		jShkkinOKFlg = $('[name=hidShukkinOKFlag]').map(function(i,e){ return $(e).val()} ).get().join(',');
	}

	//明細画面のリセット
	$(vTarget).html('');
	$('#divMeisai').html('');

	//ボタン非表示
	asDisplayCommandImage(false);

	//Wait画像表示
	$("#Ajax_divWait").show();

	//Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load("meisai.asp"
	, {
	 processing : vPhase
	,KigyoCode  : $('#idhidKigyoCode').val()	//企業CD
	,ShainCode  : $('#idhidShainCode').val()	//社員CD
	,SelDateFrom : $('#idhidSelDateFrom').val()	//選択年月日From
	,SelDateTo   : $('#idhidSelDateTo').val()	//選択年月日To
	//明細引継項目
	,hidSessionId  : afGetValue('idhidSessionId')	//SESSIONID
	,hidCreateDate : afGetValue('idhidCreateDate')	//作成日時
	,hidWeekDateFrom : afGetValue('idhidWeekFrom')	//そのページに表示する日付(From)
	,hidWeekDateTo   : afGetValue('idhidWeekTo')	//そのページに表示する日付(To)
	,hidClickDate    : jClickDate
	,spnShinseiContent : EscapeSJIS(jSpanText)
	,hidKinmuKubun     : jKinmuKubun
	,hidShukkinOKFlag  : jShkkinOKFlg
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			if ($('#idDivMeisaiFrame').length){
				//ボタン表示
				asDisplayCommandImage(true);
			}
		}
	})

}


//コマンド部画像の表示非表示処理
function asDisplayCommandImage(vFlag){

	if (vFlag){
	//表示する
		// 検索画像表示
		$("#imgSearch").show();
		// 更新画像表示
		if ($('#divMeisai').html()!=''){
			if ($('#divMeisai').html().indexOf('trClass_',0)>-1){
				$('#imgUpdate').show();
			}
		}
	}else{
	//非表示にする
		$('#imgSearch').hide();
		$('#imgUpdate').hide();
	}
}


//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	$("#Ajax_divWait_Second").hide();

	//コマンド画像の表示
	asDisplayCommandImage(true);

	//フラグのリセット
	$('#idhidReLoadFlag').val('');

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

//ID名から値を取得(オブジェクトの存在可否チェック有り)
function afGetValue(vId){

var jValue = '';

	if ($('#' + vId).length){
		jValue = $('#' + vId).val();
	}
	return jValue;
}

//-->
</script>
<%
End Sub
%>