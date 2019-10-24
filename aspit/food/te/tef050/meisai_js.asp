<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Meisai_Jouken()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai_Jouken()
'*  機能概要　　: 明細画面(検索条件)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓


	//従業員名称を検索部へセット
	$('#idSyainNm').html('<%= apstrSelShainName %>');

	//次へ前へボタン表示制御
	asSetEnabledPrevNextButton();

<%	If apstrPhase <> P_CON_PHASE_MAILSEND Then %>

	//処理実行
	asLoadExecute("#divMeisai",<%= P_CON_PHASE_MEISAI %>);

<%	Else %>

	//明細条件の表示
	$('#divMeisaiJouken').show();

<%	End If %>


//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 明細条件変更時処理
	//------------------------------------------------
	$("#idSelMeisaiJouken").change(function () {

		//次へ前へボタン表示制御
		asSetEnabledPrevNextButton();
		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_MEISAI %>);
	});


	//------------------------------------------------
	// 全選択ボタン押下時処理
	//------------------------------------------------
	$("#btnSelectAll").click(function () {
		asCheckChangeValue('chkMailSend',true);
	});

	//------------------------------------------------
	// 全選択解除ボタン押下時処理
	//------------------------------------------------
	$("#btnSelectCancel").click(function () {
		asCheckChangeValue('chkMailSend',false);
	});

	//------------------------------------------------
	// 申請無しを選択ボタン押下時処理
	//------------------------------------------------
	$("#btnSelectShinseiNone").click(function () {
		asSelectShinseiNone();
	});

	//------------------------------------------------
	// 前へボタン押下時処理
	//------------------------------------------------
	$("#btnPrevData").click(function () {

		var jSelIndex = $('#idSelMeisaiJouken').get(0).selectedIndex;
		jSelIndex = jSelIndex - 1;
		$('#idSelMeisaiJouken').get(0).selectedIndex = jSelIndex;

		//ボタン非表示
		asSetVisibleMeisaiButton(false)
		//明細条件変更処理
		$("#idSelMeisaiJouken").change();
	});

	//------------------------------------------------
	// 次へボタン押下時処理
	//------------------------------------------------
	$("#btnNextData").click(function () {

		var jSelIndex = $('#idSelMeisaiJouken').get(0).selectedIndex;
		jSelIndex = jSelIndex + 1;
		$('#idSelMeisaiJouken').get(0).selectedIndex = jSelIndex;

		//ボタン非表示
		asSetVisibleMeisaiButton(false)
		//明細条件変更処理
		$("#idSelMeisaiJouken").change();
	});

	//------------------------------------------------
	// 全データ出力ボタン押下時処理
	//------------------------------------------------
	$("#btnPDFAll").click(function () {

		//ボタン非表示
		asSetVisibleMeisaiButton(false)

		//処理実行
		asLoadExecute("#divMeisaiForPDF",<%= P_CON_PHASE_PDFALL %>);
	});


	//------------------------------------------------
	// データ出力ボタン押下時処理
	//------------------------------------------------
	$("#btnPDFOutPut").click(function () {

		//ボタン非表示
		asSetVisibleMeisaiButton(false)

		//処理実行
		asLoadExecute("#divMeisaiForPDF",<%= P_CON_PHASE_PDFALL %>);
	});

	//------------------------------------------------
	// 選択データ出力ボタン押下時処理
	//------------------------------------------------
	$("#btnPDFSELECT").click(function () {

		//ボタン非表示
		asSetVisibleMeisaiButton(false)

		//処理実行
		asLoadExecute("#divMeisaiForPDF",<%= P_CON_PHASE_PDFSELECT %>);
	});

	//------------------------------------------------
	// 設定ボタン押下時処理
	//------------------------------------------------
	$("#btnSubSettei").click(function () {
		//入力チェック
		if (afCheckMailSendCheckBox()==false){return false;}

		//画面サイズを設定
		$('#divMail').width(750);

		//メール送信画面を表示
		asMailDisplayLoadExecute('#divMail', '<%= P_CON_MAIL_SAVE_INPUT %>');
	});

})


//次へ前へボタン表示制御
function asSetEnabledPrevNextButton(){

	if ($('#idSelMeisaiJouken').length){
		var jMaxOption = $('#idSelMeisaiJouken').children().length;
		var jSelIndex  = $('#idSelMeisaiJouken').get(0).selectedIndex;

		$('#btnPrevData').show();
		$('#btnNextData').show();

		if (jSelIndex==0){
			$('#btnPrevData').hide();
		}
		if (jSelIndex==(jMaxOption - 1)){
			$('#btnNextData').hide();
		}
	}
}

//次へ前へ・PDF出力ボタンの表示・非表示制御
function asSetVisibleMeisaiButton(vFlag){

	if (vFlag){
		$('#btnPrevData').css('visibility','visible');
		$('#btnNextData').css('visibility','visible');
		$('#btnPDFAll').css('visibility','visible');
		$('#btnPDFSELECT').css('visibility','visible');
		$('#btnPDFOutPut').css('visibility','visible');
	}else{
		$('#btnPrevData').css('visibility','hidden');
		$('#btnNextData').css('visibility','hidden');
		$('#btnPDFAll').css('visibility','hidden');
		$('#btnPDFSELECT').css('visibility','hidden');
		$('#btnPDFOutPut').css('visibility','hidden');
	}
}

//申請無しを選択処理
function asSelectShinseiNone(){

var jIdx;

	//全て選択解除する
	asCheckChangeValue('chkMailSend',false);

	//選択無しを選択する
	for (jIdx=0; jIdx<=$('#idhidShinseiNoneCount').val(); jIdx++){
		if ($('#idhidShinseiNoneFlag_' + jIdx).val()=='×'){
			if ($('#idChkMailSend_' + jIdx).attr('disabled')==''){
				$('#idChkMailSend_' + jIdx).attr('checked','checked');
			}
		}
	}

}

//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_Meisai_Meisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai_Meisai()
'*  機能概要　　: 明細画面(明細画面)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//店舗名称・部署名称・従業員名をセット
	$('#lblMeisaiJoukenTenpo').html('<%= apstrSelTenpoName %>');
	$('#lblMeisaiJoukenBusho').html('<%= apstrSelBushoName %>');
	$('#lblMeisaiJoukenShain').html('（<%= apstrShainCode %>）<%= apstrSelShainName %>');

	//明細条件の表示
	$('#divMeisaiJouken').show();

	//コメント明細テーブルの横幅設定
	if ($('#idTblShinseiComment').length){
		if ($('#idTblShinseiComment').width() < 800){
			$('#idTblShinseiComment').width(800);
		}
	}

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑

	//------------------------------------------------
	// 戻る押下時処理
	//------------------------------------------------
	$("#btnReturn").click(function () {

		//出力条件を変更
		$('#idhidOutputType').val(1);
		//処理実行
		asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_SEARCH %>);
	});


})


//リンク押下処理(確認画面より)
function asLinkClick_ShiftKakunin(vShainCode){

	//選択従業員を設定
	$('#idhidClickShainCode').val(vShainCode);
	//出力条件を変更
	$('#idhidOutputType').val(2);
	//明細画面をクリア
	$('#divMeisai').html('');

	//処理実行
	asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_TO_MEISAI %>);

}

//リンク押下処理(シフト明細画面より)
function asLinkClick_ShiftMeisai(vIdx){

	$('#divShinsei').width(600);
	asLinkLoadExecute('shift_shinsei.asp', '<%= P_CON_SHINSEI_UPDATE %>', vIdx);

}

//リンク押下処理(シフト明細画面より"有"リンク)
function asLinkClick_ShiftCommentData(vIdx){

	$('#divShinsei').width(850);
	asLinkLoadExecute('shift_comment.asp', '<%= P_CON_SHINSEI_PHASE_DATA %>', vIdx);

}

//リンク押下処理(コメント画面より社員CDリンク)
function asLinkClick_ShiftCommentShain(vIdx){

	$('#divShinsei').width(850);
	asLinkLoadExecute('shift_comment.asp', '<%= P_CON_SHINSEI_PHASE_SHAIN %>', vIdx);

}

//リンク押下処理(コメント画面より日付リンク)
function asLinkClick_ShiftCommentDate(vIdx){

	$('#divShinsei').width(850);
	asLinkLoadExecute('shift_comment.asp', '<%= P_CON_SHINSEI_PHASE_DATE %>', vIdx);

}

//-->
</script>
<%
End Sub
%>
