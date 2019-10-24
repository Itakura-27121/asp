<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch").click(function () {

		//入力チェック
		if (afKensakuCheck()==false){return false;}

		//検索項目の保持
		$('#idhidKensakuGatsudo').val( $('#idTaisho_Year').val() + '/' + $('#idTaisho_Month').val() );
		$('#idhidKensakuShimeKbn').val( $('input[name=rdoShime]:checked').val() );
		$('#idhidKensakuTenpoCdKbn').val( $('input[name=rdoTenpoCodeKubun]:checked').val() );
		$('#idhidKensakuTenpoCdFrom').val( $('#idtxtTenpoCodeFrom').val() );
		$('#idhidKensakuTenpoCdTo').val( ( ($('input[name=rdoTenpoCodeKubun]:checked').val()=='0') ? '': $('#idtxtTenpoCodeTo').val() ) );
		$('#idhidKensakuTenpoNm').val( $('#idtxtTenpoName').val() );
		//明細項目のリセット
		$('#idhidSessionId').val('');
		$('#idhidSystemDate').val('');
		$('#idhidCheckTenpoCd').val('');

		//明細画面のリセット
		$('#divMeisai_meisai').html('');

		//締解除マーク非表示
		$('#idShimeCancelMark').hide();

		//実行処理
		asLoadExecute("#divMeisai_meisai",<%= P_CON_PHASE_SEARCH %>);
	});


	//------------------------------------------------
	// 締実行押下時処理
	//------------------------------------------------
	$("#imgShimeExe").click(function () {
		asShimeExecute();
	});

	//------------------------------------------------
	// 締実行(解除)押下時処理
	//------------------------------------------------
	$("#imgShimeRelease").click(function () {
		asShimeExecute();
	});

})


//=================================================
// 読込処理
//=================================================
function asLoadExecute(vTarget, vPhase){

	//検索画面非表示
	if ($('#divKensakuFrame').is(':visible')){
		$('#imgSearchLayer').click();
	}

	//Ajax初期処理
	asExecute_Start();

	 //Ajax処理
	 $(vTarget).load("../tff140/meisai.asp"
	, {
	 processing     : vPhase
	,hidShimebi     : $('#idhidShimebi').val()		//締日
	,hidGatsudoFlag : $('#idhidGatsudoFlag').val()	//月度フラグ
	//検索項目
	,selGatsudo        : $('#idhidKensakuGatsudo').val()	//締年月[yyyy/mm]
	,rdoShime          : $('#idhidKensakuShimeKbn').val()	//処理区分
	,rdoTenpoCodeKubun : $('#idhidKensakuTenpoCdKbn').val()
	,txtTenpoCodeFrom  : $('#idhidKensakuTenpoCdFrom').val()
	,txtTenpoCodeTo    : $('#idhidKensakuTenpoCdTo').val()
	,txtTenpoName      : EscapeSJIS($('#idhidKensakuTenpoNm').val())
	//明細引継
	,hidCheckTenpoCd : $('#idhidCheckTenpoCd').val()
	,hidSessionId    : $('#idhidSessionId').val()
	,hidSystemDate   : $('#idhidSystemDate').val()
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			if (vPhase=='<%= P_CON_PHASE_SEARCH %>'){
				$('#imgSearch').show();
			}else{
				//実行チェック
				asCheckExeRunning();
			}
		}
	})
}

//締実行・締解除実行処理
function asShimeExecute(){

	//入力チェック
	if (afMeisaiCheck()==false){return false;}

	//ボタン・チェックボックスの使用不可
	asSetMeisaiImageCheckDisplay(false);

	//選択されている店舗をCSV形式編集
	var jCheckTenpo = '';
	$('input[name=chkSelect]:checked').each(function(i, elem){
		var jIdName = elem.id;
		var jIdx = jIdName.replace("idchkSelect_","");
		if (jCheckTenpo != ''){
			jCheckTenpo += ',';
		}
		jCheckTenpo += $('#idhidCheckTenpoCd_' + jIdx).val();
	})
	$('#idhidCheckTenpoCd').val(jCheckTenpo);

	//実行処理
	asLoadExecute('#divShimeExe', '<%= P_CON_PHASE_SHIME_EXE %>');
}

//-->
</script>
<%
End Sub
%>