<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: command_js.asp
'*  機能概要　　　: コマンドボタンJavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Command()
'*  機能概要　　: コマンド画面のJavaScript作成
'*  引数　　　　: 無し
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//------------------------------------------------
	// 新規登録押下時処理
	//------------------------------------------------
	$("#imgInsert").click(function () {

		//明細画面保持チェック
		if (asCheckMeisaiHenkou()==false){return false;}

		document.frmCommon.processing.value = '<%=P_CON_PHASE_NEW%>';
		document.frmCommon.hidUpdKigyoCode.value  = '';
		document.frmCommon.hidUpdTenpoCode.value  = '';
		document.frmCommon.hidUpdDenpyoCode.value = '';
		document.frmCommon.hidUpdKounyuDate.value = '';
		//明細条件引継項目
		var jTenpoCD = '';
		if ($("#selTenpo_meisai").length){
			if ($("#selTenpo_meisai").is(':visible')){
				//本部ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai option:selected").val();
			}else{
				//店舗ﾛｸﾞｲﾝ時
				jTenpoCD = $("#selTenpo_meisai").val();
			}
			document.frmCommon.hidMeiSelectBox.value = jTenpoCD;
		}
		//戻るボタンフラグ
		if ($('#divMeisai_meisai').html()!=''){
			document.frmCommon.hidBackFlag.value = 'True';
		}
		document.frmCommon.submit();
	});

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch").click(function () {

		//明細画面保持チェック
		if (asCheckMeisaiHenkou()==false){return false;}

		document.frmCommon.hidMeiSelectBox.value = "";
		asLoadExecute("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);
	});

	//------------------------------------------------
	// プレビュー押下時処理
	//------------------------------------------------
	$("#imgPreview").click(function () {

		//明細画面保持チェック
		if (asCheckMeisaiHenkou()==false){return false;}

		document.frmCommon.hidMeiSelectBox.value = '';
		document.frmCommon.hidBackFlag.value     = 'False';
		asLoadExecute("#divMeisai_jouken",<%= P_CON_PHASE_PREVIEW %>);
	});

	//------------------------------------------------
	// 再検索押下時処理
	//------------------------------------------------
	$("#imgReSearch").click(function () {
		//frmCommon の値を全てリセット
		document.frmCommon.processing.value = '';
		document.frmCommon.hidUpdKigyoCode.value  = '';
		document.frmCommon.hidUpdTenpoCode.value  = '';
		document.frmCommon.hidUpdDenpyoCode.value = '';
		document.frmCommon.hidUpdKounyuDate.value = '';
		document.frmCommon.hidKenDateFrom.value   = '';
		document.frmCommon.hidKenDateTo.value     = '';
		document.frmCommon.hidKenKigyoCd.value    = '';
		document.frmCommon.hidKenTenpoIdx.value   = '';
		document.frmCommon.hidKenName.value       = '';
		document.frmCommon.hidKenNumFrom.value    = '';
		document.frmCommon.hidKenNumTo.value      = '';
		document.frmCommon.hidKenKakunin.value    = '';
		document.frmCommon.hidMeiSelectBox.value  = '';
		document.frmCommon.hidBackFlag.value      = '';
		document.frmCommon.hidKenJigyosha.value   = '';
		document.frmCommon.submit();
	});

	//------------------------------------------------
	// 戻る押下時処理
	//------------------------------------------------
	$("#imgBack").click(function () {
		document.frmCommon.processing.value = '<%= P_CON_PHASE_BACK %>';
		document.frmCommon.hidUpdKigyoCode.value  = '';
		document.frmCommon.hidUpdTenpoCode.value  = '';
		document.frmCommon.hidUpdDenpyoCode.value = '';
		document.frmCommon.hidUpdKounyuDate.value = '';
		document.frmCommon.submit();
	});

	//------------------------------------------------
	// 確定押下時処理
	//------------------------------------------------
	$("#imgKakutei").click(function () {
		asExecuteMeisaiData('<%= P_CON_PHASE_KAKUTEI %>', false);
	});

})


//=================================================
// 検索処理
//=================================================
function asLoadExecute(vTarget, vPhase){

var jKigyoCd;
var jTenpoCd = $('#idTenpoSelector').val();
var jShuturyoku;

	//入力チェック
	if (afKensakuCheck()==false){return false;}

	//Cookie保存
	asSaveCookieData();

	 //ボタン非表示
	$('.img_tff130').hide();
	//検索画面非表示
	if ($('#divKensakuFrame').is(':visible')){
		$('#imgSearchLayer').click();
	}
	//明細画面のリセット
	$('#divMeisai_jouken').html('');
	$('#divMeisai_meisai').html('');

	//現在のフェーズをセット
	$('#idNowPhase').val(vPhase);

	//Ajax初期処理
	asExecute_Start();

	 //Ajax処理
	 $(vTarget).load("../tff130/meisai.asp"
	, {
	 processing         : vPhase
	,rdoKounyuDateKubun : $('input[name=rdoKounyuDateKubun]:checked').val()//購入日区分[0:単日/1:範囲]
	,KounyuDateFrom     : $('#idhidDateFrom').val()
	,KounyuDateTo       : $('#idhidDateTo').val()
	,selKigyo           : $('#idKigyoSelector').val()				//選択企業CD
	,selTenpo           : String(jTenpoCd)							//選択店舗INDEX
	,txtKounyuSaki      : EscapeSJIS($('#idtxtKounyuSaki').val())	//購入先名
	,txtDenpyoFr        : $('#idtxtDenpyoFrom').val()				//伝票番号(From)
	,txtDenpyoTo        : $('#idtxtDenpyoTo').val()					//伝票番号(To)
	,rdoKakunin         : $('input[name=rdoKakunin]:checked').val()	//確認[0:未確認/1:確認済/9:全て]
	,KitenDay           : $('#idSelect_Common_KitenDay').val()		//基点日
	,selMeisaiTenpo     : document.frmCommon.hidMeiSelectBox.value	//引継明細選択SelectBox値
	,hidPage            : csGetCookie('hidPage')
	,hidDate            : csGetCookie('hidDate')
	,hidTime            : csGetCookie('hidTime')
	,rdoJigyosha        : $('input[name=rdoJigyosha]:checked').val() //事業者情報[1:選択無し/2:登録番号あり/3:登録番号なし/9:全て]
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			$('#imgInsert').show();
			$('#imgSearch').show();
			$('#imgPreview').show();
			$('#imgPdfBase').show();
		}
	})

}


//=================================================
// 明細変更チェック処理
//=================================================

//明細変更チェック処理
function asCheckMeisaiHenkou(){

	var jChkFlag = true;

	if ($('#divMeisai_jouken').html()!=''){
		//画面以外で変更された値があるかどうか
		if (document.frmCommon.hidHenkouFlag.value=='1'){
			//変更あり
			jChkFlag = false;
		}else{
			//画面で変更された値があるかどうか
			if ($('#hidChangeKubun').length){
				asCheck_Checkbox(false);
				if ($('#hidChangeKubun').val().indexOf('1') > -1){
					//変更あり
					jChkFlag = false;
				}
			}
		}
		if (jChkFlag==false){
			if (confirm('保持された確認情報が更新されていません。\n確認情報は破棄されますが、よろしいですか？')==false){
				return false;
			}
		}
	}
	return true;
}

//チェックボックスのチェック処理＆登録用の変更フラグの設定
function asCheck_Checkbox(vFlag){
	
	if ($('input[name=chkKakunin]').length){
		var jMaxLen = $('input[name=chkKakunin]').length;
		var jIdx;
		var jCheckChangeFlag = false;
		var jChangeText = '';	//変更フラグの値(カンマ編集)
		var jChangeVal  = '';	//変更フラグの値
		var jCheckText  = '';	//確認状況の値(カンマ編集)
		for (jIdx=0; jIdx<jMaxLen; jIdx++){
			//入力チェック
			if ( $('#hidDispKakunin_' + jIdx).val()!=(($('#chkKakunin_' + jIdx).attr('checked')) ? 1: 0) ){
				//画面のチェックに変更がある
				jCheckChangeFlag = true;
			}
			//登録用の値をセット
			jChangeVal = 0;
			if ( $('#hidMotoKakunin_' + jIdx).val()!=(($('#chkKakunin_' + jIdx).attr('checked')) ? 1: 0) ){
				//元データと変更がある
				jChangeVal = 1;
			}
			if (jIdx > 0){
				jChangeText += ',';
				jCheckText  += ',';
			}
			jChangeText += jChangeVal;
			jCheckText  += (($('#chkKakunin_' + jIdx).attr('checked')) ? 1: 0);
		}
		
		if (jCheckChangeFlag==true){
			if (vFlag==true){
				if (confirm('確認情報を保持しますか？')==false){
					//変更フラグをリセット(ワークに更新させない)
					jChangeText = '';
					jCheckText  = '';
				}
			}
		}else{
			//変更フラグをリセット(ワークに更新させない)
			jChangeText = '';
			jCheckText  = '';
		}
		$('#hidChangeKubun').val(jChangeText);
		$('#hidCheckKakunin').val(jCheckText);
	}
	return true;
}

//-->
</script>
<%
End Sub
%>