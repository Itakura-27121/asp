<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: 画面遷移リンク押下
// ==========================================
function asjLinkOnClick(jURL){

	// action先を指定
	frmKensaku.action = jURL;
	
	// formをsubmit
	frmKensaku.submit();
}

// ==========================================
// 機能概要: ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjselPageChange(jValue){

	var jBtnMode	   = frmMeisai.hidDispMode.value;
	var jSetteiTaniFlg = frmMeisai.hidSetteiTaniFlg.value;

	// 現ﾍﾟｰｼﾞの次(前)の値を隠し項目にセット
	frmKensaku.hidPageIndex.value = (jValue -1);
		
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, jSetteiTaniFlg);
}
//ページ遷移プルダウンの選択前状態を取得
function asjGetPreData(xVal)
{
  $("#hidSelPagePreData").val(xVal);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(jHoukou){
	// jHoukou:0 前へ
	// jHoukou:1 次へ
	
	var jBtnMode	   = frmMeisai.hidDispMode.value;
	var jSetteiTaniFlg = frmMeisai.hidSetteiTaniFlg.value;
	var jSelIdx;

	jSelIdx = frmMeisai.hidPageIndex.value; 
	
	if(jHoukou == 0) {
		jSelIdx = parseInt(jSelIdx) - 1;
	} else {
		jSelIdx = parseInt(jSelIdx) + 1;
	}

	
	// 現ﾍﾟｰｼﾞの次(前)の値を隠し項目にセット
	frmKensaku.hidPageIndex.value = jSelIdx;
		
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjAllCommandButtonDispChange(0);
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, jSetteiTaniFlg);
}

// ====================================================
// 機能概要: 明細のﾘﾝｸ押下時、登録画面表示（価格設定）
// ====================================================
function asjOpenTouroku(jSelSetteiFlg,jKigyoCd,jSelCode,jSelName,jTopCnt,jTopCode,jSelLev,jRowIndex){

	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	
	//登録画面をｸﾘｱ
	$("#divTouroku").html('');
			
	$("#divTouroku").load
		(  "../tmfg20/touroku.asp"
		 , {
			 hidDispMode			: frmMeisai.hidDispMode.value
			,hidSetteiTaniFlg		: frmMeisai.hidSetteiTaniFlg.value
			,hidKakakuSetteiTaniFlg	: frmMeisai.hidKakakuSetteiTaniFlg.value
			,hidTopCnt				: jTopCnt
			,hidTopCode				: jTopCode
			,hidSelSetteiFlg		: jSelSetteiFlg
			,hidKigyoCd				: jKigyoCd
			,hidSelCode				: jSelCode
			,hidName				: EscapeSJIS(jSelName)
			,hidSelLev				: jSelLev
			,hidRowIndex			: jRowIndex
		   }
		 , function(text, status) {
			asjExecute_CallBack(text, status);
			cfOpenPopup("divTouroku");
		   }
		);

}

// ====================================================
// 機能概要: 明細のﾘﾝｸ押下時、登録画面表示（端数設定）
// ====================================================
function asjOpenTouroku_Hasu(jDispMode,jSetteiTaniFlg,jKigyoCd,jFCOwnerCd,jName,jRowIndex){
//--- jDispMode			0:価格設定、1:端数設定
//--- jSetteiTaniFlg	設定単位（1:FC単位、2:店舗単位、3:企業単位）

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	
	//明細画面をｸﾘｱ
	$("#divTouroku").html('');
			
	$("#divTouroku").load
		(  "../tmfg20/touroku.asp"
		, {
			 hidDispMode			: frmKensaku.hidDispMode.value
			,hidStartingMode		: frmKensaku.hidStartingMode.value
			,hidSetteiTaniFlg		: jSetteiTaniFlg
			,hidKigyoCd				: jKigyoCd
			,hidFCOwnerCd			: jFCOwnerCd
			,hidName				: EscapeSJIS(jName)
			,hidRowIndex			: jRowIndex
		  }
		, function(text, status) {
			asjExecute_CallBack(text, status);
			cfOpenPopup("divTouroku");
		  }
		);
}

// ==========================================
// 機能概要: コマンドボタン一括表示切替
// ==========================================
function asjAllCommandButtonDispChange(jFlg)
{
	asjSetImgKensakuDisplay(jFlg);  // 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(jFlg);		// 複写登録ﾎﾞﾀﾝ
	asjSetImgFractionDisplay(jFlg);	// 端数設定ﾎﾞﾀﾝ
	asjSetImgPriceDisplay(jFlg);	// 価格設定ﾎﾞﾀﾝ
}
-->
</script>
<%
End Sub
%>