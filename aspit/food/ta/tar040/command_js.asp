<!-- command_js.asp Rev 11.7.5 -->
<%
'************************************************************************
'*  ファイル名　  : command_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascript_command()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_command() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(command.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--

/***
 * 機能概要:: 検索orプレビューボタン押下
 ***/
 function asjPrepareExecute(jMode){
	// jMode:1 ････ 検索実行(明細表示)
	// jMode:2 ････ PDFプレビュー
	// jMode:3 ････ グラフ出力

	// 新規の検索時は抽出対象店舗CDをｸﾘｱする
	frmKensaku.hidSelMeisaiKigyoCd.value = "";
	frmKensaku.hidSelMeisaiTenpoCd.value = "";
	
	// 年が1900～9999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
	if(!csjCheckYear()){
		return false;
	}

	// 入力チェックを実施
	if (!csjTaisyobiChk()){
		return false;
	}

	// 本部のときのみ
	if (document.frmKensaku.hidTenpoKbn.value == "1") {
		// 店舗未選択チェックを実施
		if (!csjTenpoSelChk()){
			return false;
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	//明細画面をｸﾘｱ
	$("#divMeisai").html('');
	$("#divMeisaiForPDF").html('');
	
	// 処理開始
	asjExecute(jMode,0);
 }

-->
</script>
<%
End Sub
%>
