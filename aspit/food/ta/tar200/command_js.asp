<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : command_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.8.6 新規作成 by T.Yamamura
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>

<%
Sub asCreateJavascript_command()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_command() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(command_js.asp固有)
'*  備考　　　:
'*  更新履歴　: Rev 11.8.6 新規作成 by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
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
	if (jMode != 4) {
		frmKensaku.hidSelMeisaiKigyoCd.value = "";
		frmKensaku.hidSelMeisaiTenpoCd.value = "";
		document.frmKensaku.hidBackflg.value = "0";
	} else {
		document.frmKensaku.hidBackflg.value = "1";
		jMode = 1
	}

	if (frmKensaku.hidNextSearchExecuteFlg.value != 1) {
        
	    <%If Trim(CStr(Session("ComType"))) = "1" Then%>
	    // 管理者ログオン時    
	        // 数値チェック
	        if (!cfValidateIsNumeric_jQueryObj($("#idFromYear"), "対象期間（年）")){return false;};

	        // 範囲チェック
	        if (!csjCheckYear()) {return false;};
	    <% End If %>

	// 本部のときのみ
		if (document.frmKensaku.hidTenpoKbn.value == 1) {
			// 店舗未選択チェックを実施
			if (!csjTenpoSelChk()){
				return false;
			}
		}
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	//asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	asjSetImgGraphDisplay(0);		// グラフボタン
	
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
