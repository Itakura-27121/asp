/*************************************************************************
 *	ファイル名		: config_shain.js
 *	機能概要		: 従業員マスタ画面のJavaScript関数定義
 *	備考			: 
 *	更新履歴		: Rev 11.5.13  新規作成 by 吉村
 *					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
 *					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
 *					: Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
 *					: Rev 12.9.04  更新後表示内容追加対応 by 佐藤
 *					: Rev 12.6.30  従業員区分、給与区分変更時警告メッセージ表示 by 田坂
 *					: Rev 14.9.8   その他タブ・研修情報枠の追加 by 藤本
'*                  : Rev 15.2.2   休憩時間1～3のdisable制御をしないように対応 by 高木
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　		: Rev 15.8.12  従業員別応援先店舗マスタ登録にてエラーとなる不具合対応 by 高木
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'*                  : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 松尾み
 ************************************************************************/
// フェイズ（agstrPhase）
var P_CON_PHASE_SEARCH	 = "0"	//検索開始
var P_CON_PHASE_SELECT	 = "1"	//検索結果表示
var P_CON_PHASE_NEW		 = "2"	//新規登録
var P_CON_PHASE_COPY	 = "4"	//複写登録
var P_CON_PHASE_RETRY	 = "5"	//更新失敗リトライ
var P_CON_PHASE_DELETE	 = "7"	//削除
var P_CON_PHASE_INSERT	 = "8"	//登録
var P_CON_PHASE_UPDATE	 = "9"	//更新
// 研修者情報の各値
var P_CON_KENSYUSYA_YES		= "1"
var P_CON_KENSYUSYA_NO		= "0"
var P_CON_KIHON_JUNKYO		= "0"
var P_CON_KOJIN_SETTEI		= "1"
var P_CON_ZAISEKI_KIKAN		= "0"
var P_CON_KINMU_NISSU		= "1"
var P_CON_KINMU_JIKAN		= "2"
var P_CON_GATUHIKBN_GATU	= "0"
var P_CON_GATUHIKBN_HI		= "1"
//企業変更時処理で使用するﾌﾗｸﾞ
var P_CON_KIGYOSELECT_CHANGED = 1
var P_CON_KIGYOINFO_INIT      = 0
// メッセージ
var MSG_TMF610_000 = "{0}もﾘｾｯﾄされますがよろしいですか？";
var MSG_TMF610_001 = "従業員情報を登録します。よろしいですか？";
var MSG_TMF610_002 = "従業員情報を更新します。よろしいですか？";
var MSG_TMF610_003 = "従業員情報を削除します。よろしいですか？";
var MSG_TMF610_004 = "休憩時間の一括設定を行いますか？";
var MSG_TMF610_005 = "超過時間は00時間15分～24時間00分の範囲で入力してください。";
var MSG_TMF610_006 = "休憩時間を入力する際は開始時間と終了時間を全て入力してください。";
var MSG_TMF610_007 = "出勤管理の場合、基本勤務時間内に休憩時間をおさめて下さい。";
var MSG_TMF610_008 = "生年月日は入社年月日より過去日付で入力して下さい。";
var MSG_TMF610_009 = "入社年月日は退社年月日より過去日付で入力して下さい。";
var MSG_TMF610_010 = "入社年月日は新店舗開始日より過去日付で入力して下さい。";
var MSG_TMF610_011 = "新店舗開始日は退社年月日より過去日付で入力して下さい。";
var MSG_TMF610_012 = "店舗,部署と新店舗,新部署が同じものは入力できません。";
var MSG_TMF610_013 = "店舗、新店舗のいずれかに自店舗を設定して下さい。";
var MSG_TMF610_014 = "新店舗を選択して下さい。";
var MSG_TMF610_015 = "新部署を選択して下さい。";
var MSG_TMF610_016 = "入社年月日は新単価開始日より過去日付で入力して下さい。";
var MSG_TMF610_017 = "新単価開始日は退社年月日より過去日付で入力して下さい。";
var MSG_TMF610_018 = "承認対象をチェックしてください。";
var MSG_TMF610_019 = "メールアドレスに使用できない文字が含まれています。";
var MSG_TMF610_020 = "メールアドレスが不正です。\n正しいメールアドレスを入力してください。";
var MSG_TMF610_021 = '従業員区分、給与区分を運用途中で変更するとデータの不整合が発生する場合があります。\n新たなコードで従業員登録を行ってください。';
var MSG_TMF610_022 = "研修者に退職年月日の設定がされています。\n退職者を研修者一覧で表示しないようにするためには\n研修者区分を 研修者でない に設定してください。"
var MSG_TMF610_023 = "研修完了日は入社年月日より未来日付で入力して下さい。"
var MSG_TMF610_024 = "研修情報（その他タブ）を確認してください"
var MSG_TMF610_025 = "研修期間の設定が正しくありません。確認して下さい。"
var MSG_TMF610_026 = "休憩時間は出退勤時間外の入力はできません。\n（※「出勤＝休憩開始」「退勤＝休憩終了」は無効です）"
var MSG_TMF610_027 = "ｼﾌﾄﾊﾟﾀｰﾝが変更されますがよろしいですか？"
var MSG_TMF610_028 = "ｼﾌﾄﾊﾟﾀｰﾝの設定（勤務設定タブ）を確認してください"
var MSG_TMF610_029 = "研修情報（その他タブ）とｼﾌﾄﾊﾟﾀｰﾝの設定（勤務設定タブ）を確認してください"
var MSG_TMF610_030 = "休憩時間の入力順が不正です"
var MSG_TMF610_031 = "休憩時間１から順に入力してください"
var MSG_TMF610_032 = "休憩時間が重複しています"
var MSG_TMF610_033 = "入社年月日は新交通費開始日より過去日付で入力して下さい。";
var MSG_TMF610_034 = "新交通費開始日は退社年月日より過去日付で入力して下さい。";


// シフトパターン
var P_CON_SHIFTPATTERN_DISPLAYSETTING		= "1"	//1:表示制御条件加味

var apDisplayTab = "Main";

//シフトパターンマスタ格納領域(JSON)
var apShiftPatternData;

//応援タブ押下判断（True：タブ押下済み、False：タブ未押下）
var apOuenTabPush = "False";

/**
 *機能概要：コマンドボタン定義
 */
$(function () {

	//--従業員検索レイヤ
	$("input[name=rdoGaikokujinYukokikanSettei]").click(function() {
		asDispYukokigenText();
	});
	
	$(".Yukokigen").change(function(){
		cfYukokigenChange();
	});

    // ○コマンド左側
    // 新規登録ボタン押下時処理
    $("#imgNew").click(function () {
        asjNew();
    });

    // 再検索ボタン押下時処理
    $("#imgSearchAgain").click(function () {
        asjSearch();
    });

    // ○コマンド右側
    // 登録ボタン押下時処理
    $("#imgInsert").click(function () {
        asjInsert();
    });

    // 更新ボタン押下時処理
    $("#imgUpdate").click(function () {
        asjUpdate();
    });

    // 削除ボタン押下時処理
    $("#imgDelete").click(function () {
        asjDelete();
    });

    // 複写登録ボタン押下時処理
    $("#imgCopy").click(function () {
        asjCopy();
    });

    // ○メイン画面のボタン
    // リセットボタン押下時処理
    $("#imgReset").click(function () {
        asjReset();
    });

    // 最終番号検索ボタン押下時処理
    $("#imgLastNumber").click(function () {
        asjLastNumber();
    });

    // ○タブ操作
    // 基本情報タブ押下時処理
    $("#tabMain").click(function () {
        asjChangeTab("Main");
    });
    
    // その他情報タブ押下時処理
    $("#tabEtc").click(function () {
		asjChangeTab("Etc");
    });

    // 勤務設定タブ押下時処理
    $("#tabWork").click(function () {
        asjChangeTab("Work");
    });

    // 勤務設定タブ押下時処理
    $("#tabOuen").click(function () {
        //勤怠基本マスタ情報を取得する（応援可能先タブの制御用）
        asOnchangeTenpo_GetKintaiKihonInfo()
        asjChangeTab("Ouen");
    });

    // ○基本情報タブ内の操作
    // 従業員区分値変更時処理
    $("#selShainKbn").change(function () {
        asjDisplayWarningMassage();
        //従業員区分or給与区分or所属店舗の編集ﾌﾗｸﾞをオンにする
        $("#hidJugyoinKihonInfoEditFlg").val("1");
        asAjax_KintaiKihonHidden(0);
    });

    // 給与区分値変更時処理
    $('input[name="selKyuyo"]:radio').click(function () {
        asjDisplayWarningMassage();
    	//表示制御処理
    	asKensyuControl();
        //従業員区分or給与区分or所属店舗の編集ﾌﾗｸﾞをオンにする
        $("#hidJugyoinKihonInfoEditFlg").val("1");
    });
    
    // 入社年月日変更時処理
    $('#txtNyusyabi > input').change(function () {
        //入社年月日の編集ﾌﾗｸﾞをオンにする
        $("#hidJugyoinNyusyabiEditFlg").val("1");
    });
    
    // 所属店舗変更時処理
    $('#selTenpo').change(function () {
    	$("#hidJugyoinKihonInfoEditFlg").val("1");
    	//勤怠基本マスタの研修情報を再取得する（引数１：確認アラートを表示させる）
    	asAjax_KintaiKihonHidden(1);
    	//労働時間警告管理設定の研修情報を再取得する
    	asAjax_WorkWarningSetteiSelect();
    	//勤怠基本マスタ情報を取得する（応援可能先タブの制御用）
    	asOnchangeTenpo_GetKintaiKihonInfo()
    	//シフトパターンリスト作成
    	asLoadShiftPattern();
    });
    
    // 新所属店舗変更時処理
    $('#selTenpo_N').change(function () {
    	//店舗・新店舗変更時の確認メッセージ表示（"以下内容を確認してください"）
    	asTabInfoKakuninAlert();
    	//シフトパターンリスト作成
    	asLoadShiftPattern();
    });

    // 所属店舗変更時処理
    $('#selOuen').change(function () {
        //勤怠基本マスタ情報を取得する（応援可能先タブの制御用）
        asOnchangeTenpo_GetKintaiKihonInfo()
    });

    // ○その他情報タブ内の操作
    
    //研修情報修正ボタン押下時
    $("#imgSyusei").click(function () {
    	$("#hidKensyusyaInfoSyuseiBtnClickedFlg").val("1");
		asjKensyusyaKubunEdit_YESNO(1);
		asjKensyukikanSetteiEdit_YESNO(1);
		asjKojinSetteiWakuEdit_YESNO(1);
		asjKensyuKikanEdit_YESNO(1);
		asjChangeKensyuKikanSettei();
    	//研修者でない：研修完了日編集可　　研修者である：研修完了編集ロック
    	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){
			asjKensyuKanryobiEdit_YESNO(0);
			asKensyuKikanSyosaiAreaDisp(1);
		}else{
			asjKensyuKanryobiEdit_YESNO(1);
			asKensyuKikanSyosaiAreaDisp(0);
		}
    	$("#imgSyusei").hide();
    });
    
    
    //研修者設定区分ラジオボタン押下時
    $("input[name=rdoKensyusyaYesNo]").click(function () {
    	//研修者でない：研修完了日編集可　　研修者である：研修完了編集ロック
    	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){
			asjKensyuKanryobiEdit_YESNO(0);
			asKensyuKikanSyosaiAreaDisp(1);
		}else{
			asjKensyuKanryobiEdit_YESNO(1);
			asKensyuKikanSyosaiAreaDisp(0);
		}
    });
    
    //勤怠基本マスタに準拠/個人設定 ラジオボタン 変更時処理
    $("input[name=rdoKensyukikanSettei]").click(function () {
    	asjChangeKensyuKikanSettei();
    });
    
    //期間種ラジオボタン押下時
    $("input[name=rdoKensyuKikan]").click(function () {
    	asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
    });
    
    //月日ラジオボタン押下時
    $("input[name=GatuhiTanni]").click(function () {
    	asjChangeidGatuhiTanni($("input[name=GatuhiTanni]:checked").val());
	});
	
	//研修期間テキスト変更時処理（末尾のラベル日付を更新）
	$("#KensyuKikan").change(function () {
		//テキストの内容をhidden値に保存
		asjRegistKensyuEditInfoToHidden();
		//在籍期間ラジオボタン選択時、かつテキストに数値が入力されてあるときのみ、末尾のラベル日付を更新
		if( $("input[name=rdoKensyuKikan]:checked").val() == P_CON_ZAISEKI_KIKAN ){
			asjReCalcKensyuKanryoYoteibi();
    	}
	});
	
	// ○勤怠設定タブ内の操作
	//ｼﾌﾄ時間（出勤時間・休憩時間）変更時
	$(".ShiftTimeSelect").change(function () {
		$("#hidFlgSyukkinTimeEdit_onShift_" + this.name.slice(-3) ).val("1");
	});
	
})


//------ ○初期化処理
/**
 *機能概要：ロード時、入力リセット時に呼び出される初期化処理
 */
function asjFormInitialize() {
var xIdx;
	if (apIsTMF611) {
		// 企業CD
		asjChangeKigyoCd(P_CON_KIGYOINFO_INIT);
	}
	// 社員CD
	$("#lblShainCd").html($("#txtShainCd").val());
	// 従業員区分
	$("#lblShainKbn").html($("#selShainKbn option:selected").text());
	// 氏名
	$("#lblShainNm").html($("#hidShainNm").val());
	
	// 社員CD(応援先店舗)
	$("#lblShainCd_Ouen").html($("#txtShainCd").val());
	// 従業員区分(応援先店舗)
	$("#lblShainKbn_Ouen").html($("#selShainKbn option:selected").text());
	// 氏名(応援先店舗)
	$("#lblShainNm_Ouen").html($("#hidShainNm").val());
	
	// 新店開始日判断
	asjCheckTenpoKaishi();
	// 新単価開始日判断
	asjCheckTankaKaishi();
    // 新交通費開始日判断
	asjCheckKotsuhiKaishi();
	
	//研修情報の設定
	asjSetKensyuInfo(1);
	
	//労働時間警告管理設定
	asAjax_WorkWarningSetteiSelect();

	//従業員別応援先店舗にて
	//checkboxのdisabled制御
	asSetDisable_OuenTenpo();
	
	//更新後表示内容のクッキー取得
	asjGetCookie();
	//シフトパターン初期値リセット
	for (xIdx = 0; xIdx < apstrWeekdayIdList.length; xIdx++) {
		$("#selShiftPattern_" + apstrWeekdayIdList[xIdx] + "_InitFlag").val("true");
	}
	//シフトパターンリスト作成
	asLoadShiftPattern();
	
	//店舗名表示部（ラベル）初期化
	asTenpoLblDispInit();

}

//------ ○従業員検索画面
/**
 *機能概要：表示条件下部の表示制御
 */
function asDispYukokigenText() {
	switch($("input[name=rdoGaikokujinYukokikanSettei]:checked").val()){
	case "0":
		$("#txtYukokigen_Year").attr("disabled","disabled");
		$("#txtYukokigen_Month").attr("disabled","disabled");
		$("#txtYukokigen_Day").attr("disabled","disabled");
		$("#imgCalenderYukokigen").hide();
		break;
	case "1":
		$("#txtYukokigen_Year").attr("disabled","disabled");
		$("#txtYukokigen_Month").attr("disabled","disabled");
		$("#txtYukokigen_Day").attr("disabled","disabled");
		$("#imgCalenderYukokigen").hide();
		break;
	case "2":
		$("#txtYukokigen_Year").attr("disabled","");
		$("#txtYukokigen_Month").attr("disabled","");
		$("#txtYukokigen_Day").attr("disabled","");
		$("#imgCalenderYukokigen").show();
		break;
	}
}


function cfYukokigenChange() {
	cfSetWeekdayName_ById("txtYukokigen_Year","txtYukokigen_Month","txtYukokigen_Day","Yukokigen_Weekname");
}

//------ ○コマンド左側
/**
 *機能概要：新規登録処理呼び出し
 */
function asjNew() {
	frmMain.hidPhase.value = P_CON_PHASE_NEW;
	
	frmMain.submit();
	return true;
}

/**
 *機能概要：再検索処理呼び出し
 */
function asjSearch() {
	frmMain.hidPhase.value = P_CON_PHASE_SEARCH;
	
// --- add sta Rev 11.9.6 by y.ikematsu ---
	// 再検索実行時、ﾌﾗｸﾞを設定
	frmMain.hidSearchClickFlg.value = "1";
// --- add end Rev 11.9.6 by y.ikematsu ---
	
	frmMain.submit();
	return true;
}


//------ ○コマンド右側

/**
 *機能概要：登録処理呼び出し
 */
function asjInsert() {
	// 従業員設定画面の入力内容チェック
	if (!asjCheckInput("Main")) {
		return;
	}
	// その他画面の入力内容チェック
	if (!asjCheckInput("Etc")) {
		return;
	}
	// 勤務設定画面の入力内容チェック
	if (!asjCheckInput("Work")) {
		return;
	}
	// 従業員設定画面＆勤務設定画面の相関チェック
	if (!asjCheckShuttaikin()) {
		return;
	}
	//研修者に退職年月日の設定がされています。
	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == "1" &&  $("#hidTaisyabi").val() != "" && $("#KensyuKihonInfoExist").val() == "1" ){
		if(!confirm(MSG_TMF610_022) ){
			return;
		}
	}
    //応援交通費チェック
	var jIdx;
	if (!document.frmMain.chkAllTenpoOuen.checked) {
	    for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++) {
	        if (document.frmMain.chkTenpoOuen[jIdx].checked) {
	            if (frmMain.txtOuenKotsuhi[jIdx].value == '') { frmMain.txtOuenKotsuhi[jIdx].value = 0; }
	            if (csFuncToHankaku(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	            if (csFuncIsNumeric2(frmMain.txtOuenKotsuhi[jIdx], 5, 0) == false) { return false; }
	            if (cfValidateMinus(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	        }
	    }
	}

    //従業員情報を登録します。よろしいですか？
	if (!confirm(MSG_TMF610_001)) {
		return;
	}
	
	//登録処理呼び出し
	asjSetHidden();
	
	//「更新後従業員検索結果へ」を選択時
	if ($("input[name=rdoKoshinDisp]:checked").val() == "0") {
		frmMain.hidSearchClickFlg.value = 1;
		frmMain.hidSearchExecFlg.value = 1; //検索実行を一度もしてなくても、検索結果画面を表示させる
	}
	
	asjSetCookie();	
	
	//研修者情報枠の登録のため、ロックを外す
	asjUseOrLockKensyuKikan("1");
	asjUseOrLockKensyuKikanSettei("1");
	
	frmMain.hidPhase.value = P_CON_PHASE_INSERT;
	frmMain.submit();
	return true;
}

/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
	// 従業員設定画面の入力内容チェック
	if (!asjCheckInput("Main")) {
		return;
	}
	// その他設定画面の入力内容チェック
	if (!asjCheckInput("Etc")) {
		return;
	}
	// 勤務設定画面の入力内容チェック
	if (!asjCheckInput("Work")) {
		return;
	}
	// 従業員設定画面＆勤務設定画面の相関チェック
	if (!asjCheckShuttaikin()) {
		return;
	}
	//研修者に退職年月日の設定がされています。
	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == "1" &&  $("#hidTaisyabi").val() != "" && $("#KensyuKihonInfoExist").val() == "1"){
		if(!confirm(MSG_TMF610_022) ){
			return;
		}
	}
    //応援交通費チェック
	var jIdx;
	if (!document.frmMain.chkAllTenpoOuen.checked) {
	    for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++) {
	        if (document.frmMain.chkTenpoOuen[jIdx].checked) {
	            if (frmMain.txtOuenKotsuhi[jIdx].value == '') { frmMain.txtOuenKotsuhi[jIdx].value = 0; }
	            if (csFuncToHankaku(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	            if (csFuncIsNumeric2(frmMain.txtOuenKotsuhi[jIdx], 5, 0) == false) { return false; }
	            if (cfValidateMinus(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	        }
	    }
	}
	$("#hidOuenTabPush").val(apOuenTabPush);

    //従業員情報を更新します。よろしいですか？
	if (!confirm(MSG_TMF610_002)) {
		return;
	}
	//更新処理呼び出し
	asjSetHidden();
	
	//「更新後従業員検索結果へ」を選択時
	if ($("input[name=rdoKoshinDisp]:checked").val() == "0") {
		frmMain.hidSearchClickFlg.value = 1;
	}
	
	asjSetCookie();
	
	//研修者情報枠の登録のため、ロックを外す
	asjUseOrLockKensyuKikan("1");
	asjUseOrLockKensyuKikanSettei("1");

	frmMain.hidPhase.value = P_CON_PHASE_UPDATE;
	frmMain.submit();
	return true;
}


/**
 *機能概要：削除処理呼び出し
 */
function asjDelete() {
	//従業員情報を削除します。よろしいですか？
	if (!confirm(MSG_TMF610_003)) {
		return;
	}
	
	//「更新後従業員検索結果へ」を選択時
	if ($("input[name=rdoKoshinDisp]:checked").val() == "0") {
		frmMain.hidSearchClickFlg.value = 1;
	}
	
	asjSetCookie();	
	
	//削除処理呼び出し
	frmMain.hidPhase.value = P_CON_PHASE_DELETE;
	frmMain.submit();
	return true;
}

/**
 *機能概要：複写登録び出し
 */
function asjCopy() {
	frmMain.hidPhase.value = P_CON_PHASE_COPY;
	//年月・時分などをhidden値へ設定
	asjSetHidden();
	//研修者準拠が出来ない場合に強制的に個人設定になっているものをもとに戻す
	if( afJunkyoTaisyoDataNone() ){
		$("input[name=rdoKensyukikanSettei]").val([P_CON_KIHON_JUNKYO]);
	}
	frmMain.submit();
	return true;
}


//------ ○メイン画面のボタン

/**
 *機能概要：入力リセット
 */
function asjReset() {
var xConfirm;
	if (apDisplayTab == "Main") {
		//勤務設定情報・応援可能先店舗情報もﾘｾｯﾄされますがよろしいですか？
		xConfirm = MSG_TMF610_000.replace("{0}", "その他情報・勤務設定情報・応援可能先店舗情報");
	} else if (apDisplayTab == "Etc" ) {
		//従業員情報・勤務設定情報もﾘｾｯﾄされますがよろしいですか？
		xConfirm = MSG_TMF610_000.replace("{0}", "従業員情報・勤務設定情報・応援可能先店舗情報");
	} else if (apDisplayTab == "Work") {
		//従業員情報・応援可能先店舗情報もﾘｾｯﾄされますがよろしいですか？
		xConfirm = MSG_TMF610_000.replace("{0}", "従業員情報・その他情報・応援可能先店舗情報");
	} else {
		//従業員情報・その他情報・勤務設定情報もﾘｾｯﾄされますがよろしいですか？
		xConfirm = MSG_TMF610_000.replace("{0}", "従業員情報・その他情報・勤務設定情報");
	}
	if (!confirm(xConfirm)) {
		return;
	}
	frmMain.reset();
	$("#selRodoJikanKeikokuKubun").val($("#hidRodoJikanKeikokuKubun_InitValue").val());
	asAjax_KintaiKihonHidden(0);
	asjFormInitialize();
	if (apDisplayTab != "Main") {
		asjChangeTab("Main");
	}
}

/**
 *機能概要：最終番号検索処理呼び出し
 */
function asjLastNumber() {
	// 擬似ポップアップ表示
	cfOpenPopup("divLastNumberArea");
	$("#selLastNumberTenpo0").focus();
}

//------ ○タブ操作

/**
 *機能概要：タブ切り替え
 *
 * @param xKey "Main" or "Work" or "Ouen"
 */
function asjChangeTab(xKey) {
	// 表示画面の入力内容チェック
	if (!asjCheckInput(apDisplayTab)) {
		return;
	}
	if (!asjTabMoveCheck(xKey)){
		return;
	}
	apDisplayTab = xKey;
	$(".tbl_Tab").toggle(false);
	$(".cell_tab").removeClass("cell_tab_on, cell_tab_off");
	$(".cell_tab").addClass("cell_tab_off");
	$("#tbl" + xKey).toggle(true);
	$("#cell" + xKey).removeClass("cell_tab_off");
	$("#cell" + xKey).addClass("cell_tab_on");

    // 応援可否チェックDisable制御
	if (xKey == "Ouen") {
	    asSetDisabled_OuenTranseCost();
	    apOuenTabPush = "True";
    }
}


//------ ○基本情報画面

/**
 *機能概要：企業名変更時の処理
 */
function asjChangeKigyoCd(ChangeType) {
    var xIdx;
    var xNewFlg = 0;
    if (frmMain.selKigyo != undefined) {
        if ($("#hidIsCopy").val() == "1") {
            //複写
            csChgSecondListValue(frmMain.selTenpo, frmMain.selKigyo.selectedIndex, $("#hidDefaultTenpo").val(), false, false, valTenpo, txtTenpo, cntTenpo);
            csChgSecondListValue(frmMain.selBusyo, frmMain.selKigyo.selectedIndex, $("#hidDefaultBusyo").val(), false, false, valBusyo, txtBusyo, cntBusyo);
            csChgSecondListValue(frmMain.selTenpo_N, frmMain.selKigyo.selectedIndex, $("#hidDefaultTenpo_N").val(), false, false, valTenpo_N, txtTenpo_N, cntTenpo_N);
            csChgSecondListValue(frmMain.selBusyo_N, frmMain.selKigyo.selectedIndex, $("#hidDefaultBusyo_N").val(), false, false, valBusyo_N, txtBusyo_N, cntBusyo_N);
            csChgSecondListValue(frmMain.selKanriKubun, frmMain.selKigyo.selectedIndex, $("#hidDefaultKanriKubun").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun2, frmMain.selKigyo.selectedIndex, $("#hidDefaultKanriKubun2").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun3, frmMain.selKigyo.selectedIndex, $("#hidDefaultKanriKubun3").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
        } else {
            //新規
            xNewFlg = 1;
            csChgSecondListValue(frmMain.selTenpo, frmMain.selKigyo.selectedIndex, null, false, false, valTenpo, txtTenpo, cntTenpo);
            csChgSecondListValue(frmMain.selBusyo, frmMain.selKigyo.selectedIndex, null, false, false, valBusyo, txtBusyo, cntBusyo);
            csChgSecondListValue(frmMain.selTenpo_N, frmMain.selKigyo.selectedIndex, null, false, false, valTenpo_N, txtTenpo_N, cntTenpo_N);
            csChgSecondListValue(frmMain.selBusyo_N, frmMain.selKigyo.selectedIndex, null, false, false, valBusyo_N, txtBusyo_N, cntBusyo_N);
            csChgSecondListValue(frmMain.selKanriKubun, frmMain.selKigyo.selectedIndex, null, false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun2, frmMain.selKigyo.selectedIndex, null, false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun3, frmMain.selKigyo.selectedIndex, null, false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
        }

        //応援先店舗の表示非表示処理
        $('.trFcOwner').hide();
        $('.trFcOwner_' + frmMain.selKigyo.value).show();
    } else {
        if (apIsTMF611) {
            csChgSecondListValue(frmMain.selTenpo, 0, $("#hidDefaultTenpo").val(), false, false, valTenpo, txtTenpo, cntTenpo);
            csChgSecondListValue(frmMain.selBusyo, 0, $("#hidDefaultBusyo").val(), false, false, valBusyo, txtBusyo, cntBusyo);
            csChgSecondListValue(frmMain.selTenpo_N, 0, $("#hidDefaultTenpo_N").val(), false, false, valTenpo_N, txtTenpo_N, cntTenpo_N);
            csChgSecondListValue(frmMain.selBusyo_N, 0, $("#hidDefaultBusyo_N").val(), false, false, valBusyo_N, txtBusyo_N, cntBusyo_N);
            csChgSecondListValue(frmMain.selKanriKubun, 0, $("#hidDefaultKanriKubun").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun2, 0, $("#hidDefaultKanriKubun2").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
            csChgSecondListValue(frmMain.selKanriKubun3, 0, $("#hidDefaultKanriKubun3").val(), false, false, valKanriKbn, txtKanriKbn, cntKanriKbn);
        }
    }
    $("#hidJugyoinKihonInfoEditFlg").val("1");
    asLoadShiftPattern();
    if (ChangeType == P_CON_KIGYOSELECT_CHANGED && xNewFlg == 0) {
        //企業名変更時→引数１：確認アラート表示
        asAjax_KintaiKihonHidden(1);
    } else {
        //企業名変更以外（初期化時）→引数０：確認アラートは表示させない
        asAjax_KintaiKihonHidden(0);
    }
    asAjax_WorkWarningSetteiSelect();
    //店舗名表示部（ラベル）初期化
    asTenpoLblDispInit();

    //企業変更時は、あわせて部署も再読み込みを行う
    if (ChangeType == P_CON_KIGYOSELECT_CHANGED) {
        afLoadSelect_selBusyo();
    }
}

/**
 *機能概要：新店開始日の日付妥当性判断と新店舗/新部署の操作可否制御とｼﾌﾄﾊﾟﾀｰﾝﾘｽﾄの変更
 */
function asjCheckTenpoKaishi() {
	var xYear  = $("#txtTenpoKaishi_Year").val();
	var xMonth = $("#txtTenpoKaishi_Month").val();
	var xDay   = $("#txtTenpoKaishi_Day").val();
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var xDisabled = false;
	if (xYear=='') {
		xDisabled = true;
	}
	if (xMonth - 1 != xDate.getMonth()){
		xDisabled = true;
	}
	if (xDisabled) {
		$("#selTenpo_N").attr("disabled", "disabled");
		$("#selBusyo_N").attr("disabled", "disabled");
	} else {
		$("#selTenpo_N").removeAttr("disabled");
		$("#selBusyo_N").removeAttr("disabled");
	}
	asLoadShiftPattern();
}

/**
 *機能概要：新店開始日の日付妥当性判断と新店舗/新部署の操作可否制御
 */
function asjCheckTankaKaishi() {

	var xYear  = $("#txtTankaKaishi_Year").val();
	var xMonth = $("#txtTankaKaishi_Month").val();
	var xDay   = $("#txtTankaKaishi_Day").val();
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var xDisabled = false;
	if (xYear=='') {
		xDisabled = true;
	}
	if (xMonth - 1 != xDate.getMonth()){
		xDisabled = true;
	}
	if (xDisabled) {
		$("#hidKihonTanka_N").attr("disabled", "disabled");
		$("#hidTanka1_N").attr("disabled", "disabled");
		$("#hidTanka2_N").attr("disabled", "disabled");
		$("#hidTanka3_N").attr("disabled", "disabled");
		$("#hidTanka4_N").attr("disabled", "disabled");
		$("#hidUpKbn_N").attr("disabled", "disabled");
		$("#hidDaily_N").attr("disabled", "disabled");
		$("#hidGekkyu_N").attr("disabled", "disabled");
	} else {
		$("#hidKihonTanka_N").removeAttr("disabled");
		$("#hidTanka1_N").removeAttr("disabled");
		$("#hidTanka2_N").removeAttr("disabled");
		$("#hidTanka3_N").removeAttr("disabled");
		$("#hidTanka4_N").removeAttr("disabled");
		$("#hidUpKbn_N").removeAttr("disabled");
		$("#hidDaily_N").removeAttr("disabled");
		$("#hidGekkyu_N").removeAttr("disabled");
	}
}
/**
 *機能概要：新交通費開始日の日付妥当性判断と新交通費の操作可否制御
 */
function asjCheckKotsuhiKaishi() {

    var xYear = $("#txtKotsuhiKaishi_Year").val();
    var xMonth = $("#txtKotsuhiKaishi_Month").val();
    var xDay = $("#txtKotsuhiKaishi_Day").val();

    var xDate = new Date(xYear, xMonth - 1, xDay);

    var xDisabled = false;
    if (xYear == '') {
        xDisabled = true;
    }

    if (xMonth - 1 != xDate.getMonth()) {
        xDisabled = true;
    }

    if (xDisabled) {
        $("#hidKoutsuhi_N").attr("disabled", "disabled");
    } else {
        $("#hidKoutsuhi_N").removeAttr("disabled");
    }
}


/**
 *機能概要：店舗・新店舗変更時にメッセージを表示
 */
function asTabInfoKakuninAlert(){
	var xMessage = "以下内容を確認してください\n";
	var xMsgCnt = 0;
	if( asTabInfoKakuninAlert_Etc() ){
		xMessage = xMessage + "・研修情報（その他情報）\n";
		xMsgCnt++;
	}
	if( $("#selRodoJikanKeikokuKubun").val()-0 >= 0 ){
		xMessage = xMessage + "・労働時間警告管理設定（その他情報）\n"
		xMsgCnt++;
	}
	if( asTabInfoKakuninAlert_Work() ){
		xMessage = xMessage + "・シフトパターンの設定（勤務設定） \n";
		xMsgCnt++;
	}
	if( xMsgCnt > 0 ){
		alert(xMessage);
	}
}


/**
 *機能概要：店舗・新店舗変更時に店舗名表示部（ラベル）初期化
 */
function asTenpoLblDispInit(){
	$('#lblTenpoName').html($('#selTenpo option:selected').text());
	if( $("#selTenpo_N").attr("disabled") == false){
		$('#lblTenpoName_N').html($('#selTenpo_N option:selected').text());
	}else{
		$('#lblTenpoName_N').html("");
	}
}

/**
 *機能概要：店舗・新店舗変更時の研修情報確認アラートを出すかどうかを返す
 */
function asTabInfoKakuninAlert_Etc(){
	var xNewTenpoDate = new Date($("#txtTenpoKaishi_Year").val() + "/" + $("#txtTenpoKaishi_Month").val() + "/" + $("#txtTenpoKaishi_Day").val());
	var xNowDate = new Date();
	//条件(その他タブ)：研修者である＆
	//        勤怠基本マスタ研修情報の存在（＝赤文字警告以外）＆
	//            旧店舗＜＞新店舗
	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){
		if( $("#KensyuKihonInfoExist").val() == "1" ){
				return true;
		}
	}
	//条件：研修情報使用 可・不可が変わったとき
	if( $("#BfrKensyuKihonInfoExist").val() != $("#KensyuKihonInfoExist").val() ){
		$("#BfrKensyuKihonInfoExist").val($("#KensyuKihonInfoExist").val());
		return true;
	}
	
	return false;
}

/**
 *機能概要：店舗・新店舗変更時の勤務設定タブ確認アラートを出すかどうかを返す
 */
function asTabInfoKakuninAlert_Work(){
	var weekname = new Array("Sun", "Mon","Tue","Wed", "Thu","Fri","Sat","Syu");
	var xIdx;
    for (xIdx = 0; xIdx < weekname.length ; xIdx++) {
        if( $("#selShiftPattern_" + weekname[xIdx]).val() != "-1" ){
        	return true;
        }
    }
	return false;	
}



//************************************************************************
//	関数名			: asjDisplayWarningMassage
//	機能概要		: 警告メッセージ表示
//	引数			: 無し
//	備考			:
//	更新履歴		: Rev 13.06.30 新規作成 by 田坂
//************************************************************************
function asjDisplayWarningMassage() {

    // 更新モード時のみ警告メッセージ表示
    if ($("#imgUpdate").is(':visible')) {
        alert(MSG_TMF610_021);
    }
}



//------ ○その他情報画面

/**
 *機能概要：研修情報のセット（その他情報タブ）
 */
function asjSetKensyuInfo(ValueInitializeFlg){
	var strJugyoinKubun;
	var strNyusyabi = $("#txtNyusyabi_Year").val() + "/" + ("0" + $("#txtNyusyabi_Month").val()).slice(-2) + "/" + ("0" + $("#txtNyusyabi_Day").val()).slice(-2);
	var dateKensyuSyuryobi = new Date(strNyusyabi);
	var strKensyuSyuryobi;
	
	//初期値の設定
	if( ValueInitializeFlg == 1 ){
			//:研修者区分
		$("input[name=rdoKensyusyaYesNo]").val([$("#hidRdoKensyusyaYesNo_FromSyainM").val()]);
			//:研修完了日
		if( $("#hiddateKensyuKanryoDate_FromSyainM").val() != "9999/99/99" ){
				//::年
			$("#dateKensyuKanryoDate_Y").val($("#hiddateKensyuKanryoDate_FromSyainM").val().slice(0,4));
				//::月
			$("#dateKensyuKanryoDate_M").val($("#hiddateKensyuKanryoDate_FromSyainM").val().slice(5,7));
				//::日
			$("#dateKensyuKanryoDate_D").val($("#hiddateKensyuKanryoDate_FromSyainM").val().slice(8,10));
		}else{
				//::年
			$("#dateKensyuKanryoDate_Y").val("");
				//::月
			$("#dateKensyuKanryoDate_M").val("");
				//::日
			$("#dateKensyuKanryoDate_D").val("");
		}
			//:研修期間設定
		$("input[name=rdoKensyukikanSettei]").val([$("#hidRdoKensyukikanSettei_FromSyainM").val()]);
			//:研修期間区分
		$("input[name=rdoKensyuKikan]").val([$("#hidRdoKensyukikanKubun_FromSyainM").val()]);
			//:月日区分
		$("input[name=GatuhiTanni]").val([$("#hidRdoKensyukikanGatuhiTanni_FromSyainM").val()]);
			//:研修期間
		$("#KensyuKikan").val($("#hidRdoKensyukikan_FromSyainM").val());
	}
	
	//基本マスタのデータが存在したら、それをもとに研修完了日を計算
	if( $("#KensyuKihonInfoExist").val() - 0 == 1){
		asKensyuInfoDisp(1);
		asjCalcKensyuYoteiKanryo_FromKihonM();
	}else{
		asKensyuInfoDisp(0);
	}
	
	//研修修正ボタンの表示・非表示の設定
	$("#imgSyusei").hide();
	if( $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "0" ){
		if( $("#KensyuKihonInfoExist").val() - 0 == 1){
			if(  $("#hidRdoKensyusyaYesNo_FromSyainM").val() == "1" ){
				$("#imgSyusei").show();
			}else if( $("#hiddateKensyuKanryoDate_FromSyainM").val() != "" && $("#hiddateKensyuKanryoDate_FromSyainM").val() < "9999/99/99"){
				$("#imgSyusei").show();
			}else{
				//画像ボタン押下ﾌﾗｸﾞを立てておく
				$("#hidKensyusyaInfoSyuseiBtnClickedFlg").val("1");
			}
		}else{
			$("#hidKensyusyaInfoSyuseiBtnClickedFlg").val("1");
		}
	}
	//画像が非表示になったら、クリックされた時の処理を行っておく
	if( $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "1" ){
		asjKensyusyaKubunEdit_YESNO(1);
		asjKensyukikanSetteiEdit_YESNO(1);
		asjKojinSetteiWakuEdit_YESNO(1);
		asjKensyuKikanEdit_YESNO(1);
	}
	//研修期間テキストの初期値に０がセットされていたら、空白に戻す
	if( $("#KensyuKikan").val() == "0" ){
		$("#KensyuKikan").val("");
	}
	asjRegistKensyuEditInfoToHidden(); //研修textの保存領域初期化
	asjChangeKensyuKikanSettei();
	//研修完了日編集可・不可の設定
    if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){
		asjKensyuKanryobiEdit_YESNO(0);
		asKensyuKikanSyosaiAreaDisp(1);
	}else{
		asjKensyuKanryobiEdit_YESNO(1);
		asKensyuKikanSyosaiAreaDisp(0);
	}
	asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
	
	//表示制御処理
   	asKensyuControl();
}


/**
 *機能概要：研修者の表示制御
 */
function asKensyuControl() {
		//基本マスタのデータが存在したら、それをもとに研修完了日を再計算
		if( $("#hidKensyukikan_FromKihonM_" + afStrJugyoinKubunMei()).val() != "" ){
			asjCalcKensyuYoteiKanryo_FromKihonM();
		}
		//研修枠のラジオボタンの使用制限
		asjKensyuRdoLockControl();
		
		//末尾部分の研修終了予定の再計算をする(研修期間ラジオボタン押下イベントで対応)
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
			
		//従業員区分or給与区分or所属店舗の編集ﾌﾗｸﾞを切る
		$("#hidJugyoinKihonInfoEditFlg").val("0");
		//入社日の編集ﾌﾗｸﾞを切る
		$("#hidJugyoinNyusyabiEditFlg").val("0");
}


/**
 *機能概要：研修情報の表示・非表示
 *更新履歴: Rev 14.9.9 新規追加イベント by 藤本
 */
function asKensyuInfoDisp(DispFlg){
	if( DispFlg == 1 ){
		$("#KensyuKihonInfoExist_No").hide();
		$("#KensyuKihonInfoExist_Yes").show();
	}else{
		$("#KensyuKihonInfoExist_Yes").hide();
		$("#KensyuKihonInfoExist_No").show();
	}
}


/**
 *機能概要：研修情報hidden部分へ、現在の入力情報を保存
 *更新履歴: Rev 14.9.9 新規追加イベント by 藤本
 */
 
function asjRegistKensyuEditInfoToHidden() {
	switch( $("input[name=rdoKensyuKikan]:checked").val() ){
	case P_CON_ZAISEKI_KIKAN:
		switch( $("input[name=GatuhiTanni]:checked").val() ){
		case P_CON_GATUHIKBN_GATU:
			$("#hidKensyuKikan_1").val($("#KensyuKikan").val());
			break;
		case P_CON_GATUHIKBN_HI:
			$("#hidKensyuKikan_2").val($("#KensyuKikan").val());
			break;
		}
		break;
	case P_CON_KINMU_NISSU:
		$("#hidKensyuKikan_3").val($("#KensyuKikan").val());
		break;
	case P_CON_KINMU_JIKAN:
		$("#hidKensyuKikan_4").val($("#KensyuKikan").val());
		break;
	}
}


/**
 *機能概要：(勤怠基本マスタに準拠)研修予定完了日の計算・表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjCalcKensyuYoteiKanryo_FromKihonM() {
	var strJugyoinKubun;
	var strNyusyabi = $("#txtNyusyabi_Year").val() + "/" + ("0" + $("#txtNyusyabi_Month").val()).slice(-2) + "/" + ("0" + $("#txtNyusyabi_Day").val()).slice(-2);
	var dateKensyuSyuryobi = new Date(strNyusyabi);
	var strKensyuSyuryobi;
	
	strJugyoinKubun = afStrJugyoinKubunMei();//従業員区分名を取得

	if( $("#hidRdoKensyukikanKubun_FromKihonM_" + strJugyoinKubun).val() == P_CON_ZAISEKI_KIKAN ){
		//勤怠基本データより、在籍期間計算での研修終了日の計算
			$("#KensyuKikanKubunLabel").text("在籍期間");
			if( $("#hidRdoKensyukikanGatuhiTanni_FromKihonM_" + strJugyoinKubun).val() == P_CON_GATUHIKBN_GATU ){
				//月単位
				dateKensyuSyuryobi.setMonth(dateKensyuSyuryobi.getMonth() + ($("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val()-0));
				dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() - 1);
				strKensyuSyuryobi = dateKensyuSyuryobi.getFullYear() + "/" + ("0" + (dateKensyuSyuryobi.getMonth()-0 + 1)).slice(-2) + "/" + ("0" + dateKensyuSyuryobi.getDate()).slice(-2);
				$("#KensyuKikanLabel_Kihon").text("入社日(" + strNyusyabi + ")より" + $("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val() + "ヶ月[" + strKensyuSyuryobi + "まで]");
			}else{
				//日単位
				dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() + ($("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val()-0));
				dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() - 1);
				strKensyuSyuryobi = dateKensyuSyuryobi.getFullYear() + "/" + ("0"+(dateKensyuSyuryobi.getMonth()-0 + 1)).slice(-2) + "/" + ("0"+dateKensyuSyuryobi.getDate()).slice(-2);
				$("#KensyuKikanLabel_Kihon").text("入社日(" + strNyusyabi + ")より" + $("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val() + "日[" + strKensyuSyuryobi + "まで]");
			}
	}else if( $("#hidRdoKensyukikanKubun_FromKihonM_" + strJugyoinKubun).val() == P_CON_KINMU_NISSU ){
			//勤怠基本データより、勤務日数計算での研修終了日の計算
			dateKensyuSyuryobi.setMonth(dateKensyuSyuryobi.getMonth() + ($("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val()-0));
			dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() - 1);
			strKensyuSyuryobi = dateKensyuSyuryobi.getFullYear() + "/" + ("0"+(dateKensyuSyuryobi.getMonth()-0 + 1)).slice(-2) + "/" + ("0"+ dateKensyuSyuryobi.getDate()).slice(-2);
			$("#KensyuKikanKubunLabel").text("勤務日数");
			$("#KensyuKikanLabel_Kihon").text($("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val() + "日（実労働日数）");
	}else{
		$("#KensyuKikanKubunLabel").text("勤務時間");
		$("#KensyuKikanLabel_Kihon").text($("#hidKensyukikan_FromKihonM_" + strJugyoinKubun).val() + "時間（実労働時間）");
	}
	$("td[name=KensyuKikan_noExist]").hide();
	$("td[name=KensyuKikan_Exist]").show();
}


/**
 *機能概要：給与情報と従業員区分（基本情報タブ）より、研修者情報のラジオボタンの使用制限を行う
 *更新履歴: Rev 14.9.12 新規追加イベント by 藤本
 */
function asjKensyuRdoLockControl(){
	//基本マスタに研修情報が登録されていて、なおかつ、従業員区分・給与区分・所属店舗について変更があること
	if( $("#KensyuKihonInfoExist").val() == "1" ){
		if( $("#hidKensyukikan_FromKihonM_" + afStrJugyoinKubunMei()).val() != "" ){	//勤怠基本マスタ研修情報の該当社員区分の設定あり
			if( $("input[name=selKyuyo]:checked").val() == "0" ){		//現在選択されている給与区分：月給者
				if( $("#hidRdoKensyukikanKubun_FromKihonM_" + afStrJugyoinKubunMei()).val() != P_CON_ZAISEKI_KIKAN ){
					//勤怠基本マスタ研修情報の該当社員区分の設定が、在籍期間以外
					asjKensyuRdoLock(2);
					if( afJunkyoTaisyoDataNone() ){
						//基本マスタに準拠できませんの表示
						$("#KihonJunkyoWaku").show();
						$("#KojinSetteiWaku").hide();
						$("td[name=KensyuKikan_Exist]").hide();
						$("#KojinSetteiWaku_noedit").hide();
						$("td[name=KensyuKikan_noExist]").show();
						$("#KensyuKikanLabel").attr("rowspan", "2");
					}
				}else{
					//勤怠基本マスタ研修情報の該当社員区分の設定が、在籍期間
					asjKensyuRdoLock(1);
				}
			}else{
				asjKensyuRdoLock(0);
			}
		}else{
		//勤怠基本マスタ研修情報の該当社員区分の設定なし
			if(  $("input[name=selKyuyo]:checked").val() == "0" ){
				asjKensyuRdoLock(2);	//月給者の場合は、全ロック
			}else{
				asjKensyuRdoLock(3);	//日給時給の場合は、準拠/個人ラジオボタンだけロック
			}
			if( afJunkyoTaisyoDataNone()){
				//基本マスタに準拠できませんの表示
				$("#KihonJunkyoWaku").show();
				$("#KojinSetteiWaku").hide();
				$("td[name=KensyuKikan_Exist]").hide();
				$("#KojinSetteiWaku_noedit").hide();
				$("td[name=KensyuKikan_noExist]").show();
				$("#KensyuKikanLabel").attr("rowspan", "2");
			}
		}
	}
}


/**
 *機能概要：勤怠基本マスタに準拠できない不正パターンかどうかを返す
 */
function afJunkyoTaisyoDataNone(){
	if( $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "0" ){
		if( $("input[name=rdoKensyukikanSettei]:checked").val() == P_CON_KOJIN_SETTEI ){
			if( $("#KensyuKikan").val() == "" ){
				if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES){
					return true;
				}
			}
		}
	}
	return false;
}

/**
 *機能概要：各ラジオボタンのロック制御（ロック・復元）を行う
 *引数    : LockFlg  →   2:研修ラジオボタン全ロック　(上下ロック)
 *                        1:研修期間設定区分ラジオボタンのみロック,他は復元(上解除・下ロック)
 *                        3:研修期間区分ラジオボタンのみロック，他は復元(上ロック・下解除)
 *                        0:全復元(上下解除)
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKensyuRdoLock( LockFlg ){
	if( LockFlg == 2 ){
		//個人設定にして、イベント処理を通し、ロック
		$("input[name=rdoKensyukikanSettei]").val(['1']);
		asjChangeKensyuKikanSettei();
		asjUseOrLockKensyuKikanSettei("0");
		$("#rdoKensyukikanSettei_kojin").attr("disabled",""); //個人設定のみ活性
		//在籍期間にして、イベント処理を通し、ロック
		$("input[name=rdoKensyuKikan]").val(['0']);
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
		asjUseOrLockKensyuKikan("0");
		$("#rdoKensyuKikan_0").attr("disabled",""); //在籍期間のみ活性
	}else if( LockFlg == 1 ){
		//準拠or個人設定ラジオボタンのロックは解除し、復元
		asjUseOrLockKensyuKikanSettei("1");
		$("input[name=rdoKensyukikanSettei]").val([$("#hidRdoKensyukikanSettei_FromSyainM").val()]);
		asjChangeKensyuKikanSettei();
		//在籍期間にして、イベント処理を通し、ロック
		$("input[name=rdoKensyuKikan]").val(['0']);
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
		asjUseOrLockKensyuKikan("0");
		$("#rdoKensyuKikan_0").attr("disabled",""); //在籍期間のみ活性
	}else if( LockFlg == 0){
		//ロックを外す
		asjUseOrLockKensyuKikan("1");
		asjUseOrLockKensyuKikanSettei("1");
		if( $("#KensyuKikan").val() == "" ){
			//社員マスタの研修期間設定区分で、初期化
			$("input[name=rdoKensyukikanSettei]").val([$("#hidRdoKensyukikanSettei_FromSyainM").val()]);
			//社員マスタの研修期間区分で初期化
			$("input[name=rdoKensyuKikan]").val([$("#hidRdoKensyukikanKubun_FromSyainM").val()]);
		}
		//イベント処理を通す
		asjChangeKensyuKikanSettei();
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
	}else{	//LockFlg=3の場合
		//個人設定にして、イベント処理を通し、ロック
		$("input[name=rdoKensyukikanSettei]").val(['1']);
		asjChangeKensyuKikanSettei();
		asjUseOrLockKensyuKikanSettei("0");
		$("#rdoKensyukikanSettei_kojin").attr("disabled",""); //個人設定のみ活性
		//在籍期間など下のラジオボタンのロックは解除し、復元
		asjUseOrLockKensyuKikan("1");
		$("input[name=rdoKensyuKikan]").val([$("#hidRdoKensyukikanKubun_FromSyainM").val()]);
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
	}
	
	//研修期間部（研修情報の詳細）を表示するかどうかの判断
	if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){ 
		asKensyuKikanSyosaiAreaDisp(1);
	}else{
		asKensyuKikanSyosaiAreaDisp(0);
	}
	//｢研修修正ボタン」が押された状態かどうかを判別し、研修情報の編集可か編集不可かを切り替える
	if( $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "1" ){
		asjKensyusyaKubunEdit_YESNO(1);
		asjKensyukikanSetteiEdit_YESNO(1);
		asjKojinSetteiWakuEdit_YESNO(1);
		asjKensyuKikanEdit_YESNO(1);
	}else{
		asjKensyusyaKubunEdit_YESNO(0);
		asjKensyukikanSetteiEdit_YESNO(0);
		asjKojinSetteiWakuEdit_YESNO(0);
		asjKensyuKikanEdit_YESNO(0);
	}
}


/**
 *機能概要：研修者区分のラジオボタン（編集可）・研修者区分ラベル(編集不可）のどちらかを表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKensyusyaKubunEdit_YESNO( EditFlg ) {
	if( EditFlg == 1 ){
		$("#rdoKensyusyaYesNo_noedit").hide();
		$("#rdoKensyusyaYesNo_edit").show();
	}else{
		$("#rdoKensyusyaYesNo_edit").hide();
		$("#rdoKensyusyaYesNo_noedit").show();
	}
}



/**
 *機能概要：研修完了日のテキストボックス（編集可）・研修完了日ラベル(修正状態なら空白){(編集不可} のどちらかを表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKensyuKanryobiEdit_YESNO( EditFlg ) {
	if( EditFlg == 1 ){
		$("#KensyuKanryoDateArea_noedit").hide();
		$("#KensyuKanryoDateArea_edit").show();
	}else{
		$("#KensyuKanryoDateArea_edit").hide();
		//研修者である場合は、研修完了日を空白にする
		if( $("input[name=rdoKensyusyaYesNo]:checked").val() == P_CON_KENSYUSYA_YES ){
			$("#KensyuKanryoDateArea_noedit").text("");
		}
		$("#KensyuKanryoDateArea_noedit").show();
	}
}


/**
 *機能概要：研修情報の研修期間部分の表示・非表示を制御する（研修者である・研修者でない  によって切り替える）
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asKensyuKikanSyosaiAreaDisp( DispFlg ){
	if( DispFlg == 0 ){
		$("#KihonJunkyoWaku").hide();
		$("#KojinSetteiWaku").hide();
		$("#KensyuKikan_top").hide();
	}else{
		if( $("#hidRdoKensyukikanSettei_FromSyainM").val() == P_CON_KIHON_JUNKYO ){
			$("#KihonJunkyoWaku").show();
		}else{
			$("#KojinSetteiWaku").show();
		}
		asjChangeKensyuKikanSettei(); //#KihonJunkyoWakuと#KojinSetteiWaku内の表示を制御する
		$("#KensyuKikan_top").show();
	}
}

/**
 *機能概要：研修期間設定区分のラジオボタン（編集可）・研修期間設定区分ラベル(編集不可) のどちらかを表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKensyukikanSetteiEdit_YESNO( EditFlg ) {
	if( EditFlg == 1 ){
		$("#rdoKensyukikanSettei_noedit").hide();
		$("#rdoKensyukikanSettei_edit").show();
	}else{
		$("#rdoKensyukikanSettei_edit").hide();
		$("#rdoKensyukikanSettei_noedit").show();
	}
}


/**
 *機能概要：研修期間区分のラジオボタン（編集可）・研修期間区分ラベル(編集不可) のどちらかを表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKojinSetteiWakuEdit_YESNO( EditFlg ) {
	if( EditFlg == 1 ){
		$("#KojinSetteiWaku_noedit").hide();
		$("#KojinSetteiWaku_edit").show();
	}else{
		$("#KojinSetteiWaku_edit").hide();
		$("#KojinSetteiWaku_noedit").show();
	}
}


/**
 *機能概要：研修期間テキストボックス（編集可）・研修期間ラベル(編集不可) のどちらかを表示
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjKensyuKikanEdit_YESNO( EditFlg ) {
	if( EditFlg == 1 ){
		$("#KensyuKikan_noedit").hide();
		if( $("input[name=rdoKensyuKikan]:checked").val() == "0" ){
			$("#idGatuhiTanni").show();
		}
		$("#KensyuKikan").show();
	}else{
		$("#KensyuKikan").hide();
		$("#idGatuhiTanni").hide();
		$("#KensyuKikan_noedit").show();
	}
}

/**
 *機能概要：(個人設定)研修期間3種のロック・アンロック
 *更新履歴: Rev 14.9.9 新規追加イベント by 藤本
 */
function asjUseOrLockKensyuKikan(UseFlg) {
    if( UseFlg == "0" ){
		$("input[name=rdoKensyuKikan]").attr("disabled","disabled");
	}else{
		$("input[name=rdoKensyuKikan]").attr("disabled", "");
	}
}

/**
 *機能概要：(個人設定)研修期間設定2種のロック・アンロック
 *更新履歴: Rev 14.9.9 新規追加イベント by 藤本
 */
function asjUseOrLockKensyuKikanSettei(UseFlg) {
    if( UseFlg == "0" ){
		$("input[name=rdoKensyukikanSettei]").attr("disabled","disabled");
	}else{
		$("input[name=rdoKensyukikanSettei]").attr("disabled","");
	}
}

/**
 *機能概要：(個人設定)勤怠マスタに準拠/個人設定　ラジオボタン切り替え時のイベント
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asjChangeKensyuKikanSettei(){
    	if( $("input[name=rdoKensyukikanSettei]:checked").val() == P_CON_KIHON_JUNKYO ){
    		$("#KensyuKikanLabel").attr("rowspan", "2");
    		$("#KojinSetteiWaku").hide();
			$("#KojinSetteiWaku > *").hide();
			$("#KihonJunkyoWaku").show();
			$("#KihonJunkyoWaku > *").show();
			if( $("#hidKensyukikan_FromKihonM_" + afStrJugyoinKubunMei()).val() == "" ){
				$("td[name=KensyuKikan_Exist]").hide();
				$("td[name=KensyuKikan_noExist]").show();
			}else{
				$("td[name=KensyuKikan_noExist]").hide();
				$("td[name=KensyuKikan_Exist]").show();
			}
		}else{
			$("#KensyuKikanLabel").attr("rowspan", "3");
			$("#KihonJunkyoWaku").hide();
			$("#KihonJunkyoWaku > *").hide();
			$("#KojinSetteiWaku").show();
			$("#KojinSetteiWaku > *").show();
			$("#KojinSetteiWaku_noedit").hide();
		}
		asjChangeKensyuKikan($("input[name=rdoKensyuKikan]:checked").val());
}

/**
 *機能概要：(個人設定)研修期間種ラジオボタン切り替え時のイベント
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
function asjChangeKensyuKikan(xRdoValue) {
	var strNyusyabi = $("#txtNyusyabi_Year").val() + "/" + ("0"+ $("#txtNyusyabi_Month").val()).slice(-2) + "/" + ("0" + $("#txtNyusyabi_Day").val()).slice(-2);
	switch (xRdoValue) {
	case P_CON_ZAISEKI_KIKAN:
		if( $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "1" ){
			$("#idGatuhiTanni").show();
		}
		$("#Label_Of_NYUUSYABIYORI").text("入社日(" + strNyusyabi + ")より");
		asjChangeidGatuhiTanni($("input[name=GatuhiTanni]:checked").val());
		break;
	case P_CON_KINMU_NISSU:
		$("#idGatuhiTanni").hide();
		$("#Label_Of_NYUUSYABIYORI").text("");
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").text("日（実労働日数）");
		$("#KensyuKikanLabel_Kojin_KIKAN").text("");
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").css("width","120px");
		$("#KensyuKikan").attr("maxlength",3);
		$("#KensyuKikan").val($("#hidKensyuKikan_3").val());
		break;
	case P_CON_KINMU_JIKAN:
		$("#idGatuhiTanni").hide();
		$("#Label_Of_NYUUSYABIYORI").text("");
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").text("時間（実労働時間）");
		$("#KensyuKikanLabel_Kojin_KIKAN").text("");
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").css("width","120px");
		$("#KensyuKikan").attr("maxlength",3);
		$("#KensyuKikan").val($("#hidKensyuKikan_4").val());
		break;
	}
}


/**
 *機能概要：(個人設定)研修期間単位（月or日）ラジオボタン切り替え時のイベント
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
function asjChangeidGatuhiTanni(xRdoValue) {
	switch (xRdoValue) {
	case P_CON_GATUHIKBN_GATU:
		$("#KensyuKikan").attr("maxlength",2);
		$("#KensyuKikan").val($("#hidKensyuKikan_1").val());
		break;
	case P_CON_GATUHIKBN_HI:
		$("#KensyuKikan").attr("maxlength",3);
		$("#KensyuKikan").val($("#hidKensyuKikan_2").val());
		break;
	}
	asjReCalcKensyuKanryoYoteibi();
}


/**
 *機能概要：(個人設定)末尾ラベル部分の日付の再計算
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
function asjReCalcKensyuKanryoYoteibi() {
	var strNyusyabi = $("#txtNyusyabi_Year").val() + "/" + ("0" + $("#txtNyusyabi_Month").val()).slice(-2) + "/" + ("0" + $("#txtNyusyabi_Day").val()).slice(-2);
	var dateKensyuSyuryobi = new Date(strNyusyabi);
	var strKensyuSyuryobi;
	$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").css("width","30px");
	switch ($("input[name=GatuhiTanni]:checked").val()) {
	case P_CON_GATUHIKBN_GATU:
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").text("ヶ月");
		if( ($("#KensyuKikan").val() - 0  > 0 && isNaN($("#KensyuKikan").val() - 0) == false ) || $("#hidJugyoinNyusyabiEditFlg").val() == 1){	//研修期間テキストが入力されているか、入社日が変更されていたら、それをもとに再計算
			dateKensyuSyuryobi.setMonth(dateKensyuSyuryobi.getMonth() + ($("#KensyuKikan").val()-0));
			dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() - 1);
			strKensyuSyuryobi = dateKensyuSyuryobi.getFullYear() + "/" + ("0" + (dateKensyuSyuryobi.getMonth()-0 + 1)).slice(-2) + "/" + ("0" + dateKensyuSyuryobi.getDate()).slice(-2);
			if( strKensyuSyuryobi < strNyusyabi ){
				strKensyuSyuryobi = strNyusyabi;
			}
			$("#KensyuKikanLabel_Kojin_KIKAN").text("[" + strKensyuSyuryobi + "まで]");
		}else{
			$("#KensyuKikanLabel_Kojin_KIKAN").text("");
		}
		break;
	case P_CON_GATUHIKBN_HI:
		$("#KensyuKikanLabel_Kojin_KAGETU_NICHI").text("日");
		if( ( $("#KensyuKikan").val() - 0  > 0 && isNaN($("#KensyuKikan").val() - 0) == false ) || $("#hidJugyoinNyusyabiEditFlg").val() == 1 ){	//研修期間テキストが入力されているか、入社日が変更されていたら、それをもとに再計算
			dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() + ($("#KensyuKikan").val()-0));
			dateKensyuSyuryobi.setDate(dateKensyuSyuryobi.getDate() - 1);
			strKensyuSyuryobi = dateKensyuSyuryobi.getFullYear() + "/" + ("0" + (dateKensyuSyuryobi.getMonth()-0 + 1)).slice(-2) + "/" + ("0" + dateKensyuSyuryobi.getDate()).slice(-2);
			if( strKensyuSyuryobi < strNyusyabi ){
				strKensyuSyuryobi = strNyusyabi;
			}
			$("#KensyuKikanLabel_Kojin_KIKAN").text("[" + strKensyuSyuryobi + "まで]");
		}else{
			$("#KensyuKikanLabel_Kojin_KIKAN").text("");
		}
		break;
	}
}


/**
 *機能概要：雇用形態のvalue値を引数として、"Syain"か"Part"か"Arbeit"かを判断し、文字列にて返す。
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function afStrJugyoinKubunMei(){
	var strJugyoinKubun
	if( $("#selShainKbn").val() == "0" ){
		strJugyoinKubun = "syain";
	}else if(  $("#selShainKbn").val() == "1" ){
		strJugyoinKubun = "part";
	}else{
		strJugyoinKubun = "arbeit";
	}
	return strJugyoinKubun;
}


/**
 *機能概要：[店舗変更時処理] Ajaxにて勤怠基本マスタの研修情報を再取得する
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 *    引数: KensyuAndShiftKakuninMsgFlg : 研修者確認＋ｼﾌﾄ確認アラートを出すかどうかのﾌﾗｸﾞ
 */
function asAjax_KintaiKihonHidden(KensyuAndShiftKakuninMsgFlg) {
    var xProcId = $("#hidProcId").val();
  //  var KakuninFlg = KensyuAndShiftKakuninMsgFlg //KensyuAndShiftKakuninMsgFlgをそのまま使用すると何故かCallBack処理では忘れてしまうため、別変数に格納
    var xDataMap = {
	   selTenpo		: $("#selTenpo").val()
	  ,hidKigyoCd	: $("#hidKigyoCd").val()
	  ,hidBtnClickFlg : $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val()
	  ,BfrKensyuKihonInfoExist : $("#KensyuKihonInfoExist").val()
    }

    csAspitLoad({
        selector: "#KintaiKihon_hidden"
         , name: "asAjax_KintaiKihonHidden"
         , url: "../tmf610/config_shain_ajax.asp"
         , data: xDataMap
         , procid: xProcId
         , success: function (responseText, textStatus, jqXHR) { // 正常系処理
         }
         , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
         }
         , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
             //再取得したデータを反映させるために初期化処理を行う(値はそのまま)
             asjSetKensyuInfo(0);
             //表示制御処理
             asKensyuControl();
             //研修者情報を確認してください、メッセージ

             if (KensyuAndShiftKakuninMsgFlg == 1) {
                 asTabInfoKakuninAlert();
             }
         }
    });
}
/*
function asAjax_KintaiKihonHidden_CallBack(text, status, KakuninFlg) {
	//再取得したデータを反映させるために初期化処理を行う(値はそのまま)
	asjSetKensyuInfo(0);
	//表示制御処理
   	asKensyuControl();
    //研修者情報を確認してください、メッセージ
   	if (KakuninFlg == 1) {
		asTabInfoKakuninAlert();
    }
}
*/



/**
 *機能概要：[企業変更時処理] Ajaxにて労働時間警告管理設定の研修情報を再取得する
 *更新履歴: Rev 14.9.2 新規追加イベント by 藤本
 */
function asAjax_WorkWarningSetteiSelect() {
    var xProcId = $("#hidProcId").val();

    var xDataMap = {
	   selTenpo		: $("#selTenpo").val()
	  ,hidKigyoCd	: $("#hidKigyoCd").val()
	  ,hidInitValue : $("#selRodoJikanKeikokuKubun").val()
    }

    csAspitLoad({
         selector   : "#selRodoJikanKeikokuKubun"
        ,name       : "asAjax_WorkWarningSetteiSelect"
        ,url        : "../tmf610/config_shain_ajax_WorkWarningSettei.asp"
        ,data       : xDataMap
        ,procid     : xProcId
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
        }
    });
}
/*
function asAjax_WorkWarningSetteiSelect_CallBack(text, status) {

}
*/


/************************************************************************
 *  JS関数名    : asOnchangeTenpo_GetKintaiKihonInfo
 *  機能概要    : 勤怠基本マスタ情報を取得する（応援可能先タブの制御用）
 *  引数        : なし
 *  更新履歴    : Rev 15.6.8 新規作成 応援交通費対応 by 田中
 ************************************************************************/
function asOnchangeTenpo_GetKintaiKihonInfo() {
    //パラメータ取得
    var xProcId = $("#hidProcId").val();
    var xDataMap = {
         "lngKigyoCode" : $("#hidKigyoCd").val()
        ,"intTenpoCode" : $("#selTenpo").val()
    };


    csAspitAjax({
        name       : "asOnchangeTenpo_GetKintaiKihonInfo"
        ,url        : "../tmf610/config_shain_ajax_getKintaiKihonInfo.asp"
        ,data       : xDataMap
        , procid: xProcId
        , success: function (text, textStatus, jqXHR) { // 正常系処理
            asConsoleLog(text);
            try {
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == 0) {
                    //勤怠基本マスタ情報を元に、応援可能先タブの制御を行う。
                    //交通費支払元を設定
                    var jIdx;
                    for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++) {
                        if (document.frmMain.chkTenpoOuen[jIdx].checked) {
                        } else {
                            $("#tblOuen input.rdoShiharai" + jIdx).val([xResult.intKotsuhiSiharaimoto]);
                        }
                    }

                } else {
                    //エラー
                    asConsoleLog(xResult.strResultMessage);
                }
            } catch (e) {
                asConsoleLog(e);
            }

    }
        , error: function (jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理

    }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
    }
});


}




//------ ○勤務情報画面

/**
 *機能概要：休憩時間一括設定処理
 */
function asjRestTimeSupport() {
	//休憩時間の一括設定を行いますか？
	if (confirm(MSG_TMF610_004)) {
		switch($("input[name=rdoIkkatuSettei]:checked").val()){
		case "1":
			//休憩時間１の日～祝日に一括設定
			$(".selRest1_F_Hour").val($("#selRestSupportF_Hour").val());
			$(".selRest1_F_Minute").val($("#selRestSupportF_Minute").val());
			$(".selRest1_T_Hour").val($("#selRestSupportT_Hour").val());
			$(".selRest1_T_Minute").val($("#selRestSupportT_Minute").val());
			break;
		case "2":
			//休憩時間２の日～祝日に一括設定
			$(".selRest2_F_Hour").val($("#selRestSupportF_Hour").val());
			$(".selRest2_F_Minute").val($("#selRestSupportF_Minute").val());
			$(".selRest2_T_Hour").val($("#selRestSupportT_Hour").val());
			$(".selRest2_T_Minute").val($("#selRestSupportT_Minute").val());
			break;
		case "3":
			//休憩時間３の日～祝日に一括設定
			$(".selRest3_F_Hour").val($("#selRestSupportF_Hour").val());
			$(".selRest3_F_Minute").val($("#selRestSupportF_Minute").val());
			$(".selRest3_T_Hour").val($("#selRestSupportT_Hour").val());
			$(".selRest3_T_Minute").val($("#selRestSupportT_Minute").val());
			break;
		}
	}
}

/**
 *機能概要：出勤区分チェック変更処理
 *
 * @param xId "Sun"～"Syu"(日～祝祭)
 */
function asjOnchangeShukkinKbn(xId) {
	if ($("#selShiftPattern_" + xId).val() != "-1") {
		//0:出勤(ｼﾌﾄﾊﾟﾀｰﾝ設定あり)
		$("#hidShukkinKbn_" + xId).val(0);
		$(".Shukkin_" + xId).removeAttr("disabled");
	} else {
		//1:公休(ｼﾌﾄﾊﾟﾀｰﾝ設定なし)
		$("#hidShukkinKbn_" + xId).val(1);
		$(".Shukkin_" + xId).attr("disabled", "disabled");
	}
}

/**
 *機能概要：シフトパターン変更処理
 *
 * @param xId "Sun"～"Syu"(日～祝祭)
 */
function asjOnchangeShiftPattern(xId) {

	//alert部(ｼﾌﾄﾊﾟﾀｰﾝが変更されますがよろしいですか？）
	if( $("#hidFlgSyukkinTimeEdit_onShift_" + xId).val() == "1"){
		if(!confirm(MSG_TMF610_027)){
			//キャンセル時は、ｼﾌﾄﾊﾟﾀｰﾝのセレクトボックスも元に戻す
			$("#selShiftPattern_" + xId).val($("#hidShiftPattern_" + xId).val());
		    //元の設定値が現在のセレクトに存在しない場合は、自由設定とする
		    if($("#selShiftPattern_" + xId).val() != $("#hidShiftPattern_" + xId).val()){
		    	$("#selShiftPattern_" + xId).val("0");
		    }
			return false;
		}
	}
	asjOnchangeShukkinKbn(xId);
	
 	if ($("#selShiftPattern_" + xId).val() != "0" && $("#selShiftPattern_" + xId).val() != "-1") {	

		var xRow = $("#selShiftPattern_" + xId).prop("selectedIndex") -2;//設定なしと自由設定を省く

		$("#selShukkin_F_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].shiftStartTime.substr(0,2));
		$("#selShukkin_F_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].shiftStartTime.substr(3,2));
		$("#selShukkin_T_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].shiftEndTime.substr(0,2));
		$("#selShukkin_T_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].shiftEndTime.substr(3,2));
		$("#selRest1_F_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime1.substr(0,2));
		$("#selRest1_F_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime1.substr(3,2));
		$("#selRest1_T_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime1.substr(0,2));
		$("#selRest1_T_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime1.substr(3,2));
		$("#selRest2_F_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime2.substr(0,2));
		$("#selRest2_F_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime2.substr(3,2));
		$("#selRest2_T_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime2.substr(0,2));
		$("#selRest2_T_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime2.substr(3,2));
		$("#selRest3_F_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime3.substr(0,2));
		$("#selRest3_F_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restStartTime3.substr(3,2));
		$("#selRest3_T_Hour_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime3.substr(0,2));
		$("#selRest3_T_Minute_" + xId).val(apShiftPatternData.shiftPatternData[xRow].restEndTime3.substr(3,2));

 	}

	asCreateOptions_ShiftType("selShiftPattern_" + apstrWeekdayIdList[xId],apShiftPatternData)
	$("#hidShiftPattern_" + xId).val($("#selShiftPattern_" + xId).val());
	$("#hidFlgSyukkinTimeEdit_onShift_" + xId).val("0");
}



//------ ○最終番号検索結果画面
/**
 *機能概要：最終番号検索結果画面、店舗プルダウン変更処理
 *
 * @param xIdx INDEX
 */
function asjOnchangeLastNumberTenpo(xIdx) {
	var value = $("#selLastNumberTenpo" + xIdx).val().split(",");
	
	$("#lblLastNumberTenpoShain" + xIdx).html(value[0]);
	$("#lblLastNumberTenpoPA" + xIdx).html(value[1]);
}


//------ ○入力チェック処理
/**
 *機能概要：指定されたタブの入力内容チェック処理
 *
 * @param xKey "Main" or "Work" or "Ouen" or "Etc"
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckInput(xKey) {
var xF_Hour;
var xF_Minute;
var xT_Hour;
var xT_Minute;
var xIdx2;
var x_HourMinute_Syukkin_F;
var x_HourMinute_Syukkin_T;
var x_HourMinute_Kyukei_F;
var x_HourMinute_Kyukei_T;
var xTemp;
var xIdx;
var xId;

	switch (xKey) {
		case "Main":
		//★基本情報タブの入力内容チェック処理★
			if (frmMain.txtShainCd != undefined) {
				//社員CDブランクチェック
				if (!csFuncIsBlank(frmMain.txtShainCd,"従業員コード")) {
					return false;
				}
				//社員CDを全角から半角へ変換
				if (!csFuncToHankaku(frmMain.txtShainCd)) {
					return false;
				}
				//社員CD数値チェック
				if (!csFuncIsCode(frmMain.txtShainCd)) {
					return false;
				}
				frmMain.hidShainCd.value = frmMain.txtShainCd.value;
			}
			//社員名チェック
			csFuncChkSQL(frmMain.hidShainNm);
			if (!csFuncIsBlank(frmMain.hidShainNm,"氏名")){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidShainNm,20)){
				return false;
			}
			//ｶﾅ氏名チェック
			csFuncChkSQL(frmMain.hidKana);
			if (!csFuncIsBlank(frmMain.hidKana,"ｶﾅ氏名")){
				return false;
			}
			if (!csFuncChkZenkaku(frmMain.hidKana)){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidKana,20)){
				return false;
			}
			//生年月日チェック
			if (frmMain.txtBirthday_Year.value != "" || frmMain.txtBirthday_Month.value != "" || frmMain.txtBirthday_Day.value != "") {
				if (!csFuncChkDate(frmMain.txtBirthday_Year, frmMain.txtBirthday_Month, frmMain.txtBirthday_Day)) {
					frmMain.txtBirthday_Year.focus();
					return false;
				}
				frmMain.hidBirthday.value = asjFormatDate(frmMain.txtBirthday_Year.value, frmMain.txtBirthday_Month.value, frmMain.txtBirthday_Day.value);
			} else {
				frmMain.hidBirthday.value = "";
			}
			//郵便番号チェック
			if (!csFuncToHankaku(frmMain.hidYubin)){
				return false;
			}
			if (!cfValidateIsSyokuzaiCd(frmMain.hidYubin, "郵便番号", true)){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidYubin,8)){
				return false;
			}
			//住所1チェック
			csFuncChkSQL(frmMain.hidAddress1);
			if (!csFuncChkLength(frmMain.hidAddress1,50)){
				return false;
			}
			//住所2チェック
			csFuncChkSQL(frmMain.hidAddress2);
			if (!csFuncChkLength(frmMain.hidAddress2,50)){
				return false;
			}
			//電話番号チェック
			if (!csFuncToHankaku(frmMain.hidTel)){
				return false;
			}
			if (!cfValidateIsSyokuzaiCd(frmMain.hidTel, "電話番号", true)){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidTel,12)){
				return false;
			}
			//携帯電話番号チェック
			if (!csFuncToHankaku(frmMain.hidKeitai)){
				return false;
			}
			if (!cfValidateIsSyokuzaiCd(frmMain.hidKeitai, "携帯電話番号", true)){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidKeitai,13)){
				return false;
			}
			//メールアドレスチェック
			if (!csFuncToHankaku(frmMain.hidMail)){
				return false;
			}
			if (!csFuncChkLength(frmMain.hidMail,50)){
				return false;
			}
			xTemp = new String(frmMain.hidMail.value);
			if (xTemp.length > 0) {
				xIdx = xTemp.search(/[^0-9a-zA-Z\.~\-_@]/);
				if (xIdx >= 0) {
					// メールアドレスに使用できない文字が含まれています。
					alert(MSG_TMF610_019);
					frmMain.hidMail.focus();
					return false;
				}
				xIdx = xTemp.search(/([0-9a-zA-Z]|\.|~|-|_)+@([0-9a-zA-Z]|~|-|_)+\.([0-9a-zA-Z]|\.|~|-|_)+/);
				if (xIdx != 0) {
					// メールアドレスが不正です。\n正しいメールアドレスを入力してください。
					alert(MSG_TMF610_020);
					frmMain.hidMail.focus();
					return false;
				}
			}
			//入社年月日チェック
			if (!csFuncIsBlank(frmMain.txtNyusyabi_Year,"入社年月日")){
				return false;
			}
			if (!csFuncIsBlank(frmMain.txtNyusyabi_Month,"入社年月日")){
				return false;
			}
			if (!csFuncIsBlank(frmMain.txtNyusyabi_Day,"入社年月日")){
				return false;
			}
			if (!csFuncChkDate(frmMain.txtNyusyabi_Year, frmMain.txtNyusyabi_Month, frmMain.txtNyusyabi_Day)) {
				frmMain.txtNyusyabi_Year.focus();
				return false;
			}
			frmMain.hidNyusyabi.value = asjFormatDate(frmMain.txtNyusyabi_Year.value, frmMain.txtNyusyabi_Month.value, frmMain.txtNyusyabi_Day.value);
			//生年月日＆入社年月日チェック
			if (frmMain.hidBirthday.value != "") {
				if (frmMain.hidBirthday.value >= frmMain.hidNyusyabi.value) {
					// 生年月日は入社年月日より過去日付で入力して下さい。
					alert(MSG_TMF610_008);
					frmMain.txtBirthday_Year.focus();
					return false;
				}
			}
			//退社年月日チェック
			if (frmMain.txtTaisyabi_Year.value != "" || frmMain.txtTaisyabi_Month.value != "" || frmMain.txtTaisyabi_Day.value != "") {
				if (!csFuncChkDate(frmMain.txtTaisyabi_Year, frmMain.txtTaisyabi_Month, frmMain.txtTaisyabi_Day)) {
					frmMain.txtTaisyabi_Year.focus();
					return false;
				}
				frmMain.hidTaisyabi.value = asjFormatDate(frmMain.txtTaisyabi_Year.value, frmMain.txtTaisyabi_Month.value, frmMain.txtTaisyabi_Day.value);
				//入社年月日＆退社年月日チェック
				if (frmMain.hidNyusyabi.value > frmMain.hidTaisyabi.value) {
					// 入社年月日は退社年月日より過去日付で入力して下さい。
					alert(MSG_TMF610_009);
					frmMain.txtNyusyabi_Year.focus();
					return false;
				}
			} else {
				frmMain.hidTaisyabi.value = "";
			}
			//新店舗開始日チェック
			if (frmMain.txtTenpoKaishi_Year.value != "" || frmMain.txtTenpoKaishi_Month.value != "" || frmMain.txtTenpoKaishi_Day.value != "") {
				if (!csFuncChkDate(frmMain.txtTenpoKaishi_Year, frmMain.txtTenpoKaishi_Month, frmMain.txtTenpoKaishi_Day)) {
					frmMain.txtTenpoKaishi_Year.focus();
					return false;
				}
				frmMain.selTenpoKaishi.value = asjFormatDate(frmMain.txtTenpoKaishi_Year.value, frmMain.txtTenpoKaishi_Month.value, frmMain.txtTenpoKaishi_Day.value);
				//入社年月日＆新店舗開始日チェック
				if (frmMain.hidNyusyabi.value >= frmMain.selTenpoKaishi.value) {
					// 入社年月日は新店舗開始日より過去日付で入力して下さい。
					alert(MSG_TMF610_010);
					frmMain.txtNyusyabi_Year.focus();
					return false;
				}
				//退社年月日＆新店舗開始日チェック
				if (frmMain.hidTaisyabi.value != "") {
					if (frmMain.hidTaisyabi.value <= frmMain.selTenpoKaishi.value) {
						// 新店舗開始日は退社年月日より過去日付で入力して下さい。
						alert(MSG_TMF610_011);
						frmMain.txtTenpoKaishi_Year.focus();
						return false;
					}
				}
				//店舗部署＆新店舗新部署チェック
				if (frmMain.selTenpo.value == frmMain.selTenpo_N.value && frmMain.selBusyo.value == frmMain.selBusyo_N.value) {
					// 店舗,部署と新店舗,新部署が同じものは入力できません。
					alert(MSG_TMF610_012);
					frmMain.selTenpo_N.focus();
					return false;
				}
			} else {
				frmMain.selTenpoKaishi.value = "";
			}
			//店舗名称チェック
			if (apintTenpoKbn != 1 && !apIsTMF611) {
				if (frmMain.selTenpo.value != apTenpoCd && frmMain.selTenpo_N.value != apTenpoCd) {
					// 店舗、新店舗のいずれかに自店舗を設定して下さい。
					alert(MSG_TMF610_013);
					frmMain.selTenpo.focus();
					return false;
				}
			}
			if (frmMain.selBusyo.disabled) {
			    // 部署が選択されていません。
			    alert("部署が選択されていません。");
			    $("#selBusyo").focus();
			    return false;
			}
			if (frmMain.selBusyo.value == "") {
				// 部署マスタが登録されていません。
				alert("部署マスタが登録されていません。");
				frmMain.selKigyo.focus();
				return false;
			}
			//新店舗チェック
			if (!frmMain.selTenpo_N.disabled){
				if (frmMain.selTenpo_N.value == '' || frmMain.selTenpo_N.value == 0){
					// 新店舗を選択して下さい。
					alert(MSG_TMF610_014);
					frmMain.selTenpo_N.focus();
					return false;
				}
			}
			//新部署チェック
			if (!frmMain.selBusyo_N.disabled){
				if (frmMain.selBusyo_N.value == '' || frmMain.selBusyo_N.value == 0){
					// 新店舗を選択して下さい。
					alert(MSG_TMF610_015);
					frmMain.selBusyo_N.focus();
					return false;
				}
			}
			//新単価開始日チェック
			if (frmMain.txtTankaKaishi_Year.value != "" || frmMain.txtTankaKaishi_Month.value != "" || frmMain.txtTankaKaishi_Day.value != "") {
				if (!csFuncChkDate(frmMain.txtTankaKaishi_Year, frmMain.txtTankaKaishi_Month, frmMain.txtTankaKaishi_Day)) {
					frmMain.txtTankaKaishi_Year.focus();
					return false;
				}
				frmMain.hidTankaKaishi.value = asjFormatDate(frmMain.txtTankaKaishi_Year.value, frmMain.txtTankaKaishi_Month.value, frmMain.txtTankaKaishi_Day.value);
				//入社年月日＆新単価開始日チェック
				if (frmMain.hidNyusyabi.value >= frmMain.hidTankaKaishi.value) {
					// 入社年月日は新単価開始日より過去日付で入力して下さい。
					alert(MSG_TMF610_016);
					frmMain.txtNyusyabi_Year.focus();
					return false;
				}
				//退社年月日＆新店舗開始日チェック
				if (frmMain.hidTaisyabi.value != "") {
					if (frmMain.hidTaisyabi.value <= frmMain.hidTankaKaishi.value) {
						// 新単価開始日は退社年月日より過去日付で入力して下さい。
						alert(MSG_TMF610_017);
						frmMain.txtTankaKaishi_Year.focus();
						return false;
					}
				}
			} else {
				frmMain.hidTankaKaishi.value = "";
			}
			// 新時給情報有効チェック
			if (frmMain.hidTanka1_N.disabled == false) {
				//新基本単価チェック
				if (frmMain.hidKihonTanka_N.value == ''){frmMain.hidKihonTanka_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidKihonTanka_N,"新基本単価")==false){return false;}
				if (csFuncToHankaku(frmMain.hidKihonTanka_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidKihonTanka_N,5,0)==false){return false;}
				//新単価1チェック
				if (frmMain.hidTanka1_N.value == ''){frmMain.hidTanka1_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidTanka1_N,"新単価1")==false){return false;}
				if (csFuncToHankaku(frmMain.hidTanka1_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidTanka1_N,5,0)==false){return false;}
				//新単価2チェック
				if (frmMain.hidTanka2_N.value == ''){frmMain.hidTanka2_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidTanka2_N,"新単価2")==false){return false;}
				if (csFuncToHankaku(frmMain.hidTanka2_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidTanka2_N,5,0)==false){return false;}
				//新単価3チェック
				if (frmMain.hidTanka3_N.value == ''){frmMain.hidTanka3_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidTanka3_N,"新単価3")==false){return false;}
				if (csFuncToHankaku(frmMain.hidTanka3_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidTanka3_N,5,0)==false){return false;}
				//新単価4チェック
				if (frmMain.hidTanka4_N.value == ''){frmMain.hidTanka4_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidTanka4_N,"新単価4")==false){return false;}
				if (csFuncToHankaku(frmMain.hidTanka4_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidTanka4_N,5,0)==false){return false;}
				//新日給チェック
				if (frmMain.hidDaily_N.value == ''){frmMain.hidDaily_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidDaily_N,"新日給")==false){return false;}
				if (csFuncToHankaku(frmMain.hidDaily_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidDaily_N,5,0)==false){return false;}
				//新月給チェック
				if (frmMain.hidGekkyu_N.value == ''){frmMain.hidGekkyu_N.value = 0;}
				if (csFuncIsBlank(frmMain.hidGekkyu_N,"新日給")==false){return false;}
				if (csFuncToHankaku(frmMain.hidGekkyu_N)==false){return false;}
				if (csFuncIsNumeric2(frmMain.hidGekkyu_N,7,0)==false){return false;}
			} else {
				frmMain.hidKihonTanka_N.value = 0;
				frmMain.hidTanka1_N.value = 0;
				frmMain.hidTanka2_N.value = 0;
				frmMain.hidTanka3_N.value = 0;
				frmMain.hidTanka4_N.value = 0;
				frmMain.hidDaily_N.value = 0;
				frmMain.hidGekkyu_N.value = 0;
				frmMain.hidUpKbn_N.value = 0;
			}
			//基本単価チェック
			if (frmMain.hidKihonTanka.value == '') {
				frmMain.hidKihonTanka.value = 0;
			}
			if (!csFuncIsBlank(frmMain.hidKihonTanka,"基本単価")){
				return false;
			}
			if (!csFuncToHankaku(frmMain.hidKihonTanka)){
				return false;
			}
			if (!csFuncIsNumeric2(frmMain.hidKihonTanka,5,0)){
				return false;
			}
			//単価1チェック
			if (frmMain.hidTanka1.value == ''){frmMain.hidTanka1.value = 0;}
			if (csFuncIsBlank(frmMain.hidTanka1,"単価1")==false){return false;}
			if (csFuncToHankaku(frmMain.hidTanka1)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidTanka1,5,0)==false){return false;}
			//単価2チェック
			if (frmMain.hidTanka2.value == ''){frmMain.hidTanka2.value = 0;}
			if (csFuncIsBlank(frmMain.hidTanka2,"単価2")==false){return false;}
			if (csFuncToHankaku(frmMain.hidTanka2)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidTanka2,5,0)==false){return false;}
			//単価3チェック
			if (frmMain.hidTanka3.value == ''){frmMain.hidTanka3.value = 0;}
			if (csFuncIsBlank(frmMain.hidTanka3,"単価3")==false){return false;}
			if (csFuncToHankaku(frmMain.hidTanka3)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidTanka3,5,0)==false){return false;}
			//単価4チェック
			if (frmMain.hidTanka4.value == ''){frmMain.hidTanka4.value = 0;}
			if (csFuncIsBlank(frmMain.hidTanka4,"単価4")==false){return false;}
			if (csFuncToHankaku(frmMain.hidTanka4)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidTanka4,5,0)==false){return false;}
			//日給チェック
			if (frmMain.hidDaily.value == ''){frmMain.hidDaily.value = 0;}
			if (csFuncIsBlank(frmMain.hidDaily,"日給")==false){return false;}
			if (csFuncToHankaku(frmMain.hidDaily)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidDaily,5,0)==false){return false;}
			//月給チェック
			if (frmMain.hidGekkyu.value == ''){frmMain.hidGekkyu.value = 0;}
			if (csFuncIsBlank(frmMain.hidGekkyu,"月給")==false){return false;}
			if (csFuncToHankaku(frmMain.hidGekkyu)==false){return false;}
			if (csFuncIsNumeric2(frmMain.hidGekkyu, 7, 0) == false) { return false; }

		    //新交通費開始日チェック
			if (frmMain.txtKotsuhiKaishi_Year.value != "" || frmMain.txtKotsuhiKaishi_Month.value != "" || frmMain.txtKotsuhiKaishi_Day.value != "") {
			    if (!csFuncChkDate(frmMain.txtKotsuhiKaishi_Year, frmMain.txtKotsuhiKaishi_Month, frmMain.txtKotsuhiKaishi_Day)) {
			        frmMain.txtKotsuhiKaishi_Year.focus();
			        return false;
			    }
			    frmMain.hidKotsuhiKaishi.value = asjFormatDate(frmMain.txtKotsuhiKaishi_Year.value, frmMain.txtKotsuhiKaishi_Month.value, frmMain.txtKotsuhiKaishi_Day.value);
			    //入社年月日＆新交通費開始日チェック
			    if (frmMain.hidNyusyabi.value >= frmMain.hidKotsuhiKaishi.value) {
			        // 入社年月日は新交通費開始日より過去日付で入力して下さい。
			        alert(MSG_TMF610_033);
			        frmMain.txtNyusyabi_Year.focus();
			        return false;
			    }
			    //退社年月日＆新交通費開始日チェック
			    if (frmMain.hidTaisyabi.value != "") {
			        if (frmMain.hidTaisyabi.value <= frmMain.hidKotsuhiKaishi.value) {
			            // 新交通費開始日は退社年月日より過去日付で入力して下さい。
			            alert(MSG_TMF610_034);
			            frmMain.txtKotsuhiKaishi_Year.focus();
			            return false;
			        }
			    }
			} else {
			    frmMain.hidKotsuhiKaishi.value = "";
			}

			//交通費チェック
			if (frmMain.hidKoutsuhi.value == ''){frmMain.hidKoutsuhi.value = 0;}
			if (!csFuncIsBlank(frmMain.hidKoutsuhi,"交通費")){return false;}
			if (!csFuncToHankaku(frmMain.hidKoutsuhi)){return false;}
			if (!csFuncIsNumeric2(frmMain.hidKoutsuhi,5,0)){return false;}
			if (!cfValidateMinus(frmMain.hidKoutsuhi)) { return false; }

		    //新交通費チェック
			if (!frmMain.hidKoutsuhi_N.disabled) {
			    if (frmMain.hidKoutsuhi_N.value == '') { frmMain.hidKoutsuhi_N.value = 0; }
			    if (!csFuncIsBlank(frmMain.hidKoutsuhi_N, "新交通費")) { return false; }
			    if (!csFuncToHankaku(frmMain.hidKoutsuhi_N)) { return false; }
			    if (!csFuncIsNumeric2(frmMain.hidKoutsuhi_N, 5, 0)) { return false; }
			    if (!cfValidateMinus(frmMain.hidKoutsuhi_N)) { return false; }

			}
			//交通費上限チェック
			if (frmMain.hidKoutsuhiLimit.value == ''){frmMain.hidKoutsuhiLimit.value = 0;}
			if (!csFuncIsBlank(frmMain.hidKoutsuhiLimit,"交通費上限")){return false;}
			if (!csFuncToHankaku(frmMain.hidKoutsuhiLimit)){return false;}
			if (!csFuncIsNumeric2(frmMain.hidKoutsuhiLimit,6,0)){return false;}
			if (!cfValidateMinus(frmMain.hidKoutsuhiLimit)){return false;}
			//備考チェック
			if (frmMain.txtBiko.value != "") {
				csFuncChkSQL(frmMain.txtBiko);
				var xValue = frmMain.txtBiko.value;
				while(xValue.search('[,]')!=-1){
					xValue=xValue.replace(',', '');
				}
				frmMain.txtBiko.value = xValue;
				if (!csFuncChkLength(frmMain.txtBiko,100)) {
					return false;
				}
			}
			//評価チェック
			if (frmMain.txtHyoka.value != "") {
				csFuncChkSQL(frmMain.txtHyoka);
				var xValue = frmMain.txtHyoka.value;
				while(xValue.search('[,]')!=-1){
					xValue=xValue.replace(',', '');
				}
				frmMain.txtHyoka.value = xValue;
				if (!csFuncChkLength(frmMain.txtHyoka,20)) {
					return false;
				}
			}
			break;

		case "Work":
		    //★勤務設定タブの入力内容チェック処理★

			for (xIdx = 0; xIdx < apstrWeekdayIdList.length; xIdx++) {
				xId = apstrWeekdayIdList[xIdx];

			    // 超過時間の範囲チェック
				if (!csFuncTyokaTimeRangeChk(xId)) {
				    return false;
				}

			    // 休憩時間1～3の必須チェック
				if (!csFuncKyukeiKoumokuHissuChk(xId)) {
				    return false;
				}

				//シフトパターンが設定されていたら、チェック開始
				if( $("#selShiftPattern_" + xId).val() != "-1" ){

					// ｼﾌﾄ時間と休憩時間1～3の大小チェック
					if( !csFuncDaishoCompareShiftTimeAndKyukeiTime(xId) ){
						return false;
					}

					//休憩時間の時系列チェック
					if( !csFuncKyukeiTimeSeriesChk(xId) ){
						return false;
					}
				}
			}
			break;
	    case "Ouen":
	        //応援交通費チェック
	        var jIdx;
	        for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++) {
	            if (document.frmMain.chkTenpoOuen[jIdx].checked) {
	                if (frmMain.txtOuenKotsuhi[jIdx].value == '') { frmMain.txtOuenKotsuhi[jIdx].value = 0; }
	                if (csFuncToHankaku(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	                if (csFuncIsNumeric2(frmMain.txtOuenKotsuhi[jIdx], 5, 0) == false) { return false; }
	                if (cfValidateMinus(frmMain.txtOuenKotsuhi[jIdx]) == false) { return false; }
	            }
	        }
	        break;
		case "Etc":
		//★その他情報タブの入力内容チェック処理★
			//研修情報欄
			if( $("#KensyuKihonInfoExist").val() == "1" && $("input[name=rdoKensyusyaYesNo]:checked").val() == "0"){
				//研修完了年月日チェック
				if ($("#dateKensyuKanryoDate_Y").val() != "" || $("#dateKensyuKanryoDate_M").val() != "" || $("#dateKensyuKanryoDate_D").val() != "") {
					if (!cfValidateIsDate_ById("dateKensyuKanryoDate_Y", "dateKensyuKanryoDate_M" , "dateKensyuKanryoDate_D")) {
						return false;
					}else if( $("#hidNyusyabi").val() > $("#dateKensyuKanryoDate_Y").val() + "/" + $("#dateKensyuKanryoDate_M").val() + "/" +  $("#dateKensyuKanryoDate_D").val() ){
						alert(MSG_TMF610_023);
						frmMain.dateKensyuKanryoDate_Y.focus();
						return false;
					}
				}
			}
			//研修期間テキスト入力チェック（研修者であるを選択、かつ、個人設定を選択の場合）
			if(  $("input[name=rdoKensyusyaYesNo]:checked").val() == "1" ){
				if( $("input[name=rdoKensyukikanSettei]:checked").val() == "1"){
					if( $("#rdoKensyukikanSettei_junkyo").attr("disabled") == true && $("#hidKensyusyaInfoSyuseiBtnClickedFlg").val() == "0" && $("#KensyuKikan").val() == ""){
						//研修期間が不正です
						alert(MSG_TMF610_025);
						frmMain.KensyuKikan.focus();
						return false;
					}else if(!csFuncIsBlank(frmMain.KensyuKikan,"研修期間")){
						//研修期間入力なし
						return false;
					}else if(!csFuncIsCode(frmMain.KensyuKikan, 1)){
						//1以上を入力
						return false;
					}
				}
			}
			//人件費警告金額設定欄
			if( $("#txtJinkenhiKeikokuKin").val() != "" ){
				if( !csFuncIsCode(frmMain.txtJinkenhiKeikokuKin,0) ){
					return false;
				}
			}
			
			if( !afChkYukokikanSetteiFoeign("旅券（パスポート）","txtPassportKigen_Year_F","txtPassportKigen_Month_F","txtPassportKigen_Day_F",
																	"txtPassportKigen_Year_T","txtPassportKigen_Month_T","txtPassportKigen_Day_T")){
				return false;
			}
			if( !afChkYukokikanSetteiFoeign("入国査証（ビザ）","txtVisaKigen_Year_F","txtVisaKigen_Month_F","txtVisaKigen_Day_F",
																"txtVisaKigen_Year_T","txtVisaKigen_Month_T","txtVisaKigen_Day_T")){
				return false;
			}
			if( !afChkYukokikanSetteiFoeign("在留期間","txtZairyuKikan_Year_F","txtZairyuKikan_Month_F","txtZairyuKikan_Day_F",
														"txtZairyuKikan_Year_T","txtZairyuKikan_Month_T","txtZairyuKikan_Day_T")){
				return false;
			}
			break;
	}
	return true;
}

/**
 *機能概要：指定されたタブに来るために必要なチェック処理
 *
 * @param xKey "Main" or "Work" or "Ouen"
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjTabMoveCheck(xKey) {

	switch (xKey) {
		case "Main":
		//★基本情報タブの入力内容チェック処理★
			break;

		case "Work":
		//★勤務設定タブの入力内容チェック処理★
			break;

		case "Ouen":
		//★応援先店舗タブの入力内容チェック処理★
			//応援可否 = 有 の場合のみ遷移できる
			if (document.frmMain.selOuen.value != '1'){
				alert('応援者でない場合は、応援先店舗の設定は出来ません。');
				if (apDisplayTab=='Main'){
					document.frmMain.selOuen.focus();
				}
				return false;
			}
			break;
	}
	return true;
}

/**
 *機能概要：従業員設定画面＆勤務設定画面の相関チェック
 * (出退勤区分に応じたチェック)
 *
 * @return true:チェック結果がOK、false:チェック結果がNG
 */
function asjCheckShuttaikin() {
var xBase_F;
var xBase_T;
var xRest_F;
var xRest_T;
var xIdx;
var xIdx_kyukei;
var xId;
	if ($("#selShuttaikin").val() == "1") {
		//出勤管理区分が出勤管理の場合、基本勤務時間内に休憩はおさまらなければならない
		for (xIdx = 0; xIdx < apstrWeekdayIdList.length; xIdx++) {
			xId = apstrWeekdayIdList[xIdx];
			
			//シフトパターンが設定されていたら、チェック開始
			if( $("#selShiftPattern_" + xId).val() != "-1" ){
				for( xIdx_kyukei = 1 ; xIdx_kyukei <= 3 ; xIdx_kyukei++ ){
			
					xBase_F = asjDateToInt($("#selBase_F_Hour_" + xId).val(), $("#selBase_F_Minute_" + xId).val());
					xBase_T = asjDateToInt($("#selBase_T_Hour_" + xId).val(), $("#selBase_T_Minute_" + xId).val());
					xRest_F = asjDateToInt($("#selRest" + xIdx_kyukei + "_F_Hour_" + xId).val(), $("#selRest" + xIdx_kyukei + "_F_Minute_" + xId).val());
					xRest_T = asjDateToInt($("#selRest" + xIdx_kyukei + "_T_Hour_" + xId).val(), $("#selRest" + xIdx_kyukei + "_T_Minute_" + xId).val());

					//休憩開始時間が無しではない時(開始時間が入った時点で終了時間は入っている)
					if ($("#selRest" + xIdx_kyukei + "_F_Hour_" + xId).val() != "") {
						//勤務時間のパターンによって、時間調整は異なる
						if (xBase_F == xBase_T){
						//①勤務時間開始 = 勤務時間終了の場合(24時間勤務とする)
							//大小関係：休憩開始 ＜ 勤務開始 ＜ 休憩終了 だと不正
							if (xRest_F < xBase_F && xBase_F < xRest_T){
								alert(MSG_TMF610_007);
								asjSetFocusShuttaikin("selRest" + xIdx_kyukei + "_F_Hour_" + xId);
								return false;
							}
							//大小関係：休憩開始 ＜ 勤務終了 ＜ 休憩終了 だと不正
							xBase_T = xBase_T + 2400;
							if (xRest_F > xRest_T){
								//休憩終了を＋24Hour（日またぎ）
								xRest_T = xRest_T + 2400;
							}
							if (xRest_F < xBase_T && xBase_T < xRest_T){
								alert(MSG_TMF610_007);
								asjSetFocusShuttaikin("selRest" + xIdx_kyukei + "_T_Hour_" + xId);
								return false;
							}
						}else{
							if (xBase_F > xBase_T){
							//②勤務時間開始 > 勤務時間終了の場合(日跨ぎの場合)
								xBase_T = xBase_T + 2400;
								if( xRest_F > xRest_T){
									//休憩時間が日またぎの場合
									xRest_T = xRest_T + 2400;
								}else if( xBase_F > xRest_T ){
									//勤務終了時間 > 休憩終了時間
									xRest_F = xRest_F + 2400;
									xRest_T = xRest_T + 2400;
								}
							}else{
							//③勤務時間開始 < 勤務時間終了の場合(通常)
							}
							
							//大小関係：勤務開始 <= 休憩開始 < 休憩終了 <= 勤務終了 であるべき
							//　　　　⇒
							//　　　　　休憩開始 < 勤務開始 Or 勤務終了 < 休憩終了 だと不正
							if (xRest_F < xBase_F){
								//休憩開始 < 勤務開始 のとき、休憩開始が不正
								alert(MSG_TMF610_007);
								asjSetFocusShuttaikin("selRest" + xIdx_kyukei + "_F_Hour_" + xId);
								return false;
							}
							if (xBase_T < xRest_T){
								//勤務終了 <= 休憩終了 のとき、休憩終了が不正
								alert(MSG_TMF610_007);
								asjSetFocusShuttaikin("selRest" + xIdx_kyukei + "_T_Hour_" + xId);
								return false;
							}
						}
					}
				}
			}
		}
	}
	return true;
}


/**
 *機能概要：csFuncTyokaTimeRangeChk(xId) 
 * 超過時間の範囲チェック
 * 
 * @param xId : 曜日
 */
function csFuncTyokaTimeRangeChk(xId){
	var xTemp
	xTemp = eval($("#selBaseKinmu_Hour_" + xId).val()) + eval($("#selBaseKinmu_Minute_" + xId).val()) / 60;
	if( xTemp == 0 || xTemp > 24 ) {
		// 超過時間は00時間15分～24時間00分の範囲で入力してください。
	    alert(MSG_TMF610_005);
	    $("#selBaseKinmu_Hour_" + xId).focus();
		return false;
	}
	return true;
}



/**
 *機能概要：csFuncKyukeiKoumokuHissuChk(xId) 
 * 休憩時間の項目必須チェック（全て空白か全て記入済みならOK）
 * 
 * @param xKyukeiNum : 休憩番号（１～３）
 *        xId        : 曜日名
 */
function csFuncKyukeiKoumokuHissuChk(xId){
	var xKyukeiNum;
	var xF_Hour;   
	var xF_Minute; 
	var xT_Hour;   
	var xT_Minute;
	var xInputKuhakuFlg = 0;
	for( xKyukeiNum = 1 ; xKyukeiNum <= 3 ; xKyukeiNum++ ){
		xF_Hour   = $("#selRest" + xKyukeiNum + "_F_Hour_" + xId).val();
		xF_Minute = $("#selRest" + xKyukeiNum + "_F_Minute_" + xId).val();
		xT_Hour   = $("#selRest" + xKyukeiNum + "_T_Hour_" + xId).val();
		xT_Minute = $("#selRest" + xKyukeiNum + "_T_Minute_" + xId).val();
		if (xF_Hour == "" && xF_Minute == "" && xT_Hour == "" && xT_Minute == "") {
			// 全て空白はOK
			xInputKuhakuFlg = 1;
		} else if (xF_Hour != "" && xF_Minute != "" && xT_Hour != "" && xT_Minute != "") {
			// 全て入力済はチェック継続
			    //前に空白の入力項目があれば、歯抜けのためエラー
			if( xInputKuhakuFlg == 1){
				alert(MSG_TMF610_031);
				$("#selRest" + xKyukeiNum + "_F_Hour_" + xId).focus();
				return false;
			}
			
		} else {
			if( xInputKuhakuFlg == 1){
				// NG
				// 休憩時間１から入力してください
				alert(MSG_TMF610_031);
				if (xT_Minute != "") {
					$("#selRest" + xKyukeiNum + "_T_Minute_" + xId).focus();
				} else if (xT_Hour != "") {
					$("#selRest" + xKyukeiNum + "_T_Hour_" + xId).focus();
				} else if (xF_Minute != "") {
					$("#selRest" + xKyukeiNum + "_F_Minute_" + xId).focus();
				} else {
					$("#selRest" + xKyukeiNum + "_F_Hour_" + xId).focus();
				}
				return false;
			}else{
				// NG
				//休憩時間を入力する際は開始時間と終了時間を全て入力してください。
				alert(MSG_TMF610_006);
				if (xF_Hour == "") {
					$("#selRest" + xKyukeiNum + "_F_Hour_" + xId).focus();
				} else if (xF_Minute == "") {
					$("#selRest" + xKyukeiNum + "_F_Minute_" + xId).focus();
				} else if (xT_Hour == "") {
					$("#selRest" + xKyukeiNum + "_T_Hour_" + xId).focus();
				} else {
					$("#selRest" + xKyukeiNum + "_T_Minute_" + xId).focus();
				}
			}
			return false;
		}
	}
	return true;
}


/**
 *機能概要：csFuncDaishoCompareShiftTimeAndKyukeiTime(xId)
 *  ｼﾌﾄ時間と休憩時間1～3の大小チェック
 * 
 * @param xKyukeiNum : 休憩番号（１～３）
 *        xId        : 曜日名
 */
function csFuncDaishoCompareShiftTimeAndKyukeiTime(xId){
	var xKyukeiNum;
	var x_HourMinute_Syukkin_F = $("#selShukkin_F_Hour_" + xId).val() + $("#selShukkin_F_Minute_" + xId).val() - 0;
	var x_HourMinute_Syukkin_T = $("#selShukkin_T_Hour_" + xId).val() + $("#selShukkin_T_Minute_" + xId).val() - 0;
	var x_HourMinute_Kyukei_F;
	var x_HourMinute_Kyukei_T;
	//24時間ｼﾌﾄ（朝９時から翌朝９時まで、など）を考慮
	if( x_HourMinute_Syukkin_F >= x_HourMinute_Syukkin_T ){
		x_HourMinute_Syukkin_T = x_HourMinute_Syukkin_T + 2400 - 0;
	}

	for( xKyukeiNum=1 ; xKyukeiNum <= 3 ; xKyukeiNum++ ){
		//入力済みかどうか
		if( $("#selRest" + xKyukeiNum + "_F_Hour_" + xId).val() + $("#selRest" + xKyukeiNum + "_F_Minute_" + xId).val() != "" 
				&& $("#selRest" + xKyukeiNum + "_T_Hour_" + xId).val() + $("#selRest" + xKyukeiNum + "_T_Minute_" + xId).val() != "" ){
			x_HourMinute_Kyukei_F = $("#selRest" + xKyukeiNum + "_F_Hour_" + xId).val() + $("#selRest" + xKyukeiNum + "_F_Minute_" + xId).val() - 0;
			x_HourMinute_Kyukei_T = $("#selRest" + xKyukeiNum + "_T_Hour_" + xId).val() + $("#selRest" + xKyukeiNum + "_T_Minute_" + xId).val() - 0;
				//出勤時間が日付またぎかどうか
			if( x_HourMinute_Syukkin_T < 2400 ){
				//日付またぎ　無し
			}else{
				//日付またぎ　有り
				if( x_HourMinute_Kyukei_F < x_HourMinute_Syukkin_F ){
					x_HourMinute_Kyukei_F = x_HourMinute_Kyukei_F + 2400 - 0;
				}
				if( x_HourMinute_Kyukei_T < x_HourMinute_Syukkin_F ){
					x_HourMinute_Kyukei_T = x_HourMinute_Kyukei_T + 2400 - 0;
				}
			}
			// x_HourMinute_Syukkin_F(出勤FROM) < x_HourMinute_Kyukei_F(休憩FROM) < x_HourMinute_Kyukei_T(休憩TO) < HourMinute_Syukkin_T(出勤終了TO)
			if( x_HourMinute_Syukkin_F >= x_HourMinute_Kyukei_F ){
				alert(MSG_TMF610_026);
				$("#selRest" + xKyukeiNum + "_F_Hour_" + xId).focus();
				return false;
			}else if( x_HourMinute_Kyukei_F >=  x_HourMinute_Kyukei_T ){
				alert(MSG_TMF610_026);
				$("#selRest" + xKyukeiNum + "_F_Hour_" + xId).focus();
				return false;
			}else if(x_HourMinute_Kyukei_T >= x_HourMinute_Syukkin_T ){
				alert(MSG_TMF610_026);
				$("#selRest" + xKyukeiNum + "_T_Hour_" + xId).focus();
				return false;
			}
		}
	}
	return true;
}


/**
 *機能概要：csFuncKyukeiTimeSeriesChk(xId) 
 * 休憩時間(休憩1～3)の時系列チェック
 * 
 * @param xId : 曜日
 */
function csFuncKyukeiTimeSeriesChk(xId){
	var PrvTime_F;
	var PrvTime_T;
	var NxtTime_F;
	var NxtTime_T;
	var x_HourMinute_Syukkin_F = $("#selShukkin_F_Hour_" + xId).val() + $("#selShukkin_F_Minute_" + xId).val() - 0;
	for( xIdx = 1 ; xIdx < 3 ; xIdx++ ){
		//ToとNextのFromが入力済みであること
		if($("#selRest" + xIdx + "_T_Hour_" + xId).val() + $("#selRest" + xIdx + "_T_Minute_" + xId).val() != ""
				&& $("#selRest" + (xIdx+1-0) + "_F_Hour_" + xId).val() + $("#selRest" + (xIdx+1-0) + "_F_Minute_" + xId).val() != "" ){
				
			//終了時間と次の開始時間で、かぶらないこと
			PrvTime_F = $("#selRest" + xIdx + "_F_Hour_" + xId).val() + $("#selRest" + xIdx + "_F_Minute_" + xId).val() - 0;
			PrvTime_T = $("#selRest" + xIdx + "_T_Hour_" + xId).val() + $("#selRest" + xIdx + "_T_Minute_" + xId).val() - 0;
			NxtTime_F = $("#selRest" + (xIdx+1-0) + "_F_Hour_" + xId).val() + $("#selRest" + (xIdx+1-0) + "_F_Minute_" + xId).val() - 0;
			NxtTime_T = $("#selRest" + (xIdx+1-0) + "_T_Hour_" + xId).val() + $("#selRest" + (xIdx+1-0) + "_T_Minute_" + xId).val() - 0;

			//日付またぎの調整
			if( x_HourMinute_Syukkin_F > PrvTime_F ){
				PrvTime_F = PrvTime_F + 2400 - 0;
			}
			if( x_HourMinute_Syukkin_F > PrvTime_T ){
				PrvTime_T = PrvTime_T + 2400 - 0;
			}
			if( x_HourMinute_Syukkin_F > NxtTime_F ){
				NxtTime_F = NxtTime_F + 2400 - 0;
			}
			if( x_HourMinute_Syukkin_F > NxtTime_T ){
				NxtTime_T = NxtTime_T + 2400 - 0;
			}
			
			if( PrvTime_F >  NxtTime_F && PrvTime_F > NxtTime_T ){
				//入力順不正
				//                | prvF ---- prvT
				// nxtF ---- nxtT |               
				alert(MSG_TMF610_030);
				$("#selRest" + (xIdx+1-0) + "_F_Hour_" + xId).focus();
				return false;
			}else if( PrvTime_F <= NxtTime_T && NxtTime_T <= PrvTime_T ){
				//prvF < nxtT < prvT(重複 -- nxtT )
				//                 prvF ---- prvT
				//           nxtF ---- nxtT               
				alert(MSG_TMF610_032);
				$("#selRest" + (xIdx+1-0) + "_T_Hour_" + xId).focus();
				return false;
			}else if( NxtTime_F <= PrvTime_F && PrvTime_T <= NxtTime_T ){
				//                 prvF ---- prvT
				//           nxtF --------------- nxtT
				alert(MSG_TMF610_032);
				$("#selRest" + (xIdx+1-0) + "_F_Hour_" + xId).focus();
				return false;
			}else if( PrvTime_F <= NxtTime_F && NxtTime_F <= PrvTime_T ){
				//prvF < nxtF < prvT(重複 -- nxtF )
				//                 prvF ---- prvT
				//                      nxtF ---- nxtT
				alert(MSG_TMF610_032);
				$("#selRest" + (xIdx+1-0) + "_F_Hour_" + xId).focus();
				return false;
			}
		}
	}
	return true;
}



/**
 *機能概要：afChkYukokikanSetteiFoeign(xStrKigenName,xID_From_Y,xID_From_M,xID_From_D,xID_To_Y,xID_To_M,xID_To_D)
 * その他タブの外国人の就労における必要書類の有効期間設定の入力チェック
 */
 
function afChkYukokikanSetteiFoeign(xStrKigenName,xID_From_Y,xID_From_M,xID_From_D,xID_To_Y,xID_To_M,xID_To_D){
	var $xFromY = $("#" + xID_From_Y);
	var $xFromM = $("#" + xID_From_M);
	var $xFromD = $("#" + xID_From_D);
	var $xToY   = $("#" + xID_To_Y);
	var $xToM   = $("#" + xID_To_M);
	var $xToD   = $("#" + xID_To_D);
	//パスポート有効期限(FROM) 入力必須チェック
	if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "" || $xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
		if( !csFuncIsBlank(document.getElementById(xID_From_Y),xStrKigenName + "(FROM・年)") ){
			return false;
		}else if( !csFuncIsBlank(document.getElementById(xID_From_M),xStrKigenName + "(FROM・月)")){
			return false;
		}else if( !csFuncIsBlank(document.getElementById(xID_From_D),xStrKigenName + "(FROM・日)")){
			return false;
		}else if( !csFuncIsBlank(document.getElementById(xID_To_Y),xStrKigenName + "(TO・年)")){
			return false;
		}else if( !csFuncIsBlank(document.getElementById(xID_To_M),xStrKigenName + "(TO・月)")){
			return false;
		}else if( !csFuncIsBlank(document.getElementById(xID_To_D),xStrKigenName + "(TO・日)")){
			return false;
		}
	}
	//(FROM) 日付妥当性チェック
	if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	//(TO) 日付妥当性チェック
	if ($xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}
		//(FROM/TO) 日付妥当性・大小チェック
		if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
			if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				return false;
			}
		}
	}
	return true;
}



/**
 *機能概要：asjSetFocusShuttaikin() エラー時のフォーカス設定処理。
 * apDisplayTabを元に判断する。
 * 
 * @param xIdWork apDisplayTab=="Work"の際にフォーカス設定するID
 */
function asjSetFocusShuttaikin(xIdWork) {
	if (apDisplayTab == "Main") {
		$("#selShuttaikin").focus();
	} else {
		$("#" + xIdWork).focus();
	}
}
/**
 *機能概要：時間をInt化
 *
 * @param jHour 時
 * @param jMin 分
 * @return (jHour * 100 + jMin)でInt化した値
 */
function asjDateToInt(jHour, jMin) {
	if (jHour != 0) {
		jHour = jHour * 100;
	} else {
		jHour = 0;
	}
	if (jMin != 0) {
		jMin = jMin * 1;
	} else {
		jMin = 0;
	}
	return jHour + jMin;
}

/**
 *機能概要：日付フォーマット
 *
 * @param vYear 年
 * @param vMonth 月
 * @param vDay 日
 * @return YYYY/MM/DD
 */
function asjFormatDate(vYear, vMonth, vDay) {
	var xYY = "0000" + vYear;
	var xMM = "00" + vMonth;
	var xDD = "00" + vDay;
	return xYY.substring(xYY.length - 4) + "/" + xMM.substring(xMM.length - 2) + "/" + xDD.substring(xDD.length - 2);
}

/**
 *機能概要：Hiddenに年月日・時分などの値を移す
 */
function asjSetHidden() {
var xIdx;
var xId;

	//----------その他情報タブ
	var $xFromY = $("#txtPassportKigen_Year_F");
	var $xFromM = $("#txtPassportKigen_Month_F");
	var $xFromD = $("#txtPassportKigen_Day_F");
	var $xToY =  $("#txtPassportKigen_Year_T");
	var $xToM =  $("#txtPassportKigen_Month_T");
	var $xToD = $("#txtPassportKigen_Day_T");
		//パスポート有効期限(FROM)
	if( $xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "" ){
		$("#hidPassportKigen_F").val( $xFromY.val() + "/" +  $xFromM.val() + "/" + $xFromD.val());
	}
		//パスポート有効期限(TO)
	if( $xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "" ){
		$("#hidPassportKigen_T").val( $xToY.val() + "/" + $xToM.val() + "/" + $xToD.val());
	}
	
	$xFromY = $("#txtVisaKigen_Year_F");
	$xFromM = $("#txtVisaKigen_Month_F");
	$xFromD = $("#txtVisaKigen_Day_F");
	$xToY =  $("#txtVisaKigen_Year_T");
	$xToM =  $("#txtVisaKigen_Month_T");
	$xToD = $("#txtVisaKigen_Day_T");
		//ビザ有効期限(FROM)
	if( $xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "" ){
		$("#hidVisaKigen_F").val( $xFromY.val() + "/" +  $xFromM.val() + "/" + $xFromD.val());
	}
		//ビザ有効期限(TO)
	if( $xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "" ){
		$("#hidVisaKigen_T").val( $xToY.val() + "/" + $xToM.val() + "/" + $xToD.val());
	}
	
	$xFromY = $("#txtZairyuKikan_Year_F");
	$xFromM = $("#txtZairyuKikan_Month_F");
	$xFromD = $("#txtZairyuKikan_Day_F");
	$xToY =  $("#txtZairyuKikan_Year_T");
	$xToM =  $("#txtZairyuKikan_Month_T");
	$xToD = $("#txtZairyuKikan_Day_T");
		//在留期間(FROM)
	if( $xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "" ){
		$("#hidZairyuKikan_F").val( $xFromY.val() + "/" +  $xFromM.val() + "/" + $xFromD.val());
	}
		//在留期間(TO)
	if( $xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "" ){
		$("#hidZairyuKikan_T").val( $xToY.val() + "/" + $xToM.val() + "/" + $xToD.val());
	}
	
	
	//----------勤務設定タブ
	for (xIdx = 0; xIdx < apstrWeekdayIdList.length; xIdx++) {
		xId = apstrWeekdayIdList[xIdx];
		//基本勤務時間0～7
		$("#hidBaseKinmu_" + xId).val(eval($("#selBaseKinmu_Hour_" + xId).val()) + eval($("#selBaseKinmu_Minute_" + xId).val()) / 60);
		
		//出勤時間開始0～7
		$("#hidShukkin_F_" + xId).val($("#selShukkin_F_Hour_" + xId).val() + ":" + $("#selShukkin_F_Minute_" + xId).val());
		//基本開始時間0～7
		$("#hidBase_F_" + xId).val($("#selBase_F_Hour_" + xId).val() + ":" + $("#selBase_F_Minute_" + xId).val());
		//休憩開始時間1_0～7
		if ($("#selRest1_F_Hour_" + xId).val() == "") {
			$("#hidRest1_F_" + xId).val("");
		} else {
			$("#hidRest1_F_" + xId).val($("#selRest1_F_Hour_" + xId).val() + ":" + $("#selRest1_F_Minute_" + xId).val());
		}
		//休憩開始時間2_0～7
		if ($("#selRest2_F_Hour_" + xId).val() == "") {
			$("#hidRest2_F_" + xId).val("");
		} else {
			$("#hidRest2_F_" + xId).val($("#selRest2_F_Hour_" + xId).val() + ":" + $("#selRest2_F_Minute_" + xId).val());
		}
		//休憩開始時間3_0～7
		if ($("#selRest3_F_Hour_" + xId).val() == "") {
			$("#hidRest3_F_" + xId).val("");
		} else {
			$("#hidRest3_F_" + xId).val($("#selRest3_F_Hour_" + xId).val() + ":" + $("#selRest3_F_Minute_" + xId).val());
		}
		
		//出勤時間終了0～7
		$("#hidShukkin_T_" + xId).val($("#selShukkin_T_Hour_" + xId).val() + ":" + $("#selShukkin_T_Minute_" + xId).val());
		//基本終了時間0～7
		$("#hidBase_T_" + xId).val($("#selBase_T_Hour_" + xId).val() + ":" + $("#selBase_T_Minute_" + xId).val());
		//休憩終了時間1_0～7
		if ($("#selRest1_T_Hour_" + xId).val() == "") {
			$("#hidRest1_T_" + xId).val("");
		} else {
			$("#hidRest1_T_" + xId).val($("#selRest1_T_Hour_" + xId).val() + ":" + $("#selRest1_T_Minute_" + xId).val());
		}
		//休憩終了時間2_0～7
		if ($("#selRest2_T_Hour_" + xId).val() == "") {
			$("#hidRest2_T_" + xId).val("");
		} else {
			$("#hidRest2_T_" + xId).val($("#selRest2_T_Hour_" + xId).val() + ":" + $("#selRest2_T_Minute_" + xId).val());
		}
		//休憩終了時間3_0～7
		if ($("#selRest3_T_Hour_" + xId).val() == "") {
			$("#hidRest3_T_" + xId).val("");
		} else {
			$("#hidRest3_T_" + xId).val($("#selRest3_T_Hour_" + xId).val() + ":" + $("#selRest3_T_Minute_" + xId).val());
		}
	}
	
}


//------ ○従業員検索画面
/**
 *機能概要：Cookieロード
 */
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("SearchShain_DispMaxCnt");
	if (xValue == "") {
		xValue = "15";
	}
	$("#selSearchShain_DispMaxCnt").val(xValue);
	
	// 表示順
	xValue = csGetCookie("SearchShain_SortOrder");
	if (xValue == "") {
		if (apintTenpoKbn == 1) {
			xValue = 1;
		} else {
			xValue = 2;
		}
	}
	$("input[name=rdoSearchShain_SortOrder]").val([xValue]);
	
	// 従業員CDタイプ
	xValue = csGetCookie("SearchShain_CodeType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchShain_CodeType]").val([xValue]);
	asjOnChangeCodeType(xValue);
	
	// 氏名タイプ
	xValue = csGetCookie("SearchShain_NameType");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchShain_NameType]").val([xValue]);
	
	// 退職者設定
	xValue = csGetCookie("SearchShain_Retire");
	if (xValue == "") {
		xValue = 0;
	}
	$("input[name=rdoSearchShain_Retire]").val([xValue]);
	
	// 承認結果
	if ($("#rdoSearchShain_Shonin_1").val() != undefined) {
		xValue = csGetCookie("SearchShain_Shonin");
		if (isNaN(xValue) || xValue < 1 || xValue > 3) {
			xValue = 1;
		}
		$("input[name=rdoSearchShain_Shonin]").val([xValue]);
	}
	
	//表示条件部
	xValue = csGetCookie("rdoGaikokujinYukokikanSettei");
	if( xValue == ""){
		xValue = 0;
	}
	$("input[name=rdoGaikokujinYukokikanSettei]").val([xValue]);
	
	//有効期限テキスト入力可・不可の設定
	asDispYukokigenText();
	//曜日テキストの初期化
	cfYukokigenChange();
}
/**
 *機能概要：Cookie保存
 */
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selSearchShain_DispMaxCnt").val();
	csSetCookie("SearchShain_DispMaxCnt", xValue);
	
	// 表示順
	xValue = $("input[name=rdoSearchShain_SortOrder]:checked").val();
	csSetCookie("SearchShain_SortOrder", xValue);
	
	// 従業員CDタイプ
	xValue = $("input[name=rdoSearchShain_CodeType]:checked").val();
	csSetCookie("SearchShain_CodeType", xValue);
	
	// 氏名タイプ
	xValue = $("input[name=rdoSearchShain_NameType]:checked").val();
	csSetCookie("SearchShain_NameType", xValue);
	
	// 退職者設定
	xValue = $("input[name=rdoSearchShain_Retire]:checked").val();
	csSetCookie("SearchShain_Retire", xValue);
	
	// 承認結果
	if ($("#rdoSearchShain_Shonin_1").val() != undefined) {
		xValue = $("input[name=rdoSearchShain_Shonin]:checked").val();
	} else {
		xValue = 1;
	}
	csSetCookie("SearchShain_Shonin", xValue);
	
	//表示条件区分
	if( $("input[name=rdoGaikokujinYukokikanSettei]:checked").val() != undefined){
		xValue = $("input[name=rdoGaikokujinYukokikanSettei]:checked").val();
	} else {
		xValue = 0;
	}
	csSetCookie("rdoGaikokujinYukokikanSettei",xValue);

}
/**
 *機能概要：企業名変更時の処理
 * (従業員検索画面)
 */
function asjChangeSearchKigyoList() {
	if (frmSearchShain.idKigyoSelector != undefined) {
	
		var jSelTenpoCd = frmMain.hidSearchSelTenpoCd.value;
		if (jSelTenpoCd != ""){
			csChgSecondListValue(frmSearchShain.selTenpoList, frmSearchShain.idKigyoSelector.selectedIndex, null, false, false, valTenpo_S, txtTenpo_S, cntTenpo_S);
		} else {	
			csChgSecondListValue(frmSearchShain.selTenpoList, frmSearchShain.idKigyoSelector.selectedIndex, null, false, false, valTenpo_S, txtTenpo_S, cntTenpo_S);
		}
	}
	//管理区分のリセット
	if ($("#idKanriKubunSelector").size() != 0){$("#idKanriKubunSelector").attr("selectedIndex",0);}
	if ($("#idKanriKubunSelector2").size() != 0){$("#idKanriKubunSelector2").attr("selectedIndex",0);}
	if ($("#idKanriKubunSelector3").size() != 0){$("#idKanriKubunSelector3").attr("selectedIndex",0);}
}
/**
 *機能概要：画面Load時の企業名変更時の処理
 * (従業員検索画面)
 */
function asjLoadSearchKigyoList() {
	if (frmSearchShain.idKigyoSelector != undefined) {
	
		var jSelTenpoCd = frmMain.hidSearchSelTenpoCd.value;
		if (jSelTenpoCd != ""){
			csChgSecondListValue(frmSearchShain.selTenpoList, frmSearchShain.idKigyoSelector.selectedIndex, jSelTenpoCd, false, false, valTenpo_S, txtTenpo_S, cntTenpo_S);
		} else {	
			csChgSecondListValue(frmSearchShain.selTenpoList, frmSearchShain.idKigyoSelector.selectedIndex, null, false, false, valTenpo_S, txtTenpo_S, cntTenpo_S);
		}
	}
}
/**
 *機能概要：従業員CD値指定切り替え対応
 * (従業員検索画面)
 *
 * @param xCodeType 店舗CD値指定
 */
function asjOnChangeCodeType(xCodeType) {
	if (xCodeType == 0) {
		$("#txtSearchShain_CodeTo").attr("disabled","disabled");
		$("#txtSearchShain_CodeTo").addClass("txtDisabled");
	} else {
		$("#txtSearchShain_CodeTo").removeAttr("disabled");
		$("#txtSearchShain_CodeTo").removeClass("txtDisabled");
	}
}

/**
 *機能概要：検索押下処理
 * (従業員検索画面)
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 * @param xSearchExecuteFlg 検索実行ボタン押下時かどうかのフラグ
 */
function asjSearchShain_Begin(xHoukou, xRcdNumber, xSearchExecuteFlg) {
var xDispMaxCnt;
var xSortOrder;
var xSelectKigyo;
var xSelectTenpo;
var xSelectBusho;
var xCodeFrom;
var xCodeTo;
var xCodeType;
var xName;
var xNameType;
var xRetire;
var xShonin;
var jKanriKbn;
var jKanriKbn2;
var jKanriKbn3;
var jRdoYukokikan;
var jtxtYukokikan;
var xFcMode;
var xLogonKigyoCd;
var xLogonUserId;
var xDebugMode;
var xProcId = $("#hidProcId").val();

	// 検索ボタン使用不可の場合、処理を抜ける
	if ($("#imgSubSearch").css("opacity") != "1") {
		return;
	}

    //部署リスト表示チェック
	if (xSearchExecuteFlg == 1 && $("#selBushoList").val() == null) {
	    alert("部署リストが読み込まれていないため、検索できません。");
	    return false;
	}

    //部署名選択チェック
	if (xSearchExecuteFlg == 1 && frmSearchShain.selBushoList.value == "") {
	    alert("部署名を選択してください");
	    return;
	}
	
	// 全角から半角へ変更(From)
	csFuncToHankaku(frmSearchShain.txtSearchShain_CodeFrom);
	// 数値チェック(From)
	if (!csFuncIsCode(frmSearchShain.txtSearchShain_CodeFrom, 1)) {
		return;
	}
	if ($("input[name=rdoSearchShain_CodeType]:checked").val() == 1) {
		// 全角から半角へ変更(To)
		csFuncToHankaku(frmSearchShain.txtSearchShain_CodeTo);
		// 数値チェック(To)
		if (!csFuncIsCode(frmSearchShain.txtSearchShain_CodeTo, 1)) {
			return;
		}
		// 大小比較チェック
		if (!csFuncNumcompare(frmSearchShain.txtSearchShain_CodeFrom, frmSearchShain.txtSearchShain_CodeTo)) {
			return;
		}
	}
	// 日付妥当性チェック（表示条件（外国人）部
	if( $("input[name=rdoGaikokujinYukokikanSettei]:checked").val() == "2" ){	//ラジオボタンが「登録あり」のとき
		if( $("#txtYukokigen_Year").val() != "" || $("#txtYukokigen_Month").val() != "" || $("#txtYukokigen_Day").val() != "" ){
			if (!cfValidateIsDate_ById("txtYukokigen_Year", "txtYukokigen_Month", "txtYukokigen_Day")) {
				frmSearchShain.txtYukokigen_Year.focus();
				return false;
			}
		}
	}
	
	
	// Sqlチェック(名称)
	csFuncChkSQL(frmSearchShain.txtSearchShain_Name);
	
	// 検索条件の隠し項目へのセット
	asjSetSearchCondition();
	
	// Wait画像表示
	$("#search_shain_divWait").show();
	// 明細クリア
	$("#search_shain_divMeisaiBlock").html("");
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	
	// 検索入力値を取得
	xDispMaxCnt = $("#selSearchShain_DispMaxCnt").val();
	xSortOrder	= $("input[name=rdoSearchShain_SortOrder]:checked").val();
	if ($("#idKigyoSelector").val() != undefined) {
		xSelectKigyo = $("#idKigyoSelector").val();
	} else {
		xSelectKigyo = "0";
	}
	if ($("#selTenpoList").val() != undefined) {
		xSelectTenpo = $("#selTenpoList").val();
	} else {
		xSelectTenpo = apTenpoCd;
	}
	if ($("#selBushoList").val() != null) {
	    xSelectBusho = $("#selBushoList").val().toString();
	} else {
	    xSelectBusho = $("#selBushoList_SearchInitValue").val();
	}
	
	xCodeFrom	= $("#txtSearchShain_CodeFrom").val();
	xCodeTo		= $("#txtSearchShain_CodeTo").val();
	xCodeType	= $("input[name=rdoSearchShain_CodeType]:checked").val();
	xName		= $("#txtSearchShain_Name").val();
	xNameType	= $("input[name=rdoSearchShain_NameType]:checked").val();
	xRetire		= $("input[name=rdoSearchShain_Retire]:checked").val();
	if ($("#rdoSearchShain_Shonin_1").val() != undefined) {
		xShonin = $("input[name=rdoSearchShain_Shonin]:checked").val();
	} else {
		xShonin = 0;
	}
	
	jKanriKbn = frmMain.hidSearchKanriKubun.value;
	jKanriKbn2 = frmMain.hidSearchKanriKubun2.value;
	jKanriKbn3 = frmMain.hidSearchKanriKubun3.value;
	if (jKanriKbn == "") {
		jKanriKbn = "0";
	}
	if (jKanriKbn2 == "") {
		jKanriKbn2 = "0";
	}
	if (jKanriKbn3 == "") {
		jKanriKbn3 = "0";
	}
	jRdoYukokikan = $("input[name=rdoGaikokujinYukokikanSettei]:checked").val();
	if( jRdoYukokikan != "2" ){
		jtxtYukokikan = "9999/99/99"
	}else if( $("#txtYukokigen_Year").val() + $("#txtYukokigen_Month").val() + $("#txtYukokigen_Day").val() == "" ){
		jtxtYukokikan = "9999/99/99"
	}else{
		jtxtYukokikan = $("#txtYukokigen_Year").val() + "/" + ("0" + $("#txtYukokigen_Month").val()).slice(-2) + "/" + ("0" + $("#txtYukokigen_Day").val()).slice(-2)
	}

	xFcMode = frmMain.hidSearchFcMode.value;
	xLogonKigyoCd = frmMain.hidSearchLogonKigyoCd.value;
	xLogonUserId = frmMain.hidSearchLogonUserId.value;
	xDebugMode = frmMain.hidSearchDebugMode.value;

	//検索方向・検索ページ数を保持
	$('#hidSearchRecNo').val(xRcdNumber);
	$('#hidSearchHoukou').val(xHoukou);

	var xDataMap = {
	    KigyoCd: apKigyoCd
			, SelectKigyo: xSelectKigyo
			, SelectTenpo: xSelectTenpo
			, SelectBusho: xSelectBusho
			, CodeFrom: xCodeFrom
			, CodeTo: xCodeTo
			, CodeType: xCodeType
			, Name: EscapeSJIS(xName)
			, NameType: xNameType
			, Retire: xRetire
			, Shonin: xShonin
			, SortOrder: xSortOrder
			, DispMaxCnt: xDispMaxCnt
			, Houkou: xHoukou
			, RcdNumber: xRcdNumber
			, TenpoKbn: apintTenpoKbn
			, kanriKbn: jKanriKbn
			, kanriKbn2: jKanriKbn2
			, kanriKbn3: jKanriKbn3
			, rdoYukokikan: jRdoYukokikan
			, txtYukokigen: jtxtYukokikan
            , FcMode: xFcMode
            , LogonKigyocd: xLogonKigyoCd
            , LogonUserId: xLogonUserId
            , DebugMode: xDebugMode
	}
    // 明細ページ読込み開始
	csAspitLoad({
	    selector: "#search_shain_divMeisaiBlock"
        , name: "funcName"
        , url: "../tmf610/sub_search_shain.asp #divSearchResult"
        , data: xDataMap
        , procid: xProcId
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
            // Wait画像非表示
            $("#search_shain_divWait").hide();
            // 通信成功
            if (responseText.indexOf("selSearchShainPage") >= 0) {
                // 検索条件を隠す
                $("#search_shain_div_search_condition_tbl").toggle(false);
                $("#imgSearchShainSearchAgain").toggle(true);
            }

        }
         , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
             // Wait画像非表示
             $("#search_shain_divWait").hide();
             // 通信失敗
             alert("非同期通信に失敗しました");
         }
        , complete: function (responseText, textStatus, jqXHR) {
            // 検索ボタンを使用可能に
            $("#imgSubSearch").css("opacity", "1");
            $("#imgSubClear").css("opacity", "1");
        }
	});
	asjSaveCookieData();
}

/**
 *機能概要：検索条件復活
 * (従業員検索画面)
 */
function asjSearchShain_ShowCondition() {
	$("#search_shain_divMeisaiBlock").html("");
	$("#search_shain_divWait").hide();
	$("#search_shain_div_search_condition_tbl").toggle(true);
	$("#imgSearchShainSearchAgain").toggle(false);
}

/**
 *機能概要：ページ遷移処理（前のデータ）
 * (従業員検索画面)
 */
function asjMovePrevPage() {
	var xRcdNumber = $("#hidSearchShain_RcdNumber").val();
	
// --- add sta Rev 11.9.6 by y.ikematsu ---
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 2;
// --- add end Rev 11.9.6 by y.ikematsu ---
	
	asjSearchShain_Begin(2, xRcdNumber, 0);
}

/**
 *機能概要：ページ遷移処理（次のデータ）
 * (従業員検索画面)
 */
function asjMoveNextPage() {
	var xRcdNumber = $("#hidSearchShain_RcdNumber").val();
	
// --- add sta Rev 11.9.6 by y.ikematsu ---
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xRcdNumber;
	frmMain.hidSearchHoukou.value = 1;
// --- add end Rev 11.9.6 by y.ikematsu ---
	
	asjSearchShain_Begin(1, xRcdNumber, 0);
}

/**
 *機能概要：ページ遷移処理（指定ページ）
 * (従業員検索画面)
 */
function asjMovePage(xPage) {
	var xDispMaxCnt = $("#hidSearchShain_DispMaxCnt").val();

// --- add sta Rev 11.9.6 by y.ikematsu ---
	// ページ数、検索方向設定
	frmMain.hidSearchRecNo.value = xDispMaxCnt * (xPage - 2);
	frmMain.hidSearchHoukou.value = 1;
// --- add end Rev 11.9.6 by y.ikematsu ---
	
	asjSearchShain_Begin(1,  xDispMaxCnt * (xPage - 2), 0);
}

/**
 *機能概要：ページをクリアする
 * (従業員検索画面)
 */
function asjSearchShain_Clear() {
	$("#search_shain_divMeisaiBlock").html("");
	$("#search_shain_divWait").hide();
	
	//SelectBox TextBox の値を全て初期値に
	$("#txtSearchShain_CodeFrom").val("");
	$("#txtSearchShain_CodeTo").val("");
	$("#txtSearchShain_Name").val("");
	if (cfIsSingleSelectBox("idKigyoSelector") == true){
		$("#idKigyoSelector").attr("selectedIndex",0)
		$("#idKigyoSelector").change();
		if ($("#selTenpoList").size() != 0){$("#selTenpoList").attr("selectedIndex",0);}
		setTimeout('$("#idKanriKubunSelector").attr("selectedIndex",0)',500);
		setTimeout('$("#idKanriKubunSelector2").attr("selectedIndex",0)',500);
		setTimeout('$("#idKanriKubunSelector3").attr("selectedIndex",0)',500);
	}else{
		if ($("#selTenpoList").size() != 0){$("#selTenpoList").attr("selectedIndex",0);}
		if ($("#idKanriKubunSelector").size() != 0){$("#idKanriKubunSelector").attr("selectedIndex",0);}
		if ($("#idKanriKubunSelector2").size() != 0){$("#idKanriKubunSelector2").attr("selectedIndex",0);}
		if ($("#idKanriKubunSelector3").size() != 0){$("#idKanriKubunSelector3").attr("selectedIndex",0);}
	}
	frmSearchShain.reset();
	$("#txtYukokigen_Year").val("");
	$("#txtYukokigen_Month").val("");
	$("#txtYukokigen_Day").val("");
	asjLoadCookieData();
}

/**
 *機能概要：承認処理
 * (従業員検索画面)
 * 
 * @param xNum 対象件数
 */
function asjSearchShain_Shonin(xNum) {
var xIdx;
var xProcId = $("#hidProcId").val();

	var xCheckedList = new Array();
	for (xIdx = 0; xIdx < xNum; xIdx++) {
		if ($("#chkSearchShainShonin_" + xIdx).is(":checked")) {
			xCheckedList.push($("#chkSearchShainShonin_" + xIdx).val());
		}
	}
	if (xCheckedList.length == 0) {
		// 承認対象をチェックしてください。
		alert(MSG_TMF610_018);
		return;
	}
	
	// Wait画像表示
	$("#search_shain_divWait").show();
	// 明細クリア
	$("#search_shain_divMeisaiBlock").html("");
	// 検索ボタンを使用不可に
	$("#imgSubSearch").css("opacity", "0.3");
	$("#imgSubClear").css("opacity", "0.3");
	$("#imgSearchShainSearchAgain").toggle(false);
	var xDataMap = {
	    CheckedList	: xCheckedList.join(",")
	}
    // 明細ページ読込み開始
	csAspitLoad({
	    selector: "#search_shain_divMeisaiBlock"
        , name: "asjSearchShain_Shonin"
        , url: "../tmf610/sub_search_shain_shonin.asp #divShoninhResult"
        , data: xDataMap
        , procid: xProcId
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
            // Wait画像非表示
            $("#search_shain_divWait").hide();
            // 通信成功
            $("#search_shain_div_search_condition_tbl").toggle(true);
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // Wait画像非表示
            $("#search_shain_divWait").hide();
            // 通信失敗
            alert("非同期通信に失敗しました");
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // 検索ボタンを使用可能に
            $("#imgSubSearch").css("opacity", "1");
            $("#imgSubClear").css("opacity", "1");
        }
	});
}

/**
 *機能概要：従業員選択画面の選択処理
 * (従業員検索画面)
 *
 * @param xKigyoCd 企業CD
 * @param xShainCd 社員CD
 * @param xName 名称
 */
function asjChoiceShain(xKigyoCd, xShainCd) {
	frmMain.hidPhase.value = P_CON_PHASE_SELECT;
	frmMain.hidKigyoCd.value = xKigyoCd;
	frmMain.hidShainCd.value = xShainCd;
	frmMain.submit();
}

/**
 *機能概要：検索条件の保持
 * (従業員検索画面)
 */
function asjSetSearchCondition() {

	frmMain.hidSearchDispMaxCnt.value  = $("#selSearchShain_DispMaxCnt").val();
	frmMain.hidSearchSortOrder.value   = $("input[name=rdoSearchShain_SortOrder]:checked").val();
	frmMain.hidSearchSelTenpoCd.value = $("#selTenpoList").val();
	$("#selBushoList_SearchInitFlg").val("1");
	if ($("#selBushoList").val() != undefined && $("#selBushoList").val() != null) {
	    frmMain.hidSearchSelBushoCd.value = $("#selBushoList").val();
	}
	frmMain.hidSearchShainCdFrom.value = $("#txtSearchShain_CodeFrom").val();
	frmMain.hidSearchShainCdTo.value   = $("#txtSearchShain_CodeTo").val();
	frmMain.hidSearchCdType.value	   = $("input[name=rdoSearchShain_CodeType]:checked").val();
	frmMain.hidSearchShainNm.value	   = $("#txtSearchShain_Name").val();
	frmMain.hidSearchNmType.value	   = $("input[name=rdoSearchShain_NameType]:checked").val();
	frmMain.hidSearchRetire.value	   = $("input[name=rdoSearchShain_Retire]:checked").val();
	frmMain.hidSearchExecFlg.value = 1;

	frmMain.hidSearchFcMode.value       = $("#hidSearchFcMode").val();
	frmMain.hidSearchLogonKigyoCd.value = $("#hidSearchLogonKigyoCd").val();
	frmMain.hidSearchLogonUserId.value  = $("#hidSearchLogonUserId").val();
	frmMain.hidSearchDebugMode.value    = $("#hidSearchDebugMode").val();
	
	if (frmMain.hidSearchClickFlg.value == 1 ){
		// 再検索実行時 -- 隠し項目より取得
		frmMain.hidSearchKanriKubun.value  = frmMain.hidSearchKanriKubun.value;
		frmMain.hidSearchKanriKubun2.value  = frmMain.hidSearchKanriKubun2.value;
		frmMain.hidSearchKanriKubun3.value  = frmMain.hidSearchKanriKubun3.value;
	} else {
		// 通常検索実行時 -- ﾏﾙﾁｾﾚｸﾄの値から取得
		frmMain.hidSearchKanriKubun.value  = asjGetMultipleValue(frmSearchShain.selKanriKbn);
		frmMain.hidSearchKanriKubun2.value  = asjGetMultipleValue(frmSearchShain.selKanriKbn2);
		frmMain.hidSearchKanriKubun3.value  = asjGetMultipleValue(frmSearchShain.selKanriKbn3);
	}
	
	frmMain.hidSearchYukokigenYear.value		= $("#txtYukokigen_Year").val();
	frmMain.hidSearchYukokigenMonth.value		= $("#txtYukokigen_Month").val();
	frmMain.hidSearchYukokigenDay.value			= $("#txtYukokigen_Day").val();
	
	// 以下はオブジェクト存在時のみセット
	if ($("#idKigyoSelector").val() != undefined) {
		frmMain.hidSearchSelKigyoCd.value = $("#idKigyoSelector").val();
	}
	
	if ($("#hidSearchShonin").val() != undefined) {
		frmMain.hidSearchShonin.value = $("input[name=rdoSearchShain_Shonin]:checked").val();
	}
		
	// 検索押下フラグを戻す
	frmMain.hidSearchClickFlg.value = 0;
}

/**
 *機能概要：検索条件の保持
 * (従業員検索画面)
 */
function asjSearchAgainExecute(jSearchClickFlg) {
	var jSearchExecFlg  = $("#hidSearchExecFlg").val();
	var jRecNo = $("#hidSearchRecNo").val();
	var jHoukou = $("#hidSearchHoukou").val();
	
	if(jSearchExecFlg == "1" && jSearchClickFlg == "1"){
		asjSearchShain_Begin(jHoukou,jRecNo,0);
	}
}

/**
 *機能概要：ﾏﾙﾁｾﾚｸﾄからの値取得
 */
function asjGetMultipleValue(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';
	
	if (jLength > 0){
		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return '0';
		}
	
		for (var jIdx=0; jIdx < jLength; jIdx++){
	
			if (vObject[jIdx].selected == true){
			//選択されている
				if (jValueTxt == ''){
					jValueTxt = jValueTxt + vObject[jIdx].value;
				} else {
					jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
				}
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	
	return jValueTxt;
}

/**
 *機能概要：応援店舗チェックのdisabled制御
 */
function asSetDisable_OuenTenpo(){
var jIdx;
	if (document.frmMain.chkAllTenpoOuen){
		if (document.frmMain.chkAllTenpoOuen.checked){
			//全店舗応援チェックの場合
			for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++){
			    document.frmMain.chkTenpoOuen[jIdx].disabled = true;
			    document.frmMain.txtOuenKotsuhi[jIdx].disabled = true;
			    $("input[name=rdoShiharai_" + jIdx + "]").prop("disabled", true);
			    $("#lblKotsuhiFutan_" + jIdx + ", #lblShiharai0_" + jIdx + ", #lblShiharai1_" + jIdx).css('color', 'gray');
            }
			document.frmMain.btnOuenTenpoAllClear.disabled = true;
		}else{
			//全店舗応援チェック解除の場合
			for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++){
			    document.frmMain.chkTenpoOuen[jIdx].disabled = false;
			    if (document.frmMain.chkTenpoOuen[jIdx].checked) {
			        document.frmMain.txtOuenKotsuhi[jIdx].disabled = false;
			        $("input[name=rdoShiharai_" + jIdx + "]").prop("disabled", false);
			        $("#lblKotsuhiFutan_" + jIdx + ", #lblShiharai0_" + jIdx + ", #lblShiharai1_" + jIdx).css('color', 'black');
                }
            }
			document.frmMain.btnOuenTenpoAllClear.disabled = false;
		}
	}
}

/**
 *機能概要：選択応援店舗チェックのdisabled制御
 */
function asSetDisabled_OuenTranseCost() {
    var jIdx;
    for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++) {
        if (document.frmMain.chkTenpoOuen[jIdx].checked) {
            if (!document.frmMain.chkAllTenpoOuen.checked) {
                document.frmMain.txtOuenKotsuhi[jIdx].disabled = false;
                $("input[name=rdoShiharai_" + jIdx + "]").prop("disabled", false);
                $("#lblKotsuhiFutan_" + jIdx + ", #lblShiharai0_" + jIdx + ", #lblShiharai1_" + jIdx).css('color', 'black');
            }
        } else {
            document.frmMain.txtOuenKotsuhi[jIdx].disabled = true;
            $("input[name=rdoShiharai_" + jIdx + "]").prop("disabled", true);
            $("#lblKotsuhiFutan_" + jIdx + ", #lblShiharai0_" + jIdx + ", #lblShiharai1_" + jIdx).css('color', 'gray');
        }
    }
}

/**
 *機能概要：応援店舗チェックの全選択解除
 */
function asSetClear_OuenTenpo(){
var jIdx;

	if (confirm('全ての店舗選択を解除してもよろしいですか？')){
		for (jIdx = 0; jIdx < document.frmMain.chkTenpoOuen.length; jIdx++){
			document.frmMain.chkTenpoOuen[jIdx].checked = false;
			document.frmMain.txtOuenKotsuhi[jIdx].disabled = true;
			$("input[name=rdoShiharai_" + jIdx + "]").prop("disabled", true);
			$("#lblKotsuhiFutan_" + jIdx + ", #lblShiharai0_" + jIdx + ", #lblShiharai1_" + jIdx).css('color', 'gray');
        }
	}
}

/**
 *機能概要：クッキー保存
 */
function asjSetCookie() {
var xValue;

	// 更新後表示内容
	xValue = $("input[name=rdoKoshinDisp]:checked").val();
	csSetCookie("KoshinDispType", xValue);

}

/**
 *機能概要：クッキー保存
 */
function asjGetCookie() {
var xValue;

	// 更新後表示内容
	xValue = csGetCookie("KoshinDispType");

	if (xValue == "") {
		xValue = 2;
	}
	
	$("input[name=rdoKoshinDisp]").val([xValue]);

}

//シフトパターンリスト作成
function asLoadShiftPattern() {
    var xProcId = $("#hidProcId").val();
	//店舗・新店舗は、活性のときにのみ渡す。それ以外は０。
    var TenpoCd_N;
	if( $("#selTenpo_N").attr("disabled") == false ){
		TenpoCd_N = $("#selTenpo_N").val();
	}else{
		TenpoCd_N= 0;
	}
	
	
    //パラメータ取得 
    var xDataMap = {
       lngLogonKigyoCd	    : $("#hidKigyoCd").val()
	  ,intSelTenpo		    : $("#selTenpo").val()
	  ,intSelNewTenpo	    : TenpoCd_N
	  ,intDisplaySetting	: P_CON_SHIFTPATTERN_DISPLAYSETTING
	}
    //Ajax実行
    csAspitAjax({
        name: "asLoadShiftPattern"
        , url: "../../te/common/shift_pattern/ShiftPatternData_ajax.asp"
        , data: xDataMap
        , procid: xProcId
        , success: function (text, textStatus, jqXHR) { // 正常系処理
            asConsoleLog(text);
            try {
                apShiftPatternData = $.parseJSON(text);

                for (xIdx = 0; xIdx < apstrWeekdayIdList.length; xIdx++) {
                    //シフトパターンリスト作成
                    asCreateOptions_ShiftType("selShiftPattern_" + apstrWeekdayIdList[xIdx], apShiftPatternData);
                    //シフトパターンリスト活性制御
                    asjOnchangeShukkinKbn(apstrWeekdayIdList[xIdx]);
                }
            } catch (e) {
                asConsoleLog(e);
            }

        }
        , error: function (qXHR, textStatus, errorThrown) { // Ajaxエラー時処理
        }
        , complete: function (jqXHR, textStatus) { // 共通後処理   

        }
    });


}

//F12開発者ツールのコンソールにエラー内容を出力
function asConsoleLog(vMessage) {
    if (window.console) {
        var xTmp = "[" + (+new Date()) + "]";
        window.console.log(xTmp, vMessage);
    }
}
/************************************************************************
*  JS関数名    : afAjaxWaitShow
*  機能概要    : ajaxWait画像の表示
*  引数        : 無し
*  備考        : メッセージ表示部を非表示に
*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
************************************************************************/
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").show();
    $("#idCommonMessageBlock").hide();
}

/************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.25 新規作成 by 藤本
'************************************************************************/
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}

// Ajaxエンコーディング用Javascriptの読み込み
$(function () {
    var script_tag = document.createElement("script");
    script_tag.type = "text/javascript";
    script_tag.src = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});