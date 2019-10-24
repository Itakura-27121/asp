<!-- copy_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Copy() 
'*  機能概要    : 複写登録画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
	'配送パターンセレクトボックスを利用
	Call csIncludeHaisoPatternSelectHeader_Shiiresaki("idHaisoSelector", apblnConst_DebugMode)

	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

var xRetFlg

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (!asCheckInput()) {break;};

				// 検索実行
				asMeisaiSearch();
				break;
			case "imgReset":	// 『入力リセット』

				asReset(true);
				break;
			
			case "imgReturnStep":   //『前のステップへ戻る』
			
                //div領域の表示状態で戻り先を判定
                if (document.getElementById('divMeisai').style.display == 'block'){
                    //ステップ2→ステップ1
                    asStepImageChange(1);
                    
                }else if(document.getElementById('divCopyTo').style.display == 'block'){
                    //ステップ3→ステップ2
                    asStepImageChange(2);
                }
			    //asReturnStep(); 
			    break;
			case "imgCmdCopyCancel":	// 『複写中止』（コマンド）
				// 処理モードをセット
	            if (!confirm("複写を中止しますが、よろしいですか？")) {
		            break;
                }
				$("#hidShoriMode").val("");
				frmReload.submit();
				break;

			case "imgCmdCheck":	// 『確認』（コマンド）

				// 必須チェック
				if (!asCheckCopyTarget()) {break;};

	            
	            //複写確認処理
	            asCopyConfirm();

				break;
				
			case "imgCmdUpdate": // 『更新』（コマンド）
                //更新確認
	            if (!confirm("更新します。よろしいですか？")) {
		            break;
                }
			    afCopyUpdate();
			    break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	<%' 表示条件1のラジオボタン変更時処理 %>
	$("input[name=rdoKobetu]").click(asChangerdoKobetuMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdCopyCancel]").css("display", "block");
	$("#imgBackToMenu").css("display", "none");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// divJyoken内要素の表示制御
	asReset(false);

    asStepImageChange(1);

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
	    <%' 企業セレクト連動 %>
	    $("#idKigyoSelector").change();
	}
	
	<%' 表示条件1 %>
	asChangerdoKobetuMethod();
	<%' 店舗セレクト %>
	$("#idTenpoSelector").val(0);
	<%' 配送パターン %>
	$("#idHaisoSelector").val(0);
	
	
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asCheckInput(){

	<%'店舗名：必須チェック%>
	xValues = $("#idTenpoSelector").val() || [];
	if (xValues.length == 0) {
		<%'店舗名を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		$("#idTenpoSelector").focus();
		return false;
	}
	
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangerdoKobetuMethod
'*	機能概要    : 表示条件２の非活性切り替え
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asChangerdoKobetuMethod(){
    if ($("input[name=rdoKobetu]:checked").val() == "<%= P_CON_KOBETU_ONLY %>"){
		//表示条件2を非活性
		$("input[name=rdoJyoui]").attr("disabled","disabled");
	} else {
		//表示条件2を活性
		$("input[name=rdoJyoui]").removeAttr("disabled");
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divKensakuDetail').style.display == 'none'){
	    asSetDetailDisplay(1);
	} else {
	    asSetDetailDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetDetailDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asSetDetailDisplay(vFlg) {
	if (vFlg == 0){
		//非表示にする
		document.getElementById('divKensakuDetail').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を開く'
	}else{
		//表示させる
		document.getElementById('divKensakuDetail').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'************************************************************************
%>
function asMeisaiSearch() {

    var SelectedKigyoCD

    //店舗名称取得
    var SelectedTenpoName = $("#idTenpoSelector option:selected" ).map(function() {
        return $(this).text();
    }).get().join(",");

    //選択企業CD取得(当日配送区分存在チェック用)
    if($("#idKigyoSelector").attr("selectedIndex") == 0){
        //選択無しの場合、セレクトボックス内の企業CD全て取得
        for(var xIdx = 1; xIdx < $("#idKigyoSelector option").length; xIdx++) {
            if(xIdx == 1){
                SelectedKigyoCD = $("#idKigyoSelector option:eq(" + xIdx + ")").val();
            }else{
                SelectedKigyoCD = SelectedKigyoCD + "," + $("#idKigyoSelector option:eq(" + xIdx + ")").val();
            }
        }
    }else{
        //選択無し以外は選択企業CDを取得
        SelectedKigyoCD = $("#idKigyoSelector" ).val()
    }

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// 複写確認Divをクリア
	$("#divConfirm").html("");

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : "<% = apstrSysDate %>"
		, lngEigyosho           : $("#idEigyoshoSelector" ).val()
		, strEigyoshoNm         : afAjaxSearch_EscapeSJIS($("#idEigyoshoSelector option:selected" ).text())
		, lngKigyo              : $("#idKigyoSelector" ).val()
		, strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected" ).text())
		, intTenpo              : $("#idTenpoSelector" ).val().join(",")
		, strTenpoNm            : afAjaxSearch_EscapeSJIS(SelectedTenpoName)
		, intHaiso              : $("#idHaisoSelector" ).val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#idHaisoSelector option:selected" ).text())
		, intKobetu             : $("input[name=rdoKobetu]:checked").val()
		, intJyoui              : $("input[name=rdoJyoui]:checked").val()
		, intTorihiki           : $("input[name=rdoTorihiki]:checked").val()
		, intKensaku            : "<%= apintCopyFrom_FukushaKbn %>"
        , lngDispPage			: 1
        , lngMeisaiDispCnt		: 999
        , intShoriMode          : "<% = apintDefault_ShoriMode %>"
		, lngCopyFromKigyo      : "<% = aplngCopyFrom_KigyoCD %>"
		, lngCopyFromEigyosho   : "<% = aplngCopyFrom_SEigyoshoCD %>"
		, intCopyFromTenpo      : "<% = apintCopyFrom_TenpoCD %>"
		, intCopyFromHaiso      : "<% = apintCopyFrom_HaisoCD %>"
		, intCopyFromNohinbi_0  : $("#idCopyFromNohinbi_0").val()
		, intCopyFromNohinbi_1  : $("#idCopyFromNohinbi_1").val()
		, intCopyFromNohinbi_2  : $("#idCopyFromNohinbi_2").val()
		, intCopyFromNohinbi_3  : $("#idCopyFromNohinbi_3").val()
		, intCopyFromNohinbi_4  : $("#idCopyFromNohinbi_4").val()
		, intCopyFromNohinbi_5  : $("#idCopyFromNohinbi_5").val()
		, intCopyFromNohinbi_6  : $("#idCopyFromNohinbi_6").val()
		, intCopyFromIkoFlg     : $("#hidIkoFlg").val()
		, strSelectedKigyoCD    : SelectedKigyoCD
		, intCopyTuikaHaisoKbn  : $("#hidCopyTuikaHaisoKbn").val()
	}
	
	asMeisaiDisplay(xDataMap);

}

<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tmf870/meisai_ajax_search.asp"
		  , vDataMap
		  , function(text, status) {asDisplay_CallBack(text, status);}
		);
}
function asDisplay_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
            asSetDetailDisplay(0);
	        // ajaxWait画面非表示化
	        afAjaxWaitHide();
			return;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
            asSetDetailDisplay(0);
	        // ajaxWait画面非表示化
	        afAjaxWaitHide();
			return;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			
            document.getElementById('divStepImg').style.display = 'block';
			asStepImageChange(2);
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		asErrorDisp();
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}

	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asStepImageChange
'*	機能概要    : ステップ画像・ボタン表示非表示を切り替え
'*	引数        : vFlg      ：ステップ数
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'************************************************************************
%>
function asStepImageChange(vFlg) {

    switch(vFlg) {
        case 1:     //ステップ1
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_COPY_STEP1_ON%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_COPY_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_COPY_STEP3_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "none");
        	//コマンドボタン
	        $("img[name=imgCmdSearch]").css("display", "block");
	        $("img[name=imgCmdCheck]").css("display", "none");
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('divCopyFrom').style.display = 'block';
            document.getElementById('divKensaku').style.display = 'block';
            asSetDetailDisplay(1);
            document.getElementById('divMeisai').style.display = 'none';
            document.getElementById('divCopyTo').style.display = 'none';
            //複写確認エラーメッセージの消去
            $("#divConfirm").html("");
            $("#divConfirm").hide();
            break;
        case 2:     //ステップ2
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_COPY_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_COPY_STEP2_ON%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_COPY_STEP3_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
	        $("img[name=imgCmdSearch]").css("display", "none");
	        $("img[name=imgCmdCheck]").css("display", "block");
        	$("img[name=imgCmdUpdate]").css("display", "none");
            //div領域
            document.getElementById('divCopyFrom').style.display = 'block';
            document.getElementById('divKensaku').style.display = 'none';
            document.getElementById('divMeisai').style.display = 'block';
            document.getElementById('divCopyTo').style.display = 'none';
            break;
        case 3:     //ステップ3
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_COPY_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_COPY_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_COPY_STEP3_ON%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
	        $("img[name=imgCmdSearch]").css("display", "none");
	        $("img[name=imgCmdCheck]").css("display", "none");
        	$("img[name=imgCmdUpdate]").css("display", "block");
            //div領域
            document.getElementById('divCopyFrom').style.display = 'block';
            document.getElementById('divKensaku').style.display = 'none';
            document.getElementById('divMeisai').style.display = 'none';
            document.getElementById('divCopyTo').style.display = 'block';
            break;
    }
    
}

<%
'************************************************************************
'*	JS関数名    : asReturnStep
'*	機能概要    : 前のステップへ戻る
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asReturnStep() {

    //div領域の表示状態で戻り先を判定
    if (document.getElementById('divMeisai').style.display == 'block'){
        //ステップ2→ステップ1
        asStepImageChange(1);
        document.getElementById('divCopyFrom').style.display = 'block';
        document.getElementById('divKensaku').style.display = 'block';
        document.getElementById('divMeisai').style.display = 'none';
        document.getElementById('divCopyTo').style.display = 'none';
        
    }else if(document.getElementById('divCopyTo').style.display == 'block'){
        //ステップ3→ステップ2
        asStepImageChange(2);
        document.getElementById('divCopyFrom').style.display = 'block';
        document.getElementById('divKensaku').style.display = 'none';
        document.getElementById('divMeisai').style.display = 'block';
        document.getElementById('divCopyTo').style.display = 'none';
    
    }
}
<%
'************************************************************************
'*	JS関数名    : asErrorDisp
'*	機能概要    : エラー時のdiv非表示処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asErrorDisp() {

    document.getElementById('divStepImg').style.display = 'none';
    document.getElementById('divCopyFrom').style.display = 'none';
    document.getElementById('divKensaku').style.display = 'none';
    document.getElementById('divMeisai').style.display = 'none';
    document.getElementById('divCopyTo').style.display = 'none';
	$("img[name=imgCmdUpdate]").css("display", "none");

}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 複写対象未選択チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asCheckCopyTarget(){

var xErrFlg
var xIdx
var xErrTarget
var xYoubiCnt
var xErrMsg;

    xErrFlg = false;
    
	//複写対象：必須チェック
    $("input[name='chkTarget']").each(function(){
        if ($(this).attr("checked") == true){
            xErrFlg = true;
            return;
        }
    });
    if(!xErrFlg){
        alert("複写対象を1つ以上選択してください");
        return false;
    }

    <%If apintCopyFrom_FukushaKbn = P_CON_KENSAKU_HAISO Then%>
        xIdx = 0;
        xErrTarget = "";
        //納品日に対する締時間が設定しているかチェック(上位情報含む)
        $("#idDisplayMeisai input:checkbox").each(function(){
            if ($(this).attr("checked") == true){
                //検索結果画面でチェックされているレコード
                for(xYoubiCnt = 0; xYoubiCnt < 7; xYoubiCnt++){
                    if($("#idCopyFromNohinbi_" + xYoubiCnt).val() != -1 && $("#hidCopyToShime_" + xIdx + "_" + xYoubiCnt).val() == ""){
                        xErrTarget = xErrTarget + "\n" + $("#hidSelfCD_" + xIdx).val() + "：" + $("#hidSelfNm_" + xIdx).val()
                        xIdx++;
                        return;
                    }
                }
            }
            xIdx++;
        });
    
        if (xErrTarget != ""){
            alert("以下の対象先は締時間が設定されていないため\n複写登録できません。" + xErrTarget);
            return false;
        }
        
        xIdx = 0;
        xErrTarget = "";
        //ピッキング日の設定に矛盾が生じないかチェック
        $("#idDisplayMeisai input:checkbox").each(function(){
            if ($(this).attr("checked") == true){
                //検索結果画面でチェックされているレコード
                switch($("#hidPickingKbnCompare_" + xIdx).val()){
                    case "<%=P_CON_PICKING_SETTEI_NONE %>":
                        <%'複写先の同一階層にピッキング設定が無い場合→複写元にピッキング設定があればNG' %>
                        if($("#hidPickingKbn_CopyFrom").val() == "<%=P_CON_PICKING_SETTEI_EXIST %>"){
                            xErrTarget = xErrTarget + "\n" + $("#hidSelfCD_" + xIdx).val() + "：" + $("#hidSelfNm_" + xIdx).val()
                        }
                        break;
                    case "<%=P_CON_PICKING_SETTEI_EXIST %>":
                        <%'複写先の同一階層にピッキング設定が有る場合→複写元にピッキング設定がなければNG' %>
                        if($("#hidPickingKbn_CopyFrom").val() == "<%=P_CON_PICKING_SETTEI_NONE %>"){
                            xErrTarget = xErrTarget + "\n" + $("#hidSelfCD_" + xIdx).val() + "：" + $("#hidSelfNm_" + xIdx).val()
                        }
                        break;
                    default :
                        <%'複写先の同一階層に比較対象のデータが無い場合はチェックしない' %>
                        break;
                }
                
            }
            xIdx++;
        });
    
        if (xErrTarget != ""){
            if ($("#hidCopyTuikaHaisoKbn").val()=="<%=P_CON_TUJYO_HAISO %>"){
                <%'通常配送複写時' %>
                xErrMsg = "以下の対象先は\n即受け追加受注設定で";
            }else{
                <%'追加配送複写時' %>
                xErrMsg = "以下の対象先は\n通常受注設定で";
            }
            if($("#hidPickingKbn_CopyFrom").val() == "<%=P_CON_PICKING_SETTEI_NONE %>"){
                xErrMsg = xErrMsg + "ピッキング日が設定されているため\n複写登録できません。";
            } else {
                xErrMsg = xErrMsg + "ピッキング日が設定されていないため\n複写登録できません。";
            }
            alert(xErrMsg + xErrTarget);
            return false;
        }
    <%End If %>

    return true;
}

<%
'************************************************************************
'*	JS関数名    : asCopyConfirm
'*	機能概要    : 
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
%>
function asCopyConfirm(){
    var xIdx

	var xstrCopyToTenpoKbn	    = [];  //複写先店舗区分
	var xstrCopyToKigyoCD	    = [];  //複写先企業CD
	var xstrCopyToSEigyoshoCD	= [];  //複写先営業所CD
	var xstrCopyToTenpoCD	    = [];  //複写先店舗CD
	var xstrCopyToHaisoCD	    = [];  //複写先配送CD

    //複写対象の配列化
    $("#idDisplayMeisai input:checkbox").each(function(){
        if ($(this).attr("checked") == true){
            //ID名称を格納(INDEXをID名としているのでID名がそのままINDEXとなる)
            xIdx = $(this).attr("id")
            //各値を格納
            xstrCopyToTenpoKbn.push($("#hidKubun_" + xIdx).val());
            xstrCopyToKigyoCD.push($("#hidKigyoCD_" + xIdx).val());
            xstrCopyToSEigyoshoCD.push($("#hidSEigyoshoCD_" + xIdx).val());
            xstrCopyToTenpoCD.push($("#hidTenpoCD_" + xIdx).val());
            xstrCopyToHaisoCD.push($("#hidHaisoCD_" + xIdx).val());
        }
    });
    
    
    $("#divConfirm").html("");
	$("#divConfirm").hide();

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, strSysDateTime            : "<% = apstrSysDateTime %>"
		, intHaisoShimeKbn          : "<% = apintCopyFrom_FukushaKbn %>"
		, intCopyFromTenpoKbn       : "<% = apintCopyFrom_TenpoKbn %>"
		, lngCopyFromKigyoCD        : "<% = aplngCopyFrom_KigyoCD %>"
		, lngCopyFromSEigyoshoCD    : "<% = aplngCopyFrom_SEigyoshoCD %>"
		, intCopyFromTenpoCD        : "<% = apintCopyFrom_TenpoCD %>"
		, intCopyFromHaisoCD        : "<% = apintCopyFrom_HaisoCD %>"
	    , strCopyToTenpoKbn	        : xstrCopyToTenpoKbn.join("\n")
	    , strCopyToKigyoCD	        : xstrCopyToKigyoCD.join("\n")
	    , strCopyToSEigyoshoCD	    : xstrCopyToSEigyoshoCD.join("\n")
	    , strCopyToTenpoCD	        : xstrCopyToTenpoCD.join("\n")
	    , strCopyToHaisoCD	        : xstrCopyToHaisoCD.join("\n")
		, intCopyTuikaHaisoKbn      : $("#hidCopyTuikaHaisoKbn").val()
	}
	
	
	asDebugShowMap(xDataMap)
	$("#divConfirm").load
		(  "../tmf870/copy_Confirm_ajax.asp"
		  , xDataMap
		  , function(text, status) {asCopyConfrim_CallBack(text, status);}
		);
    
}
function asCopyConfrim_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
			afShowMessage("<%= MSG_ERR001%>");
            asErrorDisp();
			break;
		case 'check_OK':	// チェックOK
		    asSelectedTargetDisp();
			asStepImageChange(3);
			break;
		default:	// チェックNG
		    $("#divConfirm").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		asErrorDisp();
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divCopyTo").html(text);
		    $("#divCopyTo").show();
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asSelectedTargetDisp
'*	機能概要    : チェックされた複写対象を絞り込んで表示(ステップ３)
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asSelectedTargetDisp(){

    //前に選択されていたヘッダ以外の行を削除
    $("#idCopytoTbl tr").each(function(){
        if($(this).attr("id") != "trHeader"){
            $(this).remove();
        } 
    });

    //検索結果画面でチェックされているレコードのみ追加
    $("#idDisplayMeisai input:checkbox").each(function(){
        if ($(this).attr("checked") == true){
            //行を追加(複写先の検索結果の行をコピー)
            $(this).closest('tr').clone(true).appendTo($("#idCopytoTbl"));
            //追加した行の先頭セル(複写対象)を削除
            $("#idCopytoTbl tr").last().children('td:eq(0)').remove();
           
            if($(this).closest('tr').children('td:eq(0)').attr('rowspan') == 2){
                //ピッキング日が表示されている場合のみ次の行も追加
                $(this).closest('tr').next('tr').clone(true).appendTo($("#idCopytoTbl"));
            }
        }
    });
    
}

<%
'************************************************************************
'*	JS関数名    : afCopyUpdate
'*	機能概要    : 更新処理(複写設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afCopyUpdate(){

var xIdx

	var xstrCopyToTenpoKbn	    = [];  //複写先店舗区分
	var xstrCopyToKigyoCD	    = [];  //複写先企業CD
	var xstrCopyToSEigyoshoCD	= [];  //複写先営業所CD
	var xstrCopyToTenpoCD	    = [];  //複写先店舗CS
	var xstrCopyToHaisoCD	    = [];  //複写先配送CD

    //特殊休日設定
    $("#idDisplayMeisai input:checkbox").each(function(){
        if ($(this).attr("checked") == true){
            //ID名称を格納(INDEXをID名としているのでID名がそのままINDEXとなる)
            xIdx = $(this).attr("id")
            //各値を格納
            xstrCopyToTenpoKbn.push($("#hidKubun_" + xIdx).val());
            xstrCopyToKigyoCD.push($("#hidKigyoCD_" + xIdx).val());
            xstrCopyToSEigyoshoCD.push($("#hidSEigyoshoCD_" + xIdx).val());
            xstrCopyToTenpoCD.push($("#hidTenpoCD_" + xIdx).val());
            xstrCopyToHaisoCD.push($("#hidHaisoCD_" + xIdx).val());
        }
    });

	$("#divCopyTo").html("");
	$("#divCopyTo").hide();

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, strSysDateTime            : "<% = apstrSysDateTime %>"
		, intHaisoShimeKbn          : "<% = apintCopyFrom_FukushaKbn %>"
		, intCopyFromTenpoKbn       : "<% = apintCopyFrom_TenpoKbn %>"
		, lngCopyFromKigyoCD        : "<% = aplngCopyFrom_KigyoCD %>"
		, lngCopyFromSEigyoshoCD    : "<% = aplngCopyFrom_SEigyoshoCD %>"
		, intCopyFromTenpoCD        : "<% = apintCopyFrom_TenpoCD %>"
		, intCopyFromHaisoCD        : "<% = apintCopyFrom_HaisoCD %>"
	    , strCopyToTenpoKbn	        : xstrCopyToTenpoKbn.join("\n")
	    , strCopyToKigyoCD	        : xstrCopyToKigyoCD.join("\n")
	    , strCopyToSEigyoshoCD	    : xstrCopyToSEigyoshoCD.join("\n")
	    , strCopyToTenpoCD	        : xstrCopyToTenpoCD.join("\n")
	    , strCopyToHaisoCD	        : xstrCopyToHaisoCD.join("\n")
		, intCopyTuikaHaisoKbn      : $("#hidCopyTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#divCopyTo").load
		(  "../tmf870/copy_Update_ajax.asp"
		  , xDataMap
		  , function(text, status) {asCopyUpdate_CallBack(text, status);}
		);

}
function asCopyUpdate_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
			afShowMessage("<%= MSG_ERR001%>");
            asErrorDisp();
			break;
		default:	// 正常終了
		    //初期画面に遷移しメッセージを表示
            asErrorDisp();
			$("#hidCopyUpdResult").val("SUCCESS");
			frmReload.submit();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		asErrorDisp();
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divCopyTo").html(text);
		    $("#divCopyTo").show();
		<%End If%>
	}

	$("#divCopyTo").html("");
	$("#divCopyTo").hide();
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


// -->
</script>
<%
End Sub
%>
