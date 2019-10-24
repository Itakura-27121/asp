<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.1.19  チェックBOX非活性時は自動チェックONしない by 福岡
'*              : Rev 15.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(一括承認・一括確認ボタンに関して表示判断を設定) by 藤本
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaibunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChubunruiSelector", apblnConst_DebugMode)
	
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
	'食材情報検索レイヤーを利用
	Call csIncludeKigyoShokuzai_tmf420_SearchHeader_Param(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apMeisaiParameter;

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apMeisaiParameter = cfCreateParameterObj();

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
				if (asCheckInput() == false) {break;};
				
				// クッキー値保存
				asSetCookie();
				
				// 検索実行
				asMeisaiSearch($("#sel_MaxCount").val());
				break;
			case "imgCmdRecord":	// 『承認履歴』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// クッキー値保存
				asSetCookie();
				
				// 検索実行
				var xMaxCount = $("#sel_MaxCount" ).val();
				asRirekiSearch(xMaxCount);
				break;
		    case "imgCmdExecuteHistory":
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'実行履歴表示 '%>
                asOpenLayerExecuteHistory(0);
                break;
			case "imgCmdDownLoad":  //『ダウンロード』（コマンド）
			    // 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// クッキー値保存
				asSetCookie();
				
				// 検索実行
				var xMaxCount = $("#sel_MaxCount" ).val();
				asRirekiDownload(xMaxCount);
			    break;
			case "imgCmdApprove":
			case "imgCmdCheck":
			
			     // 『承認/確認』（コマンド）
 				// 一番上にScrollTopさせる
 				$(window).scrollTop(0);

	            //◆承認/確認処理時
	            //--総ページ内チェックボックス必須チェック
	            if ($("#hidShoriTaishoSelectedFlg").val() == "0"){
 				    var xCheckedFlg = false;
	                for (i = 0; i < $("#hidMeisai_DataCnt").val(); i++) {
	                    if ( $("#chkSentaku" + i).is(':checked')) {
                            xCheckedFlg = true;
	                    }
	                }
	                if( !xCheckedFlg ){
	                    alert('明細を選択してください');
	                    break;
	                }
	            }
 				
 				//確認メッセージ
 				if (!confirm(MSG_COMF003)) {break;};
                
                //一括承認ﾌﾗｸﾞを0(=False)にする
                $("#hidIkkatsuFlg").val(0);
 				
 				// 検索実行
 				var xMaxCount = $("#sel_MaxCount" ).val();
 				asExecuteShonin();
 				break;
			case "imgCmdAllApprove":
			case "imgCmdAllCheck":	// 『一括承認/一括確認』（コマンド）
 				// 一番上にScrollTopさせる
 				$(window).scrollTop(0);
 				
 				//確認メッセージ
 				var jMode
 				<%if apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then %>
 				    jMode = "承認"
 				<%Else %>
 				    jMode = "確認"
 				<%End If %>    
 				
                 <% If P_CON_MAX_COUNT_IKKATSU <> 0 Then %>
				    if ($("#hidMeisai_TotalCount" ).val() > <%=P_CON_MAX_COUNT_IKKATSU%>){
					    alert("一括"+jMode+"可能件数をオーバーしています。\n\nお手数ですが、\n対象件数を"+<%=P_CON_MAX_COUNT_IKKATSU%>+"件以内に絞ってから\n再度実行してください。")
					    break;
				    }
				<% End If %>

 				if (!confirm("一括して"+jMode+"します。よろしいですか？")) {break;};
                
                //一括承認ﾌﾗｸﾞを1(=True)にする
                $("#hidIkkatsuFlg").val(1);
 				
 				// 検索実行
 				var xMaxCount = $("#sel_MaxCount" ).val();
 				asExecuteShonin();
 				break;
		    case "imgCmdEndDaySettei":  // 『取扱終了設定』
		        location.href = "../../../food/tm_order/tmfk00/default.asp";
		        break;
		    case "imgCmdConfirm":  // 『設定状況確認』
		        location.href = "../../../food/tm_order/tmfk20/default.asp";
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	
	// ◆ガイダンスリンク
	$("#idGuidanceLink").click(asChangeGuidanceDisplay);
	// ガイダンス用のイベントをバインド
	$("#divKensaku input").click(asActionFormForGuidance);
	$("#divKensaku textarea").click(asActionFormForGuidance);
	$("#divKensaku select").click(asActionFormForGuidance);
	
	//◆企業食材コード・ラジオボタン変更時の処理
	$("input[name=rdoSyokuzaiCode]").live("change", function(){
	    asChangeSyokuzaiCDTextbox($("input[name=rdoSyokuzaiCode]:checked").val());
	})

    // ◆ステータス・ラジオボタン変更時の処理
	$("input[name=rdoStatus]").live("change", function() {
	    asChangeStatus($("input[name=rdoStatus]:checked").val());
	});	
	
	//************************明細変更時の処理*****************************************//
	
	//◆明細・表示件数セレクトボックス変更時の処理（ページ遷移）
	$("#selMeisai_MaxCount").live("change",function(){
 		asMeisai_Redisplay(this);
 	})
 	//◆明細・ページ数選択セレクトボックス変更時の処理（ページ遷移）
    $("#selMeisai_Page").live("change",function(){
 	    if ($("#selMeisai_Page").val()!=$("#hidMeisai_SelectedPage").val()){
 	        asMeisai_Redisplay(this);
 	    }
 	})
 	
 	//◆明細・全選択ボタン押下時の処理
 	$("#imgSelectAll").live("click", function(){
		asClickAll_Select_Cancel(1);
	})
	
	//◆明細・全選択解除ボタン押下時の処理
	$("#imgSelectAll_Cancel").live("click", function(){
	    asClickAll_Select_Cancel(0);
	})
 	
 	
 	//◆明細・企業食材CDテキストボックス変更時の処理
 	$(".MeisaiSyokuzaiCD").live("change", function(){
	    var J_CON_SELECT_IDX  = 20 //セレクトボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_SELECT_IDX);	//インデックスを切り出し
        
		cfValidateSQL(this);
        // チェックBOX活性時のみ
        if (!$("#chkSentaku"+index).attr("disabled")){
            $("#hidKigyoSyokuzaiCD"+index).val($(this).val());  //hiddenに値を格納
            $("#chkSentaku"+index).attr("checked",true);        //更新対象をチェックする
        }
	})
 	
 	//◆明細・大分類セレクトボックス変更時の処理
 	$(".MeisaiDaibunruiCD").live("change", function(){
	    var J_CON_SELECT_IDX  = 26 //セレクトボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_SELECT_IDX);	//インデックスを切り出し
        
        // チェックBOX活性時のみ
        if (!$("#chkSentaku"+index).attr("disabled")){
            $("#hidDaibunruiCD"+index).val($(this).val());      //hiddenに値を格納
            if ($(this).val()!=0){
                $("#chkSentaku"+index).attr("checked",true);    //更新対象をチェックする
            }
        }
	})
 	
 	//◆明細・中分類セレクトボックス変更時の処理
  	$(".MeisaiChubunruiCD").live("change", function(){
 	    var J_CON_SELECT_IDX  = 26 //セレクトボックスのidのインデックス部分
 		var index = $(this).attr("id").substring(J_CON_SELECT_IDX);	//インデックスを切り出し
         
        // チェックBOX活性時のみ
        if (!$("#chkSentaku"+index).attr("disabled")){
            $("#hidChubunruiCD"+index).val($(this).val());      //hiddenに値を格納
            if ($(this).val()!=0){
                $("#chkSentaku"+index).attr("checked",true);    //更新対象をチェックする
            }
        }
 	})
 	
 	//◆明細・商品情報IMGの処理
 	$(".MeisaiShohinInfo").live({
 	    //--マウスオーバー時
 	    mouseenter:function(){
 	        if ($(this).attr("disabled",false)){
 	            $(this).attr("src","images/imgShohin_on.gif");
 	        }
 	    },
 	    mouseleave:function(){
 	        if ($(this).attr("disabled",false)){
 	            $(this).attr("src","images/imgShohin.gif");
 	        }
 	    },
 	    //--クリック時
 	    click:function(){
 	        var J_CON_IMG_INDEX = 13
 	        var index = $(this).attr("id").substring(J_CON_IMG_INDEX);	//インデックスを切り出し
 	        asOpenWin_SyohinInfo(index);
 	        
 	    }
 	});
 	
 	//************************履歴明細変更時の処理*****************************************//
 	//◆履歴・表示件数セレクトボックス変更時の処理（ページ遷移）
	$("#selRireki_MaxCount").live("change",function(){
 	 	//ページ再表示ﾌﾗｸﾞを1(=True)にする	
 		$("#hidPageRedispFlg").val(1);
 		asReDisplay_Rireki(this);
 	})
 	//◆履歴・ページ数選択セレクトボックス変更時の処理（ページ遷移）
    $("#selRireki_Page").live("change",function(){
 	    asReDisplay_Rireki(this);
 	})
    
	// ◆初期化処理
    asInitialize(false);
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asShowButton_ApproveAndCheck
'*	機能概要    : コマンド[承認][一括承認][確認][一括確認]ボタン表示
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
%>
function asShowButton_ApproveAndCheck() {

    <%'セレクトボックス読み込み完了後処理をFunctionに収める '%>
    var xFuncAfterBoxLoad;
    xFuncAfterBoxLoad = function(){
        <%if apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then %>  
            $("img[name=imgCmdApprove]").css("display", "block");
            switch( $("input[name=rdoStatus]:checked").val() ){
            case "<% cwStr(P_CON_STATUS_ALL) %>":
            case "<% cwStr(P_CON_STATUS_UNAPPROVED_SHINKI_ONLY) %>":
            case "<% cwStr(P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY) %>":
            case "<% cwStr(P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN) %>":
	            $("img[name=imgCmdAllApprove]").css("display", "block");
	            break;
	        }
	        $("img[name=imgbtnSyoninPageData]").css("display", "block");
	    <%else %>
	        $("img[name=imgCmdCheck]").css("display", "block");
            switch( $("input[name=rdoStatus]:checked").val() ){
            case "<% cwStr(P_CON_STATUS_ALL) %>":
            case "<% cwStr(P_CON_STATUS_UNCHECKED) %>":
	            $("img[name=imgCmdAllCheck]").css("display", "block");
	            break;
	        }
	        $("img[name=imgbtnKakuninPageData]").css("display", "block");
	    <%end if %>
    };

    <%'コマンドボタンの表示制御(セレクトボックス読み込み完了後処理 '%>
    asWaitWhileLoadingSelectBox(xFuncAfterBoxLoad);
}

<%
'************************************************************************
'*	JS関数名    : asHideButton_ApproveAndCheck
'*	機能概要    : コマンド[承認][一括承認][確認][一括確認]ボタン非表示
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
%>
function asHideButton_ApproveAndCheck() {
    $("img[name=imgCmdApprove]").css("display", "none");
	$("img[name=imgCmdAllApprove]").css("display", "none");
	$("img[name=imgCmdCheck]").css("display", "none");
	$("img[name=imgCmdAllCheck]").css("display", "none");
}

<%
'************************************************************************
'*	JS関数名    : asWaitWhileLoadingSelectBox
'*	機能概要    : セレクトボックスの読み込みが完了まで待ち、終了後に引数で渡されたfunctionを実行する
'*	引数        : true : 読み込み完了   ,   false : 読み込み中(or失敗)
'*	備考        : 対象のセレクトボックスはクラスに「WaitTarget」が付与されているボックス限定とする
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
%>
function asWaitWhileLoadingSelectBox(xFuncAfterComplete){
    var xIsLoading
    
    <%' セレクトの活性非活性によって読み込み中のセレクトがあるかどうか判断 '%>
    xIsLoading = false;
    $(".WaitTarget").each(function(){
        if ($(this).attr("disabled")){
            xIsLoading = true;
        }
    });

    <%' 読み込み中のセレクトがあれば、ここで終了し100ﾐﾘ秒にこの関数をもう１度呼び出す '%>
    if(xIsLoading){
       setTimeout(function(){asWaitWhileLoadingSelectBox(xFuncAfterComplete)},100);
       return;
    }
    
    <%' 読み込み完了した場合は、完了後Functionを呼び出す '%>
    if( xFuncAfterComplete != undefined ){
        xFuncAfterComplete();
    }
}

<%
'************************************************************************
'*	JS関数名    : asInitialize
'*	機能概要    : 初期化処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(リセットボタン押下処理と初期処理の統合) by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg){
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmSearch.reset();
    }
    
    //◆クッキー値の取得
    var jVal
    //--表示件数
    jVal = csGetCookie("DefaultMaxCount")-0;
    $("#sel_MaxCount").val(jVal);
    
    //--ステータス
    jVal = csGetCookie("DefaultStatus")-0;
    $("#rdoStatus_" + jVal ).attr('checked',true);


    asChangeStatus($("input[name=rdoStatus]:checked").val());
    switch ($("input[name=rdoStatus]:checked").val()) {
        case "<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>":
        case "<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>":
            jVal = csGetCookie("DefaultUpdateToriEndDateOnly")-0;
            if(jVal == 1) {
                $("#chkUpdateToriEndDateOnly").attr("checked", true);
            } else {
                $("#chkUpdateToriEndDateOnly").attr("checked", false);
            }
            jVal = csGetCookie("DefaultUpdateToriEndDateExcept")-0;
            if(jVal == 1) {
                $("#chkUpdateToriEndDateExcept").attr("checked", true);
            } else {
                $("#chkUpdateToriEndDateExcept").attr("checked", false);
            }
            break;
    }
    
    //--食材コード指定区分
    jVal = csGetCookie("DefaultSearchKbn")-0;
    $("#rdoSyokuzaiCode_" + jVal ).attr('checked',true);
    //--企業食材コードテキストボックスの表示制御
	asChangeSyokuzaiCDTextbox($("*[name=rdoSyokuzaiCode]:checked").val());
    
    //--表示順
    jVal = csGetCookie("DefaultSort")-0;
    $("#rdoSort_" + jVal ).attr('checked',true);
    
    
    // ◆ガイダンスリンク
    asChangeGuidanceDisplay(-1);
    
    //◆セレクトボックスのセット
	$("#idShiiresakiSelector").val(0);
	
    // ◆曜日の取得
	afGetYoubi_From();
	afGetYoubi_To();

    if (!vResetFlg) {

        <%'セレクトボックス読み込み完了後処理をFunctionに収める '%>
        var xFuncAfterBoxLoad;
        xFuncAfterBoxLoad = function(){
            //--初期表示時
            $("img[name=imgCmdSearch]").css("display", "block");
            $("img[name=imgCmdRecord]").css("display", "block");
            $("img[name=imgCmdExecuteHistory]").css("display", "block");
            $("img[name=imgCmdDownLoad]").css("display", "block");
            $("#imgCmdKigyoShokuzaiSearch").show();
            <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK00 Then %>
                $("img[name=imgCmdEndDaySettei]").css("display", "block");
            <% End If %>

	        <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK20 Then %>
                $("img[name=imgCmdConfirm]").css("display", "block");
            <% End If %>
        
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        };

        <%'コマンドボタンの表示制御(セレクトボックス読み込み完了後処理 '%>
        asWaitWhileLoadingSelectBox(xFuncAfterBoxLoad)
    }
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
%>
function asCheckInput(){
	
	//◆仕入先セレクト・必須チェック
	if ($("select[name='selShiiresaki']").val()==null) {
	    alert('仕入先を選択してください');
	    $("#idShiiresakiSelector").focus();
	    return false;
	}
	
	//◆対象期間
	<%if apstrComType = CON_ASPIT Then %>
        //指定日(開始年)・数値チェック
        if (!cfValidateIsNumeric_ById("From_Year")) {
		    return false;
	    }
        //指定日(開始年)・範囲チェック
        if (!cfValidateYearRange_ById("From_Year")) {
		    return false;
	    }
	    
        //指定日(終了年)・数値チェック
        if (!cfValidateIsNumeric_ById("To_Year")) {
		    return false;
	    }
        //指定日(終了年)・範囲チェック
        if (!cfValidateYearRange_ById("To_Year")) {
		    return false;
	    }
	<%End If %>
	//--From・妥当性チェック
	if (!cfValidateIsDate_ById("From_Year", "From_Month", "From_Day")) {
	    return false;
	}
	
	//--To・妥当性チェック
	if (!cfValidateIsDate_ById("To_Year", "To_Month", "To_Day")) {
	    return false;
	}
	//--日付大小チェック
	if (!cfValidateDateCompare_ById("From_Year", "From_Month", "From_Day","To_Year", "To_Month", "To_Day")) {
	    return false;
	}
	
	//◆食材コードチェック
	switch($("input[name='rdoSyokuzaiCode']:checked").val() - 0) {
	case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
		//◆食材コードFrom/To：不正文字チェック・大小チェック
		cfValidateSQL_ById("txtSyokuzaiCode_From");
		cfConvertToHankaku_ById("txtSyokuzaiCode_From");
		if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_From", 13)) {
			return false;
		}
		if ($("input[name='rdoSyokuzaiCode']:checked").val() - 0 == <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>) {
			cfValidateSQL_ById("txtSyokuzaiCode_To");
			cfConvertToHankaku_ById("txtSyokuzaiCode_To");
			if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_To", 13)) {
				return false;
			}
			if ($("#txtSyokuzaiCode_From").val() != "" && $("#txtSyokuzaiCode_To").val() != "") {
				if ($("#txtSyokuzaiCode_From").val() > $("#txtSyokuzaiCode_To").val()) {
					alert("食材コードの範囲指定が誤っています");
					asFocus($("#txtSyokuzaiCode_From"));
					return false;
				}
			}
		}
		break;
	case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
		//食材コード：不正文字チェック・桁数チェック
		cfValidateSQL_ById("txtSyokuzaiCode");
		cfConvertToHankaku_ById("txtSyokuzaiCode");
        var xArray = $("#txtSyokuzaiCode").val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
		for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$("#hidSyokuzaiCodeMulti").val(xTempValue);
				if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeMulti", 13)) {
					asFocus($("#txtSyokuzaiCode"));
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		//件数チェック
		if (xArray.length > <% = P_CON_MAX_MENU_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_MENU_CODE_MULTIPLE %>件まで指定可能です");
			asFocus($("#txtSyokuzaiCode"));
			return false;
		}
        $("#txtSyokuzaiCode").val(xArray.join("\n"));
		break;
	}
	//食材名称：不正文字ﾁｪｯｸ
	cfValidateSQL_ById("txtSyokuzaiName");
	if (!cfValidateZenkakuLength_ById("txtSyokuzaiName", 50)) {
		return false;
	}
	
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
function asChangeKensakuDisplay() {
	//alert('【tmf420】検索条件の表示を切り替えます');
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    :クッキー値の保存 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'************************************************************************
%>
function asSetCookie(){
    csSetCookie("DefaultMaxCount", $("#sel_MaxCount").val());                                   //表示件数
    csSetCookie("DefaultStatus",  $("input[name=rdoStatus]:checked").val());                    //ステータス
    csSetCookie("DefaultSearchKbn",  $("input[name='rdoSyokuzaiCode']:checked").val());         //食材コード検索区分
    csSetCookie("DefaultSort",  $("input[name=rdoSort]:checked").val());                        //表示順
    switch($("input[name=rdoStatus]:checked").val()){
        case "<%=P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY%>":
        case "<%=P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN%>":
            csSetCookie("DefaultUpdateToriEndDateOnly", cfNullToDefault($("input[name=chkUpdateToriEndDateOnly]:checked").val(),0));        
            csSetCookie("DefaultUpdateToriEndDateExcept", cfNullToDefault($("input[name=chkUpdateToriEndDateExcept]:checked").val(),0));      
            break;
    }
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
		//ガイダンス部非表示化
		asChangeGuidanceDisplay(-1);
		$("#idGuidanceLink").css("visibility","hidden");
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
		//ガイダンス部表示化
		$("#idGuidanceLink").css("visibility","visible");
	}
}



<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jMaxCount  表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(asMeisaiSearchを機能ごとに分離) by 藤本
'************************************************************************
%>
function asMeisaiSearch(jMaxCount) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	//◆コマンドボタンの表示制御
 	asHideButton_ApproveAndCheck();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xDataMap = afGetSearchDataMap(jMaxCount,"<% cwStr(P_CON_SHORIKBN_KENSAKU) %>");
	asDebugShowMap(xDataMap)
	
	//検索処理
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmf420/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function afGetErrorMessage(responseText) {
    switch (responseText) {
    case 'err':
        return "<%= MSG_ERR057%>";
    case 'timeout':
        return "<%= MSG_ERR001%>";
    case 'data_none':
        return "<%= MSG_INF007%>";
    case 'deleted':
        return "<%= MSG_ERR002%>";
    default:
        return "<%= MSG_ERR057%>";
    }
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) { // 正常系処理
    //◆タイトルの変更
    <%if apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
        apstrTitle = "食材承認一覧"
        ElseIf  apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN Then
        apstrTitle = "食材承認一覧（確認）"
        End If
    %>
    $("#div_TitleName").html('<%Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %>');
    switch (responseText) {
    case 'err':       // エラー
    case 'timeout':   // エラー（リトライ可能）
    case 'data_none': // 検索データ無し
        afShowMessage(afGetErrorMessage(responseText));
        break;
    default:    // 正常終了
        // 明細Divを表示化
        $("#divMeisai").show();
        //◆コマンドボタンの表示制御
        asShowButton_ApproveAndCheck();

        apMeisaiParameter.initialize();

        apMeisaiParameter.addFormDefById("hidDefault_ShoriMode");
        apMeisaiParameter.addFormDefById("hidSearchTime");
        apMeisaiParameter.addFormDefById("hidMeisai_SelectedPage");
        apMeisaiParameter.addFormDefById("selMeisai_MaxCount");
        apMeisaiParameter.addFormDefById("hidMeisai_DataCnt");
        apMeisaiParameter.addFormDefById("hidIkkatsuFlg");
            
        apMeisaiParameter.addFormDefById("strStatusName");
        apMeisaiParameter.addFormDefById("strShiiresakiName");

        apMeisaiParameter.addFormDefById("strTaisyoKikanFrom");
        apMeisaiParameter.addFormDefById("strTaisyoKikanTo");
        apMeisaiParameter.addFormDefById("intShokuzaiCDSearchKbn");
        apMeisaiParameter.addFormDefById("strSyokuzaiCDFrom");
        apMeisaiParameter.addFormDefById("strSyokuzaiCDTo");
        apMeisaiParameter.addFormDefById("strSyokuzaiCDMulti");
        apMeisaiParameter.addFormDefById("strSyokuzaiNM");
        apMeisaiParameter.addFormDefById("strDainbunruiNM");
        apMeisaiParameter.addFormDefById("strChunbunruiNM");
        apMeisaiParameter.addFormDefById("intSort");
        apMeisaiParameter.addFormDefById("strSourceId");

        var xlngRecordCnt = $("#hidMeisai_DataCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("chkSentaku" + xIdx);
            apMeisaiParameter.addFormDefById("hidStatus" + xIdx);
            apMeisaiParameter.addFormDefById("hidGyosyaCD" + xIdx);

            apMeisaiParameter.addFormDefById("hidGyosyaCD" + xIdx);
            apMeisaiParameter.addFormDefById("hidGyosyaSyokuzaiCD" + xIdx);
            apMeisaiParameter.addFormDefById("hidKigyoSyokuzaiCD" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiID" + xIdx);
            <%' 企業食材テキストが存在すればパラメ―タに追加 '%>
            if( $("#txtSyokuzaiCD_Meisai" + xIdx).val() != null ){
                apMeisaiParameter.addFormDefById("txtSyokuzaiCD_Meisai" + xIdx);
            }
            <%' 大分類セレクトが存在すればパラメ―タに追加 '%>
            if( $("#hidDaibunruiSelectFlg" + xIdx).val() == "1" ){
                apMeisaiParameter.addFormDefById("idDaibunruiSelector_Meisai" + xIdx);
            }
            <%' 中分類セレクトが存在すればパラメ―タに追加 '%>
            if( $("#hidChubunruiSelectFlg" + xIdx).val() == "1" ){
                apMeisaiParameter.addFormDefById("idChubunruiSelector_Meisai" + xIdx);
            }
            apMeisaiParameter.addFormDefById("hidChubunruiSelectFlg" + xIdx);
            apMeisaiParameter.addFormDefById("hidTankaSecondExistFlg" + xIdx);
            apMeisaiParameter.addFormDefById("hidTankaThirdExistFlg" + xIdx);
		    //--自動付番用
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_InitialKbn_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_InitialVal_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_KetaKbn_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_Keta_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_Range_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_Start_" + xIdx);
            apMeisaiParameter.addFormDefById("hidSyokuzaiCD_End_" + xIdx);

            <%' 大分類/中分類セレクト両方存在する場合は連動を行う '%>
            if( $("#hidDaibunruiSelectFlg" + xIdx).val() == "1" && $("#hidChubunruiSelectFlg" + xIdx).val() == "1" ){
                $("#idDaibunruiSelector_Meisai" + xIdx).change();
            }
        }
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    // ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    // エラー内容をHTML表示
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    // 検索条件入力部非表示化
    asSetKensakuDisplay(0);
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asMeisai_Redisplay
'*	機能概要    : 検索結果ページ遷移処理(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*	備考        : データの更新はしない
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(関数ごと移動) by 藤本
'************************************************************************
%>
function asMeisai_Redisplay(vObj) {
    // 明細Divを非表示化
	$("#divMeisai").hide();
	$("#divMeisai_DataCheckResult").html("");
	$("#divMeisai_DataCheckResult").hide();
	
	//承認（確認）ボタン非表示化
	$("img[name=imgCmdApprove]").css("display", "none");
 	$("img[name=imgCmdAllApprove]").css("display", "none");
 	$("img[name=imgCmdCheck]").css("display", "none");
 	$("img[name=imgCmdAllCheck]").css("display", "none");

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgMeisai_PagePrev2":      <%'先頭ページに戻る'%>
            $("#hidMeisai_SelectedPage").val(1);
            break;
        case "imgMeisai_PagePrev":       <%'前ページに戻る'%>
            $("#hidMeisai_SelectedPage").val($("#selMeisai_Page").val() - 1);
            break;
        case "selMeisai_Page":           <%'指定ページへ移動'%>
            $("#hidMeisai_SelectedPage").val($("#selMeisai_Page").val());
            break;
        case "imgMeisai_PageNext":       <%'次ページに進む'%>
            $("#hidMeisai_SelectedPage").val($("#selMeisai_Page").val() - 0 + 1);
            break;
        case "imgMeisai_PageNext2":      <%'最終ページに進む'%>
            $("#hidMeisai_SelectedPage").val($("#hidMeisai_PageMax").val());
            break;
        case "selMeisai_MaxCount":       <%'表示件数変更'%>
            $("#hidMeisai_SelectedPage").val(1);
            break;
        }
    }
 	
 	// ajaxWait画像を表示
	//alert('【tmf420】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません

    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intShoriMode"] = $("#hidDefault_ShoriMode").val()
    xDataMap["intMaxCount"] = xDataMap["selMeisai_MaxCount"];
    xDataMap["selMeisai_Page"] = xDataMap["hidMeisai_SelectedPage"];
	
	asDebugShowMap(xDataMap,"明細ページ遷移")
    csAspitLoad({
         selector   : "#divMeisai_Meisai"
        ,name       : "asMeisai_Redisplay"
        ,url        : "../tmf420/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%
'************************************************************************
'*	JS関数名    : asRirekiSearch
'*	機能概要    : 履歴検索実行(ajax)
'*	引数        : jMaxCount  表示件数
'*	備考        : 無し
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
%>
function asRirekiSearch(jMaxCount) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	//◆コマンドボタンの表示制御
 	asHideButton_ApproveAndCheck();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()

	var xDataMap = afGetSearchDataMap(jMaxCount,"<% cwStr(P_CON_SHORIKBN_RIREKI) %>");
	asDebugShowMap(xDataMap)
	
	//履歴検索
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asRirekiSearch"
        ,url        : "../tmf420/rireki_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            //◆タイトルの変更
            <%apstrTitle = "食材承認履歴" %>
            $("#div_TitleName").html('<%Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %>');
            switch (responseText) {
            case 'err':       // エラー
            case 'timeout':   // エラー（リトライ可能）
            case 'data_none': // 検索データ無し
            case 'deleted':   // 対象データなしエラー
                afShowMessage(afGetErrorMessage(responseText));
                break;
            default:    // 正常終了
                // 明細Divを表示化
                $("#divMeisai").show();
                break;
            }
        }
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%
'************************************************************************
'*	JS関数名    : asRirekiDownload
'*	機能概要    : 履歴ダウンロード実行(ajax)
'*	引数        : jMaxCount  表示件数
'*	備考        : 無し
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
%>
function asRirekiDownload(jMaxCount) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	//◆コマンドボタンの表示制御
 	asHideButton_ApproveAndCheck();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	var xDataMap = afGetSearchDataMap(jMaxCount,"<% cwStr(P_CON_SHORIKBN_DOWNLOAD) %>");
	asDebugShowMap(xDataMap)
	
	//ダウンロード処理
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asRirekiDownload"
        ,url        : "../tmf420/rireki_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
            case 'err':       // エラー
            case 'timeout':   // エラー（リトライ可能）
            case 'data_none': // 検索データ無し
            case 'deleted':   // 対象データなしエラー
                afShowMessage(afGetErrorMessage(responseText));
                break;
            default:    // 正常終了
                //submit処理
                frmDownload.submit();
                    
                // 明細Divを表示化
                $("#divMeisai").show();
                break;
            }
        }
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%
'************************************************************************
'*	JS関数名    : afGetSearchDataMap
'*	機能概要    : 検索実行・履歴表示・履歴ダウンロードにおけるxDataMapを生成し返却
'*	引数        : jShoriKbn : 処理区分(P_CON_SHORIKBN_KENSAKU  :検索実行
'*	            :                      P_CON_SHORIKBN_RIREKI   :履歴実行
'*	            :                      P_CON_SHORIKBN_DOWNLOAD :ダウンロード)
'*	備考        : 無し
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
%>
function afGetSearchDataMap(jMaxCount,jShoriKbn){

    var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, intShoriMode				: $("#hidDefault_ShoriMode").val()
		, intShoriKbn				: jShoriKbn
		, intMaxCount               : jMaxCount
		, intStatus                 : $("input[name=rdoStatus]:checked").val()
		, strShiiresaki             : $("#idShiiresakiSelector").val().join(",")
		, strTaisyoKikanFrom        : $("#From_Year" ).val() + "/" + $("#From_Month" ).val() + "/" + $("#From_Day" ).val()
		, strTaisyoKikanTo          : $("#To_Year" ).val() + "/" + $("#To_Month" ).val() + "/" + $("#To_Day" ).val()
		, intShokuzaiCDSearchKbn    : $("input[name=rdoSyokuzaiCode]:checked").val()
		, strSyokuzaiCDFrom         : $("#txtSyokuzaiCode_From").val()
		, strSyokuzaiCDTo           : $("#txtSyokuzaiCode_To").val()
		, strSyokuzaiCDMulti        : $("#txtSyokuzaiCode").val()
		, strSyokuzaiNM     		: afAjaxSearch_EscapeSJIS($("#txtSyokuzaiName").val())
		, intDaibunrui              : $("#idDaibunruiSelector").val()
		, strDainbunruiNM           : afAjaxSearch_EscapeSJIS($("#idDaibunruiSelector option:selected" ).text())
		, lngChubunrui              : $("#idChubunruiSelector").val()
		, strChunbunruiNM           : afAjaxSearch_EscapeSJIS($("#idChubunruiSelector option:selected" ).text())
		, intSort                   : $("input[name=rdoSort]:checked").val()
		, strKitenDay               : $("#idSelect_Common_KitenDay").val()
        , intUpdateToriEndDateOnly  : $("input[name=chkUpdateToriEndDateOnly]:checked").val()
        , intUpdateToriEndDateExcept: $("input[name=chkUpdateToriEndDateExcept]:checked").val()
	}

    return xDataMap;
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*	備考        : _From：対象期間From用
'*	            : _To  ：対象期間To用
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
function afGetYoubi_From(){
		cfSetWeekdayName_ById("From_Year","From_Month","From_Day","From_Youbi");
}
function afGetYoubi_To(){
		cfSetWeekdayName_ById("To_Year","To_Month","To_Day","To_Youbi");
}

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCDTextbox
'*	機能概要    : 食材コード指定テキストボックスの切り替え
'*	引数        : 0:値指定 1:複数指定 2:前方一致 3:範囲指定
'*	備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
%>
function asChangeSyokuzaiCDTextbox(vFlg) {
    switch (vFlg) {
    
    //【値指定】【前方一致】
    case "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE %>":
    case "<%=P_CON_SEARCH_KUBUN_CODE_FORWARD %>":

        $("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
	
		
		$("#txtSyokuzaiCode_From").show();
		$("#idSyokuzaiCodeTextArea").hide();
	
		break;
	
	//【範囲指定】	
	case "<%= P_CON_SEARCH_KUBUN_CODE_RANGE %>": 

		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");

		$("#txtSyokuzaiCode_From").show();
		$("#idSyokuzaiCodeTextArea").hide();
	
		break;
		
	//【複数指定】
	case "<%= P_CON_SEARCH_KUBUN_CODE_MULTI %>": 

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");

		$("#txtSyokuzaiCode_From").hide();
		$("#idSyokuzaiCodeTextArea").show();
	
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asClickAll_Select_Cancel
'*	機能概要    :  全選択・解除押下時処理
'*	引数        : 0:全選択解除  1:全選択
'*	備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
function asClickAll_Select_Cancel(jFlg){
    if (jFlg == 0) {
    //全選択解除時
        $(".MeisaiCheckBox").each(function(){
            if (!$(this).attr("disabled")){
                $(this).attr("checked",false);
            }
        })
    } else {
    //全選択時
        $(".MeisaiCheckBox").each(function(){
            if (!$(this).attr("disabled")){
                $(this).attr("checked",true);
            }
        })
    }
}

<%
'************************************************************************
'*	JS関数名    : asOpenWin_SyokuzaiSyonin
'*	機能概要    : 食材承認画面ウインドウを開く
'*	引数        : jindex
'*	備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
//食材承認画面ｳｲﾝﾄﾞｳを開く
var apWindowTMF430;
function asOpenWin_SyokuzaiSyonin(jindex){
    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
		apWindowTMF430.close();
	}
	var jShoriMode;
	<%if apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then %>
	    jShoriMode = 1;
	<%Else %>
	    jShoriMode = 2;
	<%End If %>
	apWindowTMF430
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTMF430"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	//ページ遷移用フォームに値をセット
	frmOpenTMF430.hidKigyoShokuzaiCd.value  = $("#hidKigyoSyokuzaiCD" + jindex ).val();
	frmOpenTMF430.hidShiiresakiCd.value     = $("#hidGyosyaCD" + jindex ).val();
	frmOpenTMF430.hidGyoshaShokuzaiCd.value = $("#hidGyosyaSyokuzaiCD" + jindex ).val();
	frmOpenTMF430.hidShokuzaiId.value       = $("#hidSyokuzaiID" + jindex ).val();
	frmOpenTMF430.hidTankaFlg.value         = $("#hidTankaFlg" + jindex ).val();
	frmOpenTMF430.hidShoriMode.value        = jShoriMode;
	
	frmOpenTMF430.submit();

}

<%
'************************************************************************
'*	JS関数名    : asOpenWin_SyohinInfo
'*	機能概要    : 食の安心商品情報ウインドウを開く
'*	引数        : jindex    クリックされた商品情報ボタンのインデックス
'*	備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
//詳細画面ｳｲﾝﾄﾞｳを開く
var xShohinInfoWindow;
function asOpenWin_SyohinInfo(jindex){
    
    if (xShohinInfoWindow != null && !xShohinInfoWindow.closed) {
		xShohinInfoWindow.close();
	}
	
	xShohinInfoWindow
	= window.open("../../../food/common_t/vbs_null.asp"
				, "WindowShohinInfo"
				, "width=1010,height=650,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	
	//ページ遷移用フォームに値をセット
    //FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
    var xGyosyaCd
    if ($("#hidFDBFLG" + jindex ).val()=='1'){
	    xGyosyaCd = 0;
    }else{
	    xGyosyaCd = $("#hidFDBGyosyaCD" + jindex ).val();
    }
	
	
	frmOpenShohinInfo.GyosyaCd.value            = xGyosyaCd;
	frmOpenShohinInfo.MakerCd.value             = $("#hidFDBMakerCD" + jindex ).val();
	frmOpenShohinInfo.MakerPrvCd.value          = $("#hidFDBMakerPrivateCD" + jindex ).val();
	frmOpenShohinInfo.CmGoodsCd.value           = $("#hidFDBCommonItemCD" + jindex ).val();
	frmOpenShohinInfo.hidITFCode.value          = $("#hidFDBITFCD" + jindex ).val();
	frmOpenShohinInfo.OwnRegistFlg.value        = $("#hidFDBOwnRegistFlg" + jindex ).val();
	frmOpenShohinInfo.hidflgSecretHin.value     = $("#hidSecretQualityFlg" + jindex ).val();
	frmOpenShohinInfo.hidflgSecretKak.value     = $("#xSecretValueFlg" + jindex ).val();
	
	frmOpenShohinInfo.submit();			
	


}

<%'
'************************************************************************
'*  JS関数名    : asExecuteShonin
'*  機能概要    : 承認ボタン押下時処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
function asExecuteShonin() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
	<%' 承認（確認）ボタン非表示化 '%>
 	asHideButton_ApproveAndCheck();
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intMaxCount"] = xDataMap["selMeisai_MaxCount"];
    xDataMap["selMeisai_Page"] = xDataMap["hidMeisai_SelectedPage"];

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asExecuteShonin"
        ,url        : "../tmf420/kensakuAjax_Execute.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if(json.strMessage == ""){
                <%' 実行履歴レイヤー表示処理へ移行 '%>
                asOpenLayerExecuteHistory(json.strShoriId);
            }else{
                <%' エラー '%>
                afShowMessage(json.strMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            afShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenLayerExecuteHistory
'*  機能概要    : 実行履歴レイヤー表示
'*  引数        : vReloadJudgeShoriId : 履歴レイヤーリロードの判断になる処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
function asOpenLayerExecuteHistory(vReloadJudgeShoriId) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMain_ExecuteHistrory").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, intShoriMode				: $("#hidDefault_ShoriMode").val()
        , strShoriId                : vReloadJudgeShoriId
        , KensakuMeisaiReloadFlg    : $("#hidExecuteHistoryLayer_KensakuMeisaiReloadFlg").val()
	}
    asDebugShowMap(xDataMap, "asOpenLayerExecuteHistory")
    <%' 明細Divをクリア '%>
    $("#divMain_ExecuteHistrory").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_ExecuteHistrory"
        ,name       : "asOpenLayerExecuteHistory"
        ,url        : "../tmf420/kensakuAjax_historyLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asOpenLayerExecuteHistory_success
        ,error      : asOpenLayerExecuteHistory_error
        ,complete   : asOpenLayerExecuteHistory_complete
    });
}
function asOpenLayerExecuteHistory_success(responseText, textStatus, jqXHR) {
    <%'明細Div・コマンドボタンを表示 '%>
    $("#divMain_ExecuteHistrory").show();
    afShowLayer("divExecuteHistoryLayer");
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%' リロード対象の処理IDが設定されていれば、5秒後にリロード '%>
            if( $("#hidExecuteHistoryLayer_ReloadShoriId").val() != "0" ){
                setTimeout(function(){
                    if ($("#divExecuteHistoryLayer").css("display") == "block") {
                        asOpenLayerExecuteHistory($("#hidExecuteHistoryLayer_ReloadShoriId").val());
                    }
                }, 5000);
            }
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_ExecuteHistory("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_ExecuteHistory("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_ExecuteHistory("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
function asOpenLayerExecuteHistory_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    afShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOpenLayerExecuteHistory_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : cfPreClosePopup
'*  機能概要    : レイヤーを閉じる共通関数の上書き用関数を使用し、明細再検索処理を行う
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
function cfPreClosePopup(){
    //承認・確認実行履歴レイヤーを閉じる際
    if( $("#divExecuteHistoryLayer").css("display") != "none" ){
        //明細の再検索フラグが立っている場合
        if( $("#hidExecuteHistoryLayer_KensakuMeisaiReloadFlg").val() == "1" ){
            //明細の再度検索を実行し、フラグを落とす
            asMeisaiSearch($("#selMeisai_MaxCount").val());
            $("#hidExecuteHistoryLayer_KensakuMeisaiReloadFlg").val("0");
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : asReDisplay_Rireki
'*	機能概要    : 履歴検索結果のページ遷移処理(ajax)
'*	引数        : vObj  : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
%>
function asReDisplay_Rireki(vObj) {
	// 明細Divを非表示化
	$("#divMeisai").hide();
		
	// ajaxWait画像を表示
	//alert('【tmf420】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	
    //ページ再表示ﾌﾗｸﾞを1(=True)にする
    $("#hidPageRedispFlg").val(1);
    
    var xintPageHoukou;
    var xlngRcdNumber = $("#hidMeisai_RcdNumber").val();
    var xintMaxCount  = $("#hidMeisai_MaxCount").val();
    switch (vObj.id) {
    case "imgMeisai_PagePrev2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * (-1);
	    break;
    case "imgMeisai_PagePrev":
	    xintPageHoukou = -1;
	    break;
    case "selMeisai_Page":
    case "selRireki_Page":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * (vObj.value - 2);
	    break;
    case "imgMeisai_PageNext":
	    xintPageHoukou = 1;
	    break;
    case "imgMeisai_PageNext2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * ($("#hidMeisai_PageMax").val() - 2);
	    break;
    case "selRireki_MaxCount":
        xintPageHoukou = 0;
        xlngRcdNumber = 0;
        xintMaxCount = $("#selRireki_MaxCount").val();
        break;
    }
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		//▼検索条件
		  strLogName                : "<% = apstrLogName %>"
		, intShoriMode				: $("#hidDefault_ShoriMode").val()
		, intPageRedispFlg          : $("#hidPageRedispFlg").val()
		, intDirection              : xintPageHoukou
		, lngRcdNumber              : xlngRcdNumber
		, intMaxCount               : xintMaxCount
		, strWkCreateTime           : $("#hidWkCreateTime").val()
		, intShoriKbn				: "<% = P_CON_SHORIKBN_RIREKI %>"
	}
	
	
	asDebugShowMap(xDataMap,"履歴ページ遷移")
    csAspitLoad({
         selector   : "#divMeisai_Meisai"
        ,name       : "asReDisplay_Rireki"
        ,url        : "../tmf420/rireki_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
            case 'err':       // エラー
            case 'timeout':   // エラー（リトライ可能）
            case 'data_none': // 検索データ無し
            case 'deleted':   // 対象データなしエラー
                afShowMessage(afGetErrorMessage(responseText));
                break;
            default:    // 正常終了
                // 明細Divを表示化
                $("#divMeisai").show();
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // 通信エラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // 検索条件入力部非表示化
            asSetKensakuDisplay(0);
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*	JS関数名    : asChangeStatus
'*	機能概要    : ステータス・ラジオボタン変更時処理
'*	引数        : vValue : 0 ()
'*	備考        : 無し
'*  更新履歴    : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'************************************************************************
%>
function asChangeStatus(vValue) {
    switch (vValue) {
        case "<% = P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY %>":
        case "<% = P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN %>":
            $(".clsUpdateToriEndDateCheck").show();
            break;
        default :
            $(".clsUpdateToriEndDateCheck").hide();
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asDownloadFile_ExecuteHistoryLayer
'*  機能概要    : ダウンロード実行履歴レイヤでのダウンロード処理
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.12.16 新規作成 by 藤本
'************************************************************************
%>
function asDownloadFile_ExecuteHistoryLayer(vstrShoriId) {
    frmDownload_ExecuteHistoryLayer.strShoriId.value = vstrShoriId;
    frmDownload_ExecuteHistoryLayer.submit();
}
// -->
</script>
<%
End Sub
%>
