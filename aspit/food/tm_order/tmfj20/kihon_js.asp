<!-- kihon_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Kihon()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kihon() 
'*  機能概要    : 発注基本設定画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.01.15 発注支援 新受発注対応 by 藤本
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
		
	'共通使用DIV
	Call csCommonDivHtml()
	
%>

<script type="text/javascript">
<!--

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
			case "imgCmdSearch":	// 『発注基本設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KIHON%>" );
				frmReload.submit();
				break;
			case "imgCmdHatyu":	// 『発注入力項目制御設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_HATYU%>" );
				frmReload.submit();
				break;
			case "imgCmdSyukan":	// 『週間発注入力項目制御設定』（コマンド）
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_SYUKAN%>" );
				frmReload.submit();
				break;
			case "imgCmdUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				<% If Trim(Session("ComType")) = CON_ASPIT Then %>
					// 入力検索条件をチェック
					if (afCheckInput() == false) {break;};
				<% End If %>

				//確認メッセージ
    			if (!confirm(MSG_COMF003)){break;}

				//自動連携設定確認(管理者のみ)
				<% If Trim(Session("ComType")) = CON_ASPIT Then %>
					if($("#hidDefaultHacchuULJidoRenkeiFlag").val() == "<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE%>" && $("input[name=intHacchuULJidouRenkeiFlag]:checked").val() == "<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC%>"){
						if (!confirm("<%= P_CON_MSG_CONFIRM_JIDOU_RENKEI_FLAG%>")){
							$("#intHacchuULJidouRenkeiFlag_<%= P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE%>").prop("checked",true);
							break;
						}
					}
				<%End If%>

				// 検索実行
				asMeisaiUpdate();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	<%if (apstrHatyuKihonFlug) Then%>
	$("img[name=imgCmdHatyu]").css("display", "block");
	$("img[name=imgCmdSyukan]").css("display", "block");
	<%End If%>
	$("img[name=imgCmdUpdate]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();

<% If Trim(Session("ComType")) = CON_ASPIT Then %>
	afGetYoubi_R();
<% end if %>

	asrdoHacchuShienKbnChange();
	

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
%>
function asMeisaiUpdate() {
	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//自動連携設定・更新結果ﾒｰﾙ送信項目の値取得
	var xintHacchuULJidouRenkeiFlag
	var xintSoftMeritFlg

	var xintHacchuULMailSendSetting

	<%If apstrComType = CON_ASPIT Then%>
		xintHacchuULJidouRenkeiFlag = $("input[name=intHacchuULJidouRenkeiFlag]:checked").val()
	    xintHacchuULMailSendSetting = $("input[name=intHacchuULMailSendSetting]:checked").val()
	    xintSoftMeritFlg = $("input[name=rdoSoftMeritFlg]:checked").val()
    <%Else%>
		xintHacchuULJidouRenkeiFlag = $("#intHacchuULJidouRenkeiFlag").val()
		if(xintHacchuULJidouRenkeiFlag == "<% =P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC%>"){
			xintHacchuULMailSendSetting = $("input[name=intHacchuULMailSendSetting]:checked").val()
		}else{
			xintHacchuULMailSendSetting = $("#intHacchuULMailSendSetting").val()
		}
		xintSoftMeritFlg = $("#rdoSoftMeritFlg").val()
	<%End If%>

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		 	 strLogName      					: "<% = apstrLogName %>"
		  , intSyokuzaiTyubunrui  				: $("input[name=rdoSyokuzaiTyubunrui]:checked").val()
		  , intHatyuBunruiHyoji_Sentekunashi   	: $("#chkHatyuBunruiHyoji_Sentekunashi:checked").val()
		  , intHatyuBunruiHyoji_Mitouroku   	: $("#chkHatyuBunruiHyoji_Mitouroku:checked").val()
		  , intHatyuBunruiHyoji_Zensyokuzai  	: $("#chkHatyuBunruiHyoji_Zensyokuzai:checked").val()
		  , intOrderBook      					: $("input[name=rdoOrderBook]:checked").val()
		  , intGoukeiKingaku_Gousan     		: $("#chkGoukeiKingaku_Gousan:checked").val()
		  , intGoukeiKingaku_Shimezumi    		: $("#chkGoukeiKingaku_Shimezumi:checked").val()
		  , intGoukeiKingaku_Mishime    		: $("#chkGoukeiKingaku_Mishime:checked").val()
		  , intShiiresakiHatyuBunrui			: $("input[name=rdoShiiresakiHatyuBunrui]:checked").val()
		  , intBumonHatyuBunrui					: $("input[name=rdoBumonHatyuBunrui]:checked").val()
		  , intHatyuNyuryokuSeigen      		: $("input[name=rdoHatyuNyuryokuSeigen]:checked").val()
		  , intHatyuNyuryokuDateShime   		: $("input[name=rdoHatyuNyuryokuDateShime]:checked").val()
		  , intKamokuShitei      				: $("input[name=rdoKamokuShitei]:checked").val()
		  , intHukusuBumonHatyu      			: $("input[name=rdoHukusuBumonHatyu]:checked").val()
		  , intTenpoSeteiKyoka     				: $("input[name=rdoTenpoSeteiKyoka]:checked").val()
		  , intHatyuKirikae     				: $("#sel_Hatyu_Kirikae option:selected").val()
		  , intHatyuKiten     					: $("#sel_Hatyu_Kiten option:selected").val()
		  , intMeisaiJidoHyoji      			: $("#chkMeisaiJidoHyoji:checked").val()
		  , intZensyuJiseki      				: $("#chkZensyuJiseki:checked").val()
		  , intKensaku_HatyuBunrui      		: $("#chkKensaku_HatyuBunrui:checked").val()
		  , intKensaku_Shiiresaki      			: $("#chkKensaku_Shiiresaki:checked").val()
		  , intKensaku_HaisouPattern     		: $("#chkKensaku_HaisouPattern:checked").val()
		  , intKensaku_SyokuzaiDaiBunrui      	: $("#chkKensaku_SyokuzaiDaiBunrui:checked").val()
		  , intKensaku_SyokuzaiTyuBunrui     	: $("#chkKensaku_SyokuzaiTyuBunrui:checked").val()
		  , intKensaku_SyokuzaiCd      			: $("#chkKensaku_SyokuzaiCd:checked").val()
		  , intKensaku_SyokuzaiName     		: $("#chkKensaku_SyokuzaiName:checked").val()
		  , intUL_JidouRenkeiFlag      			: xintHacchuULJidouRenkeiFlag
		  , strUL_JidoRenkeiFolder     			: $("#hidstrHacchuULJidoRenkeiFolder").val()
		  , intUL_MailSendSetting      			: xintHacchuULMailSendSetting
		  , intUL_ResultFileCreateRecord		: $("input[name=intHacchuULResultFileCreateRecord]:checked").val()
		  , strStartDate     					: $("#idstrStartDate").val()
		  , strStartDateyyyy     				: $("#idRecordYear").val()
		  , strStartDatemonth     				: $("#idRecordMonth").val()
		  , strStartDateday    					: $("#idRecordDay").val()
		  , strHatyuKihonFlug					: $("#idstrHatyuKihonFlug").val()
		  , intHacchuShienKbn					: $("input[name=rdoHacchuShienKbn]:checked").val()
		  , strHacchutenHacchu					: $("#chkHacchutenHacchu").attr("checked")
		  , strShosuIkaKiriage					: $("#chkShosuIkaKiriage").attr("checked")
		  , strShukanHituyouHacchu				: $("#chkShukanHituyouHacchu").attr("checked")
		  , intSoftMeritFlg      			    : xintSoftMeritFlg
		  , intMikenpinJidouKensakuFlag      	: $("input[name=intMikenpinJidouKensakuFlag]:checked").val()
		  , intHacchuShienUriageShukkoMishoriKamiKubun	: $("input[name=intHacchuShienUriageShukkoMishoriKamiKubun]:checked").val()
	}

	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmfj20/kihon_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		default:	// 正常終了
			// 終了メッセージを表示
			afShowMessage($("#hidstrMessage").val());
			$("img[name=imgCmdHatyu]").css("display", "block");
			$("img[name=imgCmdSyukan]").css("display", "block");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
	//	$("#divMeisai").html(text);
	//	$("#divMeisai").show();
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.10.25 新規作成 by 安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmMeisai.reset();
	asrdoHacchuShienKbnChange();
}

<%'2014/04/30 Add Start %>
<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'************************************************************************
%>
function afCheckInput(){
	//（管理者ﾛｸﾞｲﾝ時）
    <% If Trim(Session("ComType")) = CON_ASPIT Then %>
    	//基準日チェック
        if (($("#idRecordYear").val() == "" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('日付の設定が誤っています');
                if($("#idRecordYear").val() == ""){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idRecordYear');
            
            //--基準日数値
            if (!cfValidateIsNumeric_ById("idRecordYear")){ 
                return false; 
            }
            
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){
                if (!cfValidateYearRange_ById("idRecordYear")){ 
                    return false; 
                }
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
        }else{
            alert('必須入力です');
            $("#idRecordYear").focus();
            return false;
        }   
        
        //発注支援に関する必須チェック
        //発注支援使用可否=使用する かつ 発注支援区分=チェック無し のときアラート
        if( $("input[name=rdoHacchuShienKbn]:checked").val() == "1" 
        		&& $("#chkHacchutenHacchu").attr("checked") == false 
        				&& $("#chkShukanHituyouHacchu").attr("checked") == false ){
        	alert('発注支援使用可否で「使用する」が選択されているときは、必ず発注支援区分を選択してください。');
        	return false;
        }
	<% End If %>
	
    //基準日チェック（管理者以外ﾛｸﾞｲﾝ）
	<% If Not Trim(Session("ComType")) = CON_ASPIT Then %>
	    // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "0" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "0" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('日付の設定が誤っています');
                if($("#idRecordYear").val() == "0"){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
         } 	
    <% End If %>
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_R
'*	機能概要		: 曜日名表示(基準日)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 14.04.24 新規作成 by 鶴田
'************************************************************************
%>
function afGetYoubi_R() {
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
	return true;
}
<%'2014/04/30 Add End   %>



<%
'************************************************************************
'*	Javascript関数名: asrdoHacchuShienKbnChange
'*	機能概要		: 発注支援使用可否を変更したときのイベント
'*	引数			: vObj : クリックされたオブジェクト
'*	備考			:
'*  更新履歴        : Rev 14.1.6 新規作成 by 藤本
'*                  : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'************************************************************************
%>
function asrdoHacchuShienKbnChange() {
    <% If( apstrComType = CON_ASPIT )Then %>

    strRdoHacchuShienKbn_1	  = $("#rdoHacchuShienKbn_1").attr("checked");
    strRdoHacchuShienKbn_0	  = $("#rdoHacchuShienKbn_0").attr("checked");
    strChkHacchutenHacchu    = $("#chkHacchutenHacchu").attr("checked");

	if( strRdoHacchuShienKbn_1 == true ){
        //使用する
		$("#chkHacchutenHacchu").removeAttr("disabled");
		$("#chkShukanHituyouHacchu").removeAttr("disabled");
		if( strChkHacchutenHacchu == true ){
		    //発注点発注方式にチェックあり
		    $("#chkShosuIkaKiriage").removeAttr("disabled");
		}else {
		    //発注点発注方式にチェックなし
		    $("#chkShosuIkaKiriage").attr("disabled", "true");
		}
	}else if ( strRdoHacchuShienKbn_0 == true ){
		//使用しない
		$("#chkHacchutenHacchu").attr("disabled", "true");
		$("#chkShukanHituyouHacchu").attr("disabled", "true");
		$("#chkShosuIkaKiriage").attr("disabled", "true");
	}
	<% End If %>
}



// -->
</script>
<%
End Sub
%>
