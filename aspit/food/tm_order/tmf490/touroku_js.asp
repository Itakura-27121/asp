<!-- touroku_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Touroku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Touroku() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14. 6. 3  フォーカス遷移時に入力チェック追加（名称等） by 佐藤
'*              : Rev 15.1.19   企業食材名称・企業食材ｶﾅ名称の入力チェックをデフォルト任意に変更 by 福岡
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    If apintReadOnly < 1 Then   '読み取り専用モード時は読み込まない
	    '仕入先配送パターンセレクトボックスを利用
	    Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("selHaisouPatternCd", apblnConst_DebugMode)

	    '食材大分類セレクトボックスを利用
	    Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)
	    '食材中分類セレクトボックスを利用
	    Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelector", apblnConst_DebugMode)

	    '企業検索レイヤーを利用
	    Call csIncludeKigyoSearchHeader_Shiiresaki_TMF490(False, apblnConst_DebugMode)
    End If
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
		    //▼コマンドボタン
			case "imgCmdCopy":	// 『複写登録』（コマンド）
				// 処理モードをセット
				//$("#hidShoriMode_Touroku").val( "<%= P_CON_SHORI_MODE_TOUROKU%>" );
				<%'複写登録画面を表示 %>
				$("#hidCommandName").val(xName);
				frmKakunin.submit();
				break;
			case "imgCmdApply":	// 『申請』（コマンド）
				//入力チェック
				if (!afCheckInput()) { break; }
				// 処理モードをセット
				$("#hidShoriMode_Touroku").val( "<%= P_CON_SHORI_MODE_CONFIRM%>" );
				<%'確認画面へ遷移 %>
				$("#hidCommandName").val(xName);
				//商品情報管理区分のラジオボタンを活性化
				$("input[name=rdoShohinInfoMng]").removeAttr("disabled");
				frmKakunin.submit();
				break;
			case "imgCmdDelete":	// 『削除』（コマンド）
			    // 処理モードをセット
				$("#hidShoriMode_Touroku").val( "<%= P_CON_SHORI_MODE_CONFIRM%>" );
			    <%'確認画面へ遷移 %>
				$("#hidCommandName").val(xName);
				frmKakunin.submit();
				break;
			//▼ボタン
			case "imgAddOptionalHaisouPattern":	// 『追加配送パターン設定』（ボタン）
				asOpenPopupOptionalHaisouPatternLayer();
				break;
			case "imgOptionalHaisouPatternSettei":	// 『設定』（追加配送ﾊﾟﾀｰﾝ設定レイヤー・ボタン）
				asSaveOptionalHaisouPattern();
				break;
			case "imgModifyData":	// 『データ修正』（ボタン）
				asModifyData();
				break;
			case "imgReset":        //『リセット』（ボタン）
			    asReset();
			    asInitialize_touroku_display();
			    break;
			case "imgEditTanka":	// 『単価変更』（ボタン）
				asEditTanka();
				break;
			case "imgAddTanka2":	// 『単価追加(単価２)』（ボタン）
				asSetTankaN(true, ($("#hidEnableTanka_3").val() == 1));
				break;
			case "imgAddTanka3":	// 『単価追加(単価３)』（ボタン）
				asSetTankaN(($("#hidEnableTanka_2").val() == 1), true);
				break;
			case "imgDeleteTanka2":	// 『単価削除(単価２)』（ボタン）
				if (!confirm("単価２を削除してよろしいですか？")) {
					break;
				}
				asSetTankaN(false, ($("#hidEnableTanka_3").val() == 1));
				break;
			case "imgDeleteTanka3":	// 『単価削除(単価３)』（ボタン）
				if (!confirm("単価３を削除してよろしいですか？")) {
					break;
				}
				asSetTankaN(($("#hidEnableTanka_2").val() == 1), false);
				break;
			case "imgReflectTanka":	// 『単価変更反映』（ボタン）
			case "imgReflectTanka_1":	// 『単価１変更反映』（ボタン）
			case "imgReflectTanka_2":	// 『単価２変更反映』（ボタン）
			case "imgReflectTanka_3":	// 『単価３変更反映』（ボタン）
				asReflectTanka(xName);
				break;
			//▼カレンダー	
			case "imgUsableDateFrom_Calender":	// 『取扱開始日』（カレンダー）
				asOpenCalendar("UsableDateFrom", "取扱開始日", asChangeUsableDateFrom, 560, 180);
				break;
			case "imgUsableDateTo_Calender":	// 『取扱終了日』（カレンダー）
				asOpenCalendar("UsableDateTo", "取扱終了日", asChangeUsableDateTo, 590, 180);
				break;
			case "imgNewTankaBeginDate_Calender":	// 『新単価開始日』（カレンダー）
				asOpenCalendar("NewTankaBeginDate", "新単価開始日", asChangeNewTankaBeginDate, 720, 180);
				break;
			case "imgEdit_NewTankaBeginDate_Calender":	// 『新単価開始日(単価変更支援用)』（カレンダー）
				asOpenCalendar("Edit_NewTankaBeginDate", "新単価開始日(編集専用)", asChangeEdit_NewTankaBeginDate, 880, 140);
				break;
		    case "imgCmdConfirm": // 『設定状況確認』（ボタン）
		        asPopupFunction("TMFK20");
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	
	//◆日付変更時の処理
	//--取扱開始日・終了日
	$("#txtUsableDateFrom_Y, #selUsableDateFrom_M, #selUsableDateFrom_D").change(asChangeUsableDateFrom);
	$("#txtUsableDateTo_Y, #selUsableDateTo_M, #selUsableDateTo_D").change(asChangeUsableDateTo);
	//--新単価開始日
	$("#txtNewTankaBeginDate_Y, #selNewTankaBeginDate_M, #selNewTankaBeginDate_D").change(asChangeNewTankaBeginDate);
	//--単価変更支援時・新単価開始日
	$("#txtEdit_NewTankaBeginDate_Y, #selEdit_NewTankaBeginDate_M, #selEdit_NewTankaBeginDate_D").change(asChangeEdit_NewTankaBeginDate);
	
	//◆企業変更時の処理
	$("#selKigyoCd").change(asOnChangeKigyo);
	//◆配送ﾊﾟﾀｰﾝ変更時の処理 
	$("#selHaisouPatternCd").change(asOnChangeHaisouPatternCd);
	
	//◆業者食材名称変更時の処理
//	$("#txtGyoshaShokuzaiName").change(asOnChangeGyoshaShokuzaiNm);
	$("#txtGyoshaShokuzaiName").blur(asOnChangeGyoshaShokuzaiNm);
	
	//◆業者食材ｶﾅ名称変更時の処理
//	$("#txtGyoshaShokuzaiKanaName").change(asOnChangeGyoshaShokuzaiKanaNm);
	$("#txtGyoshaShokuzaiKanaName").blur(asOnChangeGyoshaShokuzaiKanaNm);


	<%'企業食材名称変更時の処理 %>
	$("#txtKigyoShokuzaiName").blur(asOnBlurKigyoShokuzaiName);
	<%'企業食材ｶﾅ名称変更時の処理 %>
	$("#txtKigyoShokuzaiKanaName").blur(asOnBlurKigyoShokuzaiKanaName);

	<%'規格フォーカス遷移時の処理 %>
	$("#txtKikakuName").blur(asOnBlurKikakuName);
	<%'規格ｶﾅ名称フォーカス遷移時の処理 %>
	$("#txtKikakuKanaName").blur(asOnBlurKikakuKanaName);  	
	
	
	//◆商品情報管理区分変更時の処理
    $(".ShohinInfoMngKubun").change(function () {
        asChangeShohinInfoMngKubun($("input[name=rdoShohinInfoMng]:checked").val(),true);           
    });
 
	
	//◆ボタン押下時の処理
	//--食材選択ボタン
	$("#btnShokuzaiSelect").click(asOnClickShokuzaiSelectButton);
	//--関連削除ボタン
	$("#btnDelRelation").click(asOnClickDelRelationButton);

	
	//◆アンロード時の処理
	$(window).unload(asOnUnload);
	
    //初期化処理
	asInitialize_touroku_display();
	
	//ラジオボタンの設定
	<%If apblnUseFDBKubun = True Then%>
	    asChangeShohinInfoMngKubun("<%=apintShohinInfoManageKubun %>",false);
	<%End If %>
    
	// コマンドボタンの表示制御
	<%if apintReadOnly = 0 Then
	    if apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then %>
	        $("img[name=imgCmdCopy]").show();
	        $("img[name=imgCmdDelete]").show();
	<%  End if%>
	    $("img[name=imgCmdApply]").show();
	<%End if %>
    <%If apblnShowCmdConfirmFlg Then %>
	    $("img[name=imgCmdConfirm]").show();
	<% End If %>
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//N価使用しない時の単価変更支援の表示
	<%If apblnUseNKaKubun = false And apintReadOnly < 1 Then %>
	    $("#Edit_Header").show();
	<%End If %>
	
	//読み取り専用によるボタンの表示制御
	<% If apintReadOnly = 1 Then %>
	    $("img[name=imgModifyData]").css("visibility", "hidden");
	    $("img[name=imgReset]").css("visibility", "hidden");
	    $("img[name=imgReflectTanka]").css("visibility", "hidden");
	<% End If %>
	
	if ($("#hidModifyData").val() == 1){
	    //データ修正ボタンが押された場合はデータ修正中の表示
//	    asModifyData();
        $("img[name=imgModifyData]").click();
	}

	<%If apintTorokuIrai_Flg = P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI Then %>
    //見積一覧から遷移した場合は、『単価変更ボタン』押下後の状態で表示する
	    asEditTanka();
    <% End If %>

	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*  JS関数名    : asInitialize_touroku_display()
'*  機能概要    : 初期化用処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
%>
function asInitialize_touroku_display() {
	<%if apintReadOnly < 1 Then %>
	    //食材登録ルールの取得
	    $("#selKigyoCd").change();
	    <%if apstrCommandName = "imgCmdCopy" or apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then %>
	        asSetHaisouPattern();
	    <%End If %>
	    <%'If apstrCommandName = "imgCmdCopy" Then %>
	    //追加配送ﾊﾟﾀｰﾝ設定をセットする
	    $("#idOptionalHaisouPattern").text("<%=apstrOptionalHaisouPatternName %>");
	    $("#hidOptionalHaisouPattern").val("<%=apstrOptionalHaisouPattern %>");
	    <%'End If %>
	        
	    //数値のセット
	    asCalculateBaika();
	    //曜日のセット
	    asChangeUsableDateFrom();
	    asChangeUsableDateTo();
	    asChangeNewTankaBeginDate();
	    asChangeEdit_NewTankaBeginDate();

	<%Else %>
	    //発注ｺﾝﾄﾛｰﾙの存在有無による制御
		if ($("#hidExistHacchuControl").val()=="True"){
		    $(".tdHacchuCtrl_Effected").show();
		    $(".trHacchuCtrl_Effected").show();
		}else{
		    $(".tdHacchuCtrl_Effected").hide();
		    $(".trHacchuCtrl_Effected").hide();
		}
	    //N価使用区分反映
		if ($("#hidUseNKaKubun").val() == "True") {
			$("#tblTanka").removeClass("tblTabMeisai");
			$("td.tanka_header").show();
			$("#idTankaHeader1").attr("width", "219px");
			asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
		} else {
			$("#tblTanka").addClass("tblTabMeisai");
			$("td.tanka_header").hide();
			$("#idTankaHeader1").removeAttr("width");
			$("td.cell_tanka2").hide();
			$("td.cell_tanka3").hide();
		}
	<%End if%>
	<% If apblnUseNKaKubun or apintReadOnly = 1 Then %>
	    asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
	<% End If %>
	<%If apintOpenKbn = P_CON_OPEN_KBN_SHOHININFO Then%>
	    //食材選択ボタンを非活性化
	    $("#btnShokuzaiSelect").attr("disabled", "disabled");
	<% End If %>
	asChangeShokuchiKubun($("#selShokuchiKubun").val());

	<%If apintTorokuIrai_Flg = P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI Then %>
    //見積一覧から遷移した場合は、引き継ぎ『単価開始日』を初期表示する
	    $("#txtEdit_NewTankaBeginDate_Y").val("<% = left(apstrNewTankaBeginDate_Edit,4) %>");
	    $("#selEdit_NewTankaBeginDate_M").val("<% = Mid(apstrNewTankaBeginDate_Edit,6,2) %>");
	    $("#selEdit_NewTankaBeginDate_D").val("<% = right(apstrNewTankaBeginDate_Edit,2) %>");
	    asChangeEdit_NewTankaBeginDate();
	    $("#txtShokuzaiBikou").val("<% = apstrShokuzaiBikou %>");

	<% End If %>
}

function asSetHaisouPattern(){
//配送パターンセレクトを初期値でセットする
    var xHaisouPatternLoaded = true;
   
	///配送パターンセレクトの読み込み待ち
	if ($("#selHaisouPatternCd").attr("disabled")){
        xHaisouPatternLoaded = false;
	}
	
    if (!xHaisouPatternLoaded) {
        setTimeout('asSetHaisouPattern()',100);
	    return;
    }
    
    $("#selHaisouPatternCd").val(<%=apintHaisouPatternCd %>);   
}
<%
'************************************************************************
'*  JS関数名    : asModifyData()
'*  機能概要    : データ修正
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asModifyData() {
	$("img.img_button[name='imgModifyData']").css("visibility", "hidden");
	$("#TankaChange_Common_Header").hide();     //「食材単価変更支援」表示列
	$("#TankaChange_Common_Header").css("border-color","transparent"); 
	$("tr.Edit_Baika").hide();
	$("#Edit_Header").hide();
	$("#Reflect_Header").hide();
	//$("#Modify_Header").show();
	
	<%'フラグ制御%>
	$("#hidModifyData").val("1");
	$(".ReflectTankaFlg").val(0);
	
	//読み取り専用divを非表示
	$("#idAreaOldHonbuBaika_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_ReadOnly").hide();
	$("#idAreaNewTankaBeginDate_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_ReadOnly").hide();
	$("#idAreaHacchuTani_ReadOnly").hide();
	$("#idAreaHacchuIrisu_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_ReadOnly").hide();
	$("#idAreaOldHonbuBaika_2_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_2_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_2_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_2_ReadOnly").hide();
	$("#idAreaHacchuTani_2_ReadOnly").hide();
	$("#idAreaHacchuIrisu_2_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_2_ReadOnly").hide();
	$("#idAreaOldHonbuBaika_3_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_3_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_3_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_3_ReadOnly").hide();
	$("#idAreaHacchuTani_3_ReadOnly").hide();
	$("#idAreaHacchuIrisu_3_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_3_ReadOnly").hide();
	$("#idAreaHonbuHacchuTani_ReadOnly").hide();
	$("#idAreaHonbuHacchuIrisu_ReadOnly").hide();
	$("#idAreaTankaTani_ReadOnly").hide();
	$("#idAreaDecimalHacchu_ReadOnly").hide();
	$("#idAreaTaxKubun_ReadOnly").hide();
	$("#idAreaHacchuKubun_ReadOnly").hide();
	$("#idAreaButsuryuKubun_ReadOnly").hide();
	//$("#idAreaShokuchiKubun_ReadOnly").hide();    //諸口は編集不可のまま
	$("#idAreaSoubahinKubun_ReadOnly").hide();
	//編集用divを表示
	$("#idAreaOldHonbuBaika_Editable").show();
	$("#idAreaOldTenpoBaika_Editable").show();
	$("#idAreaNewTankaBeginDate_Editable").show();
	$("#idAreaNewHonbuBaika_Editable").show();
	$("#idAreaNewTenpoBaika_Editable").show();
	$("#idAreaHacchuTani_Editable").show();
	$("#idAreaHacchuIrisu_Editable").show();
	$("#idAreaShokuzaiBikou_Editable").show();
	$("#idAreaOldHonbuBaika_2_Editable").show();
	$("#idAreaOldTenpoBaika_2_Editable").show();
	$("#idAreaNewHonbuBaika_2_Editable").show();
	$("#idAreaNewTenpoBaika_2_Editable").show();
	$("#idAreaHacchuTani_2_Editable").show();
	$("#idAreaHacchuIrisu_2_Editable").show();
	$("#idAreaShokuzaiBikou_2_Editable").show();
	$("#idAreaOldHonbuBaika_3_Editable").show();
	$("#idAreaOldTenpoBaika_3_Editable").show();
	$("#idAreaNewHonbuBaika_3_Editable").show();
	$("#idAreaNewTenpoBaika_3_Editable").show();
	$("#idAreaHacchuTani_3_Editable").show();
	$("#idAreaHacchuIrisu_3_Editable").show();
	$("#idAreaShokuzaiBikou_3_Editable").show();
	$("#idAreaTankaTani_Editable").show();
	$("#idAreaDecimalHacchu_Editable").show();
	$("#idAreaTaxKubun_Editable").show();
	$("#idAreaHacchuKubun_Editable").show();
	$("#idAreaButsuryuKubun_Editable").show();
	//$("#idAreaShokuchiKubun_Editable").show();
	$("#idAreaSoubahinKubun_Editable").show();
}
<%
'************************************************************************
'*  JS関数名    : asReset()
'*  機能概要    : リセットボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24 新規作成 by 森川  
'*  　　　　    : Rev 14.06.10 項目「温度帯」追加 by 江崎  
'************************************************************************
%>
function asReset() {
    $("#txtKigyoShokuzaiCd").val("<% = apstrKigyoShokuzaiCd %>");
    $("#txtKigyoShokuzaiName").val("<% = apstrKigyoShokuzaiName %>");
	$("#txtKigyoShokuzaiKanaName").val("<% = apstrKigyoShokuzaiKanaName %>");
	
	//複写時の初期表示判断用ﾌﾗｸﾞをリセット
	$("#hidCopyInitialDisp").val('true');
	
	ag_idDaiBunruiSelector_SetValue = "<% = apintDaiBunruiCd %>";   
	ag_idDaiBunruiSelector_InitFlag = true;
	ag_idChuBunruiSelector_SetValue = "<% = apintChuBunruiCd %>";   
	ag_idChuBunruiSelector_InitFlag = true;
	
	cfLoadSelect_idDaiBunruiSelector();
	
	<% If aplngKigyoCd = 0 Then %>
	$("#selKigyoCd").val($("#selKigyoCd option:first").val());
	<% Else %>
	$("#selKigyoCd").val("<% = aplngKigyoCd %>");
	<% End If %>
	
	$("#txtGyoshaShokuzaiCd").val("<% = apstrGyoshaShokuzaiCd %>");
	$("#txtGyoshaShokuzaiName").val("<% = apstrGyoshaShokuzaiName %>");
	$("#txtGyoshaShokuzaiKanaName").val("<% = apstrGyoshaShokuzaiKanaName %>");
	$("#txtKikakuName").val("<% = apstrKikakuName %>");
	$("#txtKikakuKanaName").val("<% = apstrKikakuKanaName %>");
	$("#selHaisouPatternCd").val("<% = apintHaisouPatternCd %>");
	$("#hidOptionalHaisouPattern").val("<% = apstrOptionalHaisouPattern %>");
	$("#idOptionalHaisouPattern").text("<% = apstrOptionalHaisouPatternName %>");
	$("#selTemperatureZone").val("<% = apintTemperatureZone %>");
	
	$("#txtUsableDateFrom_Y").val("<% = cfYear(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#selUsableDateFrom_M").val("<% = cfMonth(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#selUsableDateFrom_D").val("<% = cfDay(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#txtUsableDateTo_Y").val("<% = cfYear(afFormatDateString(apstrUsableDateTo)) %>");
	$("#selUsableDateTo_M").val("<% = cfMonth(afFormatDateString(apstrUsableDateTo)) %>");
	$("#selUsableDateTo_D").val("<% = cfDay(afFormatDateString(apstrUsableDateTo)) %>");
	
	<%If apblnUseFDBKubun = True Then%>
	    //--商品情報関連のリセット処理
	    $("input[name=rdoShohinInfoMng]").val(["<% = apintShohinInfoManageKubun %>"]);
	    $("input[name=rdoRelatedShohinInfo]").val(["<% = apintRelatedShohinInfoKubun %>"]);
	    asChangeShohinInfoMngKubun("<%=apintShohinInfoManageKubun %>",false);
	    $("#idShohinInfo_ShokuzaiName").val("<% = apstrShohinInfo_ShohinNmLong %>");    
	<%End If %>
	
	$("#hidEnableTanka_2").val("<% = cfIIf(apblnEnableTanka_2, 1, 0) %>");
	$("#hidEnableTanka_3").val("<% = cfIIf(apblnEnableTanka_3, 1, 0) %>");
	
	
	$("#txtOldHonbuBaika").val("<% = afFormatDecimal(apcurOldHonbuBaika, 2) %>");
	$("#txtOldHonbuBaika_2").val("<% = afFormatDecimal(apcurOldHonbuBaika_2, 2) %>");
	$("#txtOldHonbuBaika_3").val("<% = afFormatDecimal(apcurOldHonbuBaika_3, 2) %>");
	$("#txtNewHonbuBaika").val("<% = afFormatDecimal(apcurNewHonbuBaika, 2) %>");
	$("#txtNewHonbuBaika_2").val("<% = afFormatDecimal(apcurNewHonbuBaika_2, 2) %>");
	$("#txtNewHonbuBaika_3").val("<% = afFormatDecimal(apcurNewHonbuBaika_3, 2) %>");
	$("#txtOldTenpoBaika").val("<% = afFormatDecimal(apcurOldTenpoBaika, 2) %>");
	$("#txtOldTenpoBaika_2").val("<% = afFormatDecimal(apcurOldTenpoBaika_2, 2) %>");
	$("#txtOldTenpoBaika_3").val("<% = afFormatDecimal(apcurOldTenpoBaika_3, 2) %>");
	$("#txtNewTenpoBaika").val("<% = afFormatDecimal(apcurNewTenpoBaika, 2) %>");
	$("#txtNewTenpoBaika_2").val("<% = afFormatDecimal(apcurNewTenpoBaika_2, 2) %>");
	$("#txtNewTenpoBaika_3").val("<% = afFormatDecimal(apcurNewTenpoBaika_3, 2) %>");
	$("#selOldTenpoTankaTekiyouKubun").val("<% = apintOldTenpoTankaTekiyouKubun %>");
	$("#selOldTenpoTankaTekiyouKubun_2").val("<% = apintOldTenpoTankaTekiyouKubun_2 %>");
	$("#selOldTenpoTankaTekiyouKubun_3").val("<% = apintOldTenpoTankaTekiyouKubun_3 %>");
	$("#selNewTenpoTankaTekiyouKubun").val("<% = apintNewTenpoTankaTekiyouKubun %>");
	$("#selNewTenpoTankaTekiyouKubun_2").val("<% = apintNewTenpoTankaTekiyouKubun_2 %>");
	$("#selNewTenpoTankaTekiyouKubun_3").val("<% = apintNewTenpoTankaTekiyouKubun_3 %>");
	$("#txtNewTankaBeginDate_Y").val("<% = cfYear(afFormatDateString(apstrNewTankaBeginDate)) %>");
	$("#selNewTankaBeginDate_M").val("<% = cfMonth(afFormatDateString(apstrNewTankaBeginDate)) %>");
	$("#selNewTankaBeginDate_D").val("<% = cfDay(afFormatDateString(apstrNewTankaBeginDate)) %>");
	
	$("#idAreaOldHonbuBaika_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika").val(), 2));
	$("#idAreaOldTenpoBaika_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika", "hidOldTenpoBaika", "hidOldTenpoTankaTekiyouKubun"));
	$("#idAreaNewTankaBeginDate_ReadOnly").html(afFormatDateString($("#hidNewTankaBeginDate").val()));
	$("#idAreaNewHonbuBaika_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika").val(), 2));
	$("#idAreaNewTenpoBaika_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika", "hidNewTenpoBaika", "hidNewTenpoTankaTekiyouKubun"));
	$("#idAreaOldHonbuBaika_2_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika_2").val(), 2));
	$("#idAreaOldTenpoBaika_2_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika_2", "hidOldTenpoBaika_2", "hidOldTenpoTankaTekiyouKubun_2"));
	$("#idAreaNewHonbuBaika_2_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika_2").val(), 2));
	$("#idAreaNewTenpoBaika_2_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika_2", "hidNewTenpoBaika_2", "hidNewTenpoTankaTekiyouKubun_2"));
	$("#idAreaOldHonbuBaika_3_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika_3").val(), 2));
	$("#idAreaOldTenpoBaika_3_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika_3", "hidOldTenpoBaika_3", "hidOldTenpoTankaTekiyouKubun_3"));
	$("#idAreaNewHonbuBaika_3_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika_3").val(), 2));
	$("#idAreaNewTenpoBaika_3_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika_3", "hidNewTenpoBaika_3", "hidNewTenpoTankaTekiyouKubun_3"));
	
	$("#idPrevOldHonbuBaika").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika").val(), 2));
	$("#idPrevOldTenpoBaika").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika").val(), 2));
	$("#idPrevNewTankaBeginDate").text(afFormatDateString($("#hidPrevNewTankaBeginDate").val()));
	$("#idPrevNewHonbuBaika").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika").val(), 2));
	$("#idPrevNewTenpoBaika").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika").val(), 2));
	$("#idPrevOldHonbuBaika_2").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika_2").val(), 2));
	$("#idPrevOldTenpoBaika_2").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika_2").val(), 2));
	$("#idPrevNewHonbuBaika_2").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika_2").val(), 2));
	$("#idPrevNewTenpoBaika_2").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika_2").val(), 2));
	$("#idPrevOldHonbuBaika_3").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika_3").val(), 2));
	$("#idPrevOldTenpoBaika_3").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika_3").val(), 2));
	$("#idPrevNewHonbuBaika_3").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika_3").val(), 2));
	$("#idPrevNewTenpoBaika_3").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika_3").val(), 2));
	
	$("#txtEdit_NewTankaBeginDate_Y").val("");
	$("#selEdit_NewTankaBeginDate_M").val("");
	$("#selEdit_NewTankaBeginDate_D").val("");
	$("#txtEdit_NewHonbuBaika").val("");
	$("#txtEdit_NewTenpoBaika").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	
	$("#txtEdit_NewHonbuBaika_2").val("");
	$("#txtEdit_NewTenpoBaika_2").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);

	$("#txtEdit_NewHonbuBaika_3").val("");
	$("#txtEdit_NewTenpoBaika_3").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	
	$("#selHacchuTani").val("<% = apintHacchuTani %>");
	$("#selHacchuTani_2").val("<% = apintHacchuTani_2 %>");
	$("#selHacchuTani_3").val("<% = apintHacchuTani_3 %>");
	$("#txtHacchuIrisu").val("<% = afFormatDecimal(apcurHacchuIrisu, 3) %>");
	$("#txtHacchuIrisu_2").val("<% = afFormatDecimal(apcurHacchuIrisu_2, 3) %>");
	$("#txtHacchuIrisu_3").val("<% = afFormatDecimal(apcurHacchuIrisu_3, 3) %>");
	$("#txtShokuzaiBikou").val("<% = afConvertTextForJavaScript(apstrCurrent_ShokuzaiBikou) %>");
	$("#txtShokuzaiBikou_2").val("<% = afConvertTextForJavaScript(apstrCurrent_ShokuzaiBikou_2) %>");
	$("#txtShokuzaiBikou_3").val("<% = afConvertTextForJavaScript(apstrCurrent_ShokuzaiBikou_3) %>");

	$("#selTankaTani").val("<% = apintTankaTani %>");
	$("input[name=rdoDecimalHacchu]").val(["<% = apintDecimalHacchu %>"]);
	$("#selTaxKubun").val("<% = apintTaxKubun %>");
	$("#selHacchuKubun").val("<% = apintHacchuKubun %>");
	$("#selButsuryuKubun").val("<% = apintButsuryuKubun %>");
	$("#selShokuchiKubun").val("<% = apintShokuchiKubun %>");
	$("#selShokuchiKubun").change();
	$("#selSoubahinKubun").val("<% = apintSoubahinKubun %>");
	
}
<%
'************************************************************************
'*  JS関数名    : asEditTanka()
'*  機能概要    : 編集用表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asEditTanka() {
	$("#Edit_Header").hide();
	$("#Reflect_Header").show();
	$("tr.Edit_Baika").show();
	$("#imgEditTanka").hide();
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeKigyo
'*  機能概要    : 企業変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 15.1.19   企業食材名称・企業食材ｶﾅ名称の入力チェックをデフォルト任意に変更 by 福岡
'************************************************************************
%>
function asOnChangeKigyo() {
    <% If apintOpenKbn <> P_CON_OPEN_KBN_ICHIRAN Then %>
	    $("#idOptionalHaisouPattern").text("");
	    $("#hidOptionalHaisouPattern").val("");
	<%End If %>

	
	<%' idRuleInfomationへのAjax呼出 %>
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, lngKigyoCd	    : $("#selKigyoCd").val()
	}
	asDebugShowMap(xDataMap, "asOnChangeKigyo");
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idRuleInfomation").load
		(  "../tmf490/ruleInfomation_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOnChangeKigyo_CallBack(text, status);}
		);
}
function asOnChangeKigyo_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	
	// 処理結果確認
	if (status == "success") {
	    
	    //◆企業セレクトに紐づく関数をはずす
	    $("#selKigyoCd").unbind("change");
	    
		// ◆ルール表示
		//--位置調整
		if ("<%=apstrRejectReason%>"!=""){
		    $(".tblShokuzaiNamingRule").css("top","350px");
		}else{
		    $(".tblShokuzaiNamingRule").css("top","250px");
		}
		$("#idShokuzaiNamingRule").toggle($("#hidRegistRule_KigyoShokuzaiCdKetaKubun").val() != 0);

		// ◆ルール変更反映
		//-- 企業食材コード
		if ($("#txtKigyoShokuzaiCd").length == 1) {

			if ($("#hidRegistRule_IsAutoNumber").val() == "True" &&
              ($("#hidShoninKubun").val() == <%=P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI %> && $("#hidKigyoShokuzaiCd_Before").val() =="") ){
		            //企業食材コードを自動付番する場合 and 企業食材コードが未設定の場合
			        var xLblKigyoShokuzaiCd = "自動付番";

				    $("#idKigyoShokuzaiCdPrefix").text(xLblKigyoShokuzaiCd);
				    $("#txtKigyoShokuzaiCd").val("");
				    $("#txtKigyoShokuzaiCd").hide();
				    $("#imgKigyoShokuzaiCdRequired").hide();
			} else {
			//自動付番しない場合 or 企業食材コードが設定済みの場合
			    if( $("#hidRegistRule_ShokuzaiCdInputControl").val() != <%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>){
			    //企業食材コードが入力不可でなければ頭文字をラベル表示
				    $("#idKigyoShokuzaiCdPrefix").text($("#hidRegistRule_KigyoShokuzaiCdPrefix").val());
				}else{
				    $("#idKigyoShokuzaiCdPrefix").text('');
				}
				if ($("#hidKigyoShokuzaiCd_Before").val()!="" || $("#hidCopyInitialDisp").val() == 'true'){  
				//--*企業食材コードが設定済みの場合
				    if ($("#hidRegistRule_ShokuzaiCdInputControl").val() == <%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>){
				        $("#idKigyoShokuzaiCdPrefix").text($("#hidKigyoShokuzaiCd_Before").val());
				    }else{
				        //設定済みの値が登録ルールに従っているか判断する
				        var xPrefix_RegisteredShokuzaiCd;
				        var xSuffix_RegisteredShokuzaiCd = $("#hidKigyoShokuzaiCd").val();
				        //頭文字のルール設定がある場合
				        var xPreffixLength = $("#hidRegistRule_KigyoShokuzaiCdPrefixLength").val() - 0;
				        //設定済みのコードの頭文字部分を切り出し
				        xPrefix_RegisteredShokuzaiCd = $("#hidKigyoShokuzaiCd").val().substr(0,xPreffixLength)
				        if (xPrefix_RegisteredShokuzaiCd == $("#hidRegistRule_KigyoShokuzaiCdPrefix").val()) {
				            xSuffix_RegisteredShokuzaiCd = xSuffix_RegisteredShokuzaiCd.slice(xPreffixLength);
				        }
				        $("#txtKigyoShokuzaiCd").val(xSuffix_RegisteredShokuzaiCd);
				    }
				}
				var xMaxLengthOld = $("#txtKigyoShokuzaiCd").attr("maxlength") - 0;
				var xSuffixLength = $("#hidRegistRule_KigyoShokuzaiCdSuffixLength").val() - 0;
				if ($("#txtKigyoShokuzaiCd").val().length > xSuffixLength) {
					$("#txtKigyoShokuzaiCd").val("");
				}
				if (xMaxLengthOld != xSuffixLength) {
					$("#txtKigyoShokuzaiCd").attr("maxlength", xSuffixLength);
					$("#txtKigyoShokuzaiCd").removeClass("txtNum" + xMaxLengthOld);
					$("#txtKigyoShokuzaiCd").addClass("txtNum" + xSuffixLength);
				}
				var xInputKbn_KigyoShokuzaiCd = $("#hidRegistRule_ShokuzaiCdInputControl").val();
		        if ($("#hidAutoApproveKubun").val() == <%=P_CON_AUTOAPPROVE_KUBUN_NONE %>){
		            //--自動承認でない場合
		            switch (xInputKbn_KigyoShokuzaiCd){
		                case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
		                    $("#txtKigyoShokuzaiCd").val("");
				            $("#txtKigyoShokuzaiCd").hide();
				            $("#imgKigyoShokuzaiCdRequired").hide();
				            break;
				        case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
				            $("#txtKigyoShokuzaiCd").show();
				            $("#imgKigyoShokuzaiCdRequired").show();
				            break;
				        default:                                                    //入力任意
		                    $("#txtKigyoShokuzaiCd").show();
		                    $("#imgKigyoShokuzaiCdRequired").hide();
		                    break;
		            }
		        }else{
		            if ($("#hidShoninKubun").val() =="<%=P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI %>"){
		                //if(($("#hidKigyoShokuzaiCd_Before").val() !="" && $("#hidRegistRule_ShokuzaiCdInputControl").val() == <%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>)==false){
		                if($("#hidRegistRule_ShokuzaiCdInputControl").val() != <%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>){    
		                    $("#txtKigyoShokuzaiCd").show();
				            $("#imgKigyoShokuzaiCdRequired").show();
				        }
				    }
		        }  
			}
		}
		//-- 企業食材名称
		if ($("#txtKigyoShokuzaiName").length == 1) {
		    var xInputKbn_KigyoShokuzaiNm = $("#hidRegistRule_KigyoShokuzaiNameInputControl").val();
		    if ($("#hidAutoApproveKubun").val() == <%=P_CON_AUTOAPPROVE_KUBUN_NONE %>){
		        switch (xInputKbn_KigyoShokuzaiNm){
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
		                $("#txtKigyoShokuzaiName").val("");
				        $("#txtKigyoShokuzaiName").hide();
				        $("#imgKigyoShokuzaiNameRequired").hide();
		                break;
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
		                $("#txtKigyoShokuzaiName").show();
		                $("#imgKigyoShokuzaiNameRequired").show();
		                break;
		            default:                                                    //入力任意
		                $("#txtKigyoShokuzaiName").show();
				        $("#imgKigyoShokuzaiNameRequired").hide();
		                break;
    		            
		        }
		    }else{
		        $("#txtKigyoShokuzaiName").show();
			    $("#imgKigyoShokuzaiNameRequired").show(); 
		    } 
		}
		//-- 企業食材ｶﾅ名称
		if ($("#txtKigyoShokuzaiKanaName").length == 1) {
		    var xInputKbn_KigyoShokuzaiKanaNm = $("#hidRegistRule_KigyoShokuzaiKanaNameInputControl").val();
		    if ($("#hidAutoApproveKubun").val() == <%=P_CON_AUTOAPPROVE_KUBUN_NONE %>){
		        switch (xInputKbn_KigyoShokuzaiKanaNm){
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
		                $("#txtKigyoShokuzaiKanaName").val("");
				        $("#txtKigyoShokuzaiKanaName").hide();
				        $("#imgKigyoShokuzaiKanaNameRequired").hide();
		                break;
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
		                $("#txtKigyoShokuzaiKanaName").show();
		                $("#imgKigyoShokuzaiKanaNameRequired").show();
		                break;
		            default:                                                    //入力任意
		                $("#txtKigyoShokuzaiKanaName").show();
				        $("#imgKigyoShokuzaiKanaNameRequired").hide();
		                break;
		        }
		    }else{
		        $("#txtKigyoShokuzaiKanaName").show();
				$("#imgKigyoShokuzaiKanaNameRequired").show(); 
		    }
		}
		//-- 規格
		if ($("#txtKikakuName").length == 1) {
		    var xInputKbn_Kikaku = $("#hidRegistRule_KikakuInputControl").val();
		    switch (xInputKbn_Kikaku){
		        case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
				    $("#imgKikakuNameRequired").hide();
		            break;
		        case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
				    $("#imgKikakuNameRequired").show();
		            break;
		        default:                                                    //入力任意
		            $("#imgKikakuNameRequired").hide();
		            break;
		    }
		}
		//-- 大分類
		if ($("#idDaiBunruiSelector").length == 1) {
		    var xInputKbn_Daibunrui = $("#hidRegistRule_DaibunruiInputControl").val();
		    if ($("#hidAutoApproveKubun").val() == <%=P_CON_AUTOAPPROVE_KUBUN_NONE %>){
		        switch (xInputKbn_Daibunrui){
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
		                <%if apintOpenKbn <> P_CON_OPEN_KBN_ICHIRAN Then%>
		                    $("#idDaiBunruiSelector").val(0);
		                <%End If %>
				        $("#idDaiBunruiSelector").hide();
				        $("#imgDaiBunruiRequired").hide();
		                break;
		            case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
		                $("#idDaiBunruiSelector").show();
				        $("#imgDaiBunruiRequired").show();
		                break;
		            default:                                                    //入力任意
		                $("#idDaiBunruiSelector").show();
		                $("#imgDaiBunruiRequired").hide();
		                break;
		        }
		    }else{
		        $("#idDaiBunruiSelector").show();
				$("#imgDaiBunruiRequired").show();
		    }
		    //「更新食材」かつ「業者委任しない」場合はラベル表示
		    if ($("#hidShoninKubun").val() > <%=P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI %> && $("#hidGyoshaIninFlg").val() == 0){
		        $("#idDaiBunruiSelector").hide();
			    $("#imgDaiBunruiRequired").hide();
		    }   
		}
		//-- 中分類
		if ($("#idChuBunruiSelector").length == 1) {
		    var xInputKbn_Chubunrui = $("#hidRegistRule_ChubunruiInputControl").val();
		    switch (xInputKbn_Chubunrui){
		        case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>":     //入力不可
		            <%if apintOpenKbn <> P_CON_OPEN_KBN_ICHIRAN Then %>
		                $("#idChuBunruiSelector").val(0);
		            <%End if %>
				    $("#idChuBunruiSelector").hide();
				    $("#imgChuBunruiRequired").hide();
		            break;
		        case "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>":     //入力必須
		            $("#idChuBunruiSelector").show();
				    $("#imgChuBunruiRequired").show();
		            break;
		        default:                                                    //入力任意
		            $("#idChuBunruiSelector").show();
		            $("#imgChuBunruiRequired").hide();
		            break;
		    }
		    //「更新食材」かつ「業者委任しない」かつ「入力必須でない」場合はラベル表示
		    if ($("#hidShoninKubun").val() > <%=P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI %> && $("#hidGyoshaIninFlg").val() == 0
		     && (xInputKbn_Chubunrui!="<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED %>" || $("#hidChuBunruiCd").val() != 0 )){
		        $("#idChuBunruiSelector").hide();
			    $("#imgChuBunruiRequired").hide();
			    $("#ChuBunruiLbl").show();
		    }   
		}
		
		//◆発注ｺﾝﾄﾛｰﾙの存在有無による制御
		if ($("#hidExistHacchuControl").val()=="True"){
		    $(".tdHacchuCtrl_Effected").show();
		    $(".trHacchuCtrl_Effected").show();
		    asOnChangeHaisouPatternCd();
		}else{
		    $(".tdHacchuCtrl_Effected").hide();
		    $(".trHacchuCtrl_Effected").hide();
		}
		
		// ◆N価使用区分反映
		if ($("#hidUseNKaKubun").val() == "True") {
			$("#tblTanka").removeClass("tblTabMeisai");
			$("td.tanka_header").show();
			$("#idTankaHeader1").attr("width", "219px");
			asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
		} else {
			$("#tblTanka").addClass("tblTabMeisai");
			$("td.tanka_header").hide();
			$("#idTankaHeader1").removeAttr("width");
			$("td.cell_tanka2").hide();
			$("td.cell_tanka3").hide();
			asSetTankaN(false, false);
		}
		asCalculateBaika();
		
		// ◆企業規格委任
		$("#idAreaKikakuName_ReadOnly").hide();
		$("#idAreaKikakuKanaName_ReadOnly").hide();
		$("#idAreaKikakuName_Editable").show();
		$("#idAreaKikakuKanaName_Editable").show();
		$("#idAreaKikakuName_ReadOnly").text("");
		$("#idAreaKikakuKanaName_ReadOnly").text("");
		$("#hidKikakuName").val("");
		$("#hidKikakuKanaName").val("");
		$("#txtKikakuName").removeAttr("disabled");
		$("#txtKikakuKanaName").removeAttr("disabled");

		
		//初期値の指定があれば設定する（大分類が未設定の場合のみ）
		<%if apintOpenKbn <> P_CON_OPEN_KBN_ICHIRAN Then%>
		if ($("#idDaiBunruiSelector").length == 1) {
		    if ($("#hidDaiBunruiCd").val() == 0 || $("#hidCopyInitialDisp").val() =="false"){
		        if (xInputKbn_Daibunrui != "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>" && $("#hidRegistRule_DaibunruiInputControlDefaultKubun").val() == "<%=P_CON_SHOKUZAI_REGIST_RULE_DEFAULT_EXIST %>" ) {
                    if (xInputKbn_Chubunrui != "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>" && $("#hidRegistRule_ChubunruiInputControlDefaultKubun").val() == "<%=P_CON_SHOKUZAI_REGIST_RULE_DEFAULT_EXIST %>" ) {
                        ag_idChuBunruiSelector_SetValue = $("#hidRegistRule_ChubunruiInputControlDefaultValue").val();
                        ag_idChuBunruiSelector_InitFlag = true;
                    }
                    ag_idDaiBunruiSelector_SetValue = $("#hidRegistRule_DaibunruiInputControlDefaultValue").val();   
	                ag_idDaiBunruiSelector_InitFlag = true;
	                cfLoadSelect_idDaiBunruiSelector();
		        }else{
		            ag_idDaiBunruiSelector_SetValue = 0;   
	                ag_idDaiBunruiSelector_InitFlag = false;
	                cfLoadSelect_idDaiBunruiSelector();
	            }
		    }
		}
		
		//◆中分類セレクトの初期値設定
		if ($("#idChuBunruiSelector").length == 1) {
		    if ($("#hidChuBunruiCd").val() == 0){		        
		        if (xInputKbn_Chubunrui != "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>" && $("#hidRegistRule_ChubunruiInputControlDefaultKubun").val() == "<%=P_CON_SHOKUZAI_REGIST_RULE_DEFAULT_EXIST %>" ) {
                    asSetChubunrui();
	            }
	        }
	    }
		<%End If %>
		
	    
        //◆企業セレクトに関数を再び紐づける
        $("#selKigyoCd").bind("change",cfLoadSelect_selHaisouPatternCd);
	    $("#selKigyoCd").bind("change",asOnChangeKigyo);
	    
	    //複写時の大分類ﾘﾛｰﾄﾞﾌﾗｸﾞをセット
	    $("#hidCopyInitialDisp").val('false');
	    
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idRuleInfomation").html(text);
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

function asSetChubunrui(){
//中分類セレクタを登録ルールの初期値でセットする
    var xDaibunruiLoaded = true;
    var xChubunruiLoaded = true;
    //大分類セレクタの読み込み待ち
    if ($("#idDaiBunruiSelector").length==1){
        if ($("#idDaiBunruiSelector").attr("disabled")){
            xDaibunruiLoaded = false;
	    }
	}
	//中分類セレクタの読み込み待ち
	if ($("#idChuBunruiSelector").attr("disabled")){
        xChubunruiLoaded = false;
	}
	
    if (!xDaibunruiLoaded || !xChubunruiLoaded) {
        setTimeout('asSetChubunrui()',100);
	    return;
    }
    
    
    $("#idChuBunruiSelector").val($("#hidRegistRule_ChubunruiInputControlDefaultValue").val());   
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeGyoshaShokuzai()
'*  機能概要    : 業者食材変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOnChangeGyoshaShokuzaiNm() {
//業者食材名称変更時
	if ($("#txtGyoshaShokuzaiName").val() != "") {
	    if (!afValidate_Action_ByKey("GyoshaShokuzaiName")) { return false; }
	}

    if ($("#hidRegistRule_KigyoShokuzaiNameInputControl").val() != "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>" && $("#txtKigyoShokuzaiName").val() =="" ){
        $("#txtKigyoShokuzaiName").val($("#txtGyoshaShokuzaiName").val());
    }
}
function asOnChangeGyoshaShokuzaiKanaNm() {
//業者食材ｶﾅ名称変更時
	if ($("#txtGyoshaShokuzaiKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("GyoshaShokuzaiKanaName")) { return false; }
	}

    if ($("#hidRegistRule_KigyoShokuzaiKanaNameInputControl").val() != "<%=P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED %>" && $("#txtKigyoShokuzaiKanaName").val() =="" ){
        $("#txtKigyoShokuzaiKanaName").val($("#txtGyoshaShokuzaiKanaName").val());
    }
}
//▼商品情報画面からの値受け取り時使用関数（処理内容はasOnChangeGyoshaShokuzaiと同じ）▼
//企業食材名称が未入力の際、業者食材名称を設定
function asDataMove1()
{
	if ((document.frmKakunin.txtKSyokuzaiNm.value == "") || (document.frmKakunin.txtKSyokuzaiNm.value == null))
		document.frmKakunin.txtKSyokuzaiNm.value = document.frmKakunin.txtGSyokuzaiNm.value	;
}
//企業食材カナ名称が未入力の際、業者食材カナ名称を設定
function asDataMove2()
{
	if ((document.frmKakunin.txtKSyokuzaiNmk.value == "") || (document.frmKakunin.txtKSyokuzaiNmk.value == null))
		document.frmKakunin.txtKSyokuzaiNmk.value = document.frmKakunin.txtGSyokuzaiNmk.value	;
}
<%
'************************************************************************
'*  JS関数名    : asSetTankaN
'*  機能概要    : Ｎ価利用設定を行う
'*  引数        : vEnableTanka2 : 単価２を有効にする場合true
'*              : vEnableTanka3 : 単価３を有効にする場合true
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asSetTankaN(vEnableTanka2, vEnableTanka3) {

    
	if (vEnableTanka2) {
		$("#imgAddTanka2").hide();
		$("#imgDeleteTanka2").show();
		$("#imgReflectTanka_2").show();
		$("td.cell_tanka2 input").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka2 textarea").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka2 select").removeAttr("disabled").removeClass("txtDisabled");
	} else {
	    if ($("#selShokuchiKubun").val()!=<%=P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>){
		    //諸口区分が「諸口」の場合は単価追加ボタンを非表示
		    $("#imgAddTanka2").show();
		}
		$("#imgDeleteTanka2").hide();
		$("#imgReflectTanka_2").hide();
		$("td.cell_tanka2 input").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 textarea").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 select").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 input").val("");
		$("#txtHacchuIrisu_2").val("1.000");
		$("#txtShokuzaiBikou_2").val("");
		//--単価変更支援部のクリア
		$("#txtEdit_NewHonbuBaika_2").val("");
		$("#txtEdit_NewTenpoBaika_2").val("");
		$("#selEdit_NewTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		//--データ修正部のクリア
		$("#selOldTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selNewTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selHacchuTani_2").val($("#selHacchuTani_2>option:first").val());
		asCalculateBaika("OldHonbuBaika_2");
		asCalculateBaika("NewHonbuBaika_2");
		//--読み取り専用部のクリア
		$("#idAreaOldHonbuBaika_2_ReadOnly").text("");
		$("#idAreaOldTenpoBaika_2_ReadOnly").text("");
		$("#idAreaNewTankaBeginDate_2_ReadOnly").text("");
		$("#idAreaNewHonbuBaika_2_ReadOnly").text("");
		$("#idAreaNewTenpoBaika_2_ReadOnly").text("");
		$("#idAreaPrevOldHonbuBaika_2_ReadOnly").text("");
		$("#idAreaPrevOldTenpoBaika_2_ReadOnly").text("");
		$("#idAreaPrevNewTankaBeginDate_2_ReadOnly").text("");
		$("#idAreaPrevNewHonbuBaika_2_ReadOnly").text("");
		$("#idAreaPrevNewTenpoBaika_2_ReadOnly").text("");
		$("#idAreaHacchuTani_2_ReadOnly").text("");
		$("#idAreaHacchuIrisu_2_ReadOnly").text("");
		$("#idAreaShokuzaiBikou_2_ReadOnly").text("");
	}
	if (vEnableTanka2 || vEnableTanka3) {
		$("td.cell_tanka2").show();
	} else {
		$("td.cell_tanka2").hide();
	}
	if (vEnableTanka3) {
		$("#imgAddTanka3").hide();
		$("#imgDeleteTanka3").show();
		$("td.cell_tanka3").show();
		$("td.cell_tanka3 input").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka3 textarea").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka3 select").removeAttr("disabled").removeClass("txtDisabled");
	} else {
		$("#imgAddTanka3").show();
		$("#imgDeleteTanka3").hide();
		$("td.cell_tanka3").hide();
		$("td.cell_tanka3 input").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 textarea").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 select").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 input").val("");
		$("#txtHacchuIrisu_3").val("1.000");
		$("#txtShokuzaiBikou_3").val("");
		//--単価変更支援部のクリア
		$("#txtEdit_NewHonbuBaika_3").val("");
		$("#txtEdit_NewTenpoBaika_3").val("");
		$("#selEdit_NewTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		//--データ修正部のクリア
		$("#selOldTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selNewTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selHacchuTani_3").val($("#selHacchuTani_3>option:first").val());
		asCalculateBaika("OldHonbuBaika_3");
		asCalculateBaika("NewHonbuBaika_3");
		//--読み取り専用部のクリア
		$("#idAreaOldHonbuBaika_3_ReadOnly").text("");
		$("#idAreaOldTenpoBaika_3_ReadOnly").text("");
		$("#idAreaNewTankaBeginDate_3_ReadOnly").text("");
		$("#idAreaNewHonbuBaika_3_ReadOnly").text("");
		$("#idAreaNewTenpoBaika_3_ReadOnly").text("");
		$("#idAreaPrevOldHonbuBaika_3_ReadOnly").text("");
		$("#idAreaPrevOldTenpoBaika_3_ReadOnly").text("");
		$("#idAreaPrevNewTankaBeginDate_3_ReadOnly").text("");
		$("#idAreaPrevNewHonbuBaika_3_ReadOnly").text("");
		$("#idAreaPrevNewTenpoBaika_3_ReadOnly").text("");
		$("#idAreaHacchuTani_3_ReadOnly").text("");
		$("#idAreaHacchuIrisu_3_ReadOnly").text("");
		$("#idAreaShokuzaiBikou_3_ReadOnly").text("");
	}
	
	<% If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then %>
	if (vEnableTanka3) {
		<% If apintReadOnly = 0 Then %>
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_3 %>");
		$("#TankaChangeCommon").attr("colSpan", "7");
		<% Else %>
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_3 %>");
		<% End If %>
	} else {
		if (vEnableTanka2) {
			<% If apintReadOnly = 0 Then %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_2 %>");
			$("#TankaChangeCommon").attr("colSpan", "5");
			<% Else %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_2 %>");
			<% End If %>
		} else {
			<% If apintReadOnly = 0 Then %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_1 %>");
			$("#TankaChangeCommon").attr("colSpan", "3");
			<% Else %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_1 %>");
			<% End If %>
		}
	}
	<% Else %>
	if (vEnableTanka3) {
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_3 %>");
	} else {
		if (vEnableTanka2) {
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_2 %>");
		} else {
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_1 %>");
		}
	}
	<% End If %>
	$("#hidEnableTanka_2").val(vEnableTanka2 ? 1 : 0)
	$("#hidEnableTanka_3").val(vEnableTanka3 ? 1 : 0)
}
<%
'************************************************************************
'*  JS関数名    : asCalculateBaika()
'*  機能概要    : 売価計算
'*  引数        : vKey : 項目指定用キー
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asCalculateBaika(vKey) {
	if ((vKey == undefined) || (vKey == "OldHonbuBaika") || (vKey == "OldTenpoBaika") || (vKey == "OldTenpoTankaTekiyouKubun")) {
		$("#idOldTenpoBaikaResult").text(afCalculateTankaTekiyou("txtOldHonbuBaika", "txtOldTenpoBaika", "selOldTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "OldHonbuBaika_2") || (vKey == "OldTenpoBaika_2") || (vKey == "OldTenpoTankaTekiyouKubun_2")) {
		$("#idOldTenpoBaikaResult_2").text(afCalculateTankaTekiyou("txtOldHonbuBaika_2", "txtOldTenpoBaika_2", "selOldTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "OldHonbuBaika_3") || (vKey == "OldTenpoBaika_3") || (vKey == "OldTenpoTankaTekiyouKubun_3")) {
		$("#idOldTenpoBaikaResult_3").text(afCalculateTankaTekiyou("txtOldHonbuBaika_3", "txtOldTenpoBaika_3", "selOldTenpoTankaTekiyouKubun_3"));
	}
	
	if ((vKey == undefined) || (vKey == "NewHonbuBaika") || (vKey == "NewTenpoBaika") || (vKey == "NewTenpoTankaTekiyouKubun")) {
		$("#idNewTenpoBaikaResult").text(afCalculateTankaTekiyou("txtNewHonbuBaika", "txtNewTenpoBaika", "selNewTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "NewHonbuBaika_2") || (vKey == "NewTenpoBaika_2") || (vKey == "NewTenpoTankaTekiyouKubun_2")) {
		$("#idNewTenpoBaikaResult_2").text(afCalculateTankaTekiyou("txtNewHonbuBaika_2", "txtNewTenpoBaika_2", "selNewTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "NewHonbuBaika_3") || (vKey == "NewTenpoBaika_3") || (vKey == "NewTenpoTankaTekiyouKubun_3")) {
		$("#idNewTenpoBaikaResult_3").text(afCalculateTankaTekiyou("txtNewHonbuBaika_3", "txtNewTenpoBaika_3", "selNewTenpoTankaTekiyouKubun_3"));
	}
	
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika") || (vKey == "Edit_NewTenpoBaika")) {
		$("#idEdit_NewTenpoBaikaResult").text(afCalculateTankaTekiyou("txtEdit_NewHonbuBaika", "txtEdit_NewTenpoBaika", "selEdit_NewTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika_2") || (vKey == "Edit_NewTenpoBaika_2")) {
		$("#idEdit_NewTenpoBaikaResult_2").text(afCalculateTankaTekiyou("txtEdit_NewHonbuBaika_2", "txtEdit_NewTenpoBaika_2", "selEdit_NewTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika_3") || (vKey == "Edit_NewTenpoBaika_3")) {
		$("#idEdit_NewTenpoBaikaResult_3").text(afCalculateTankaTekiyou("txtEdit_NewHonbuBaika_3", "txtEdit_NewTenpoBaika_3", "selEdit_NewTenpoTankaTekiyouKubun_3"));
	}
}
<%
'************************************************************************
'*  JS関数名    : asOverWriteTenpoTanka()
'*  機能概要    : 店舗単価上書き処理
'*  引数        : vObj : アクション起点オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOverWriteTenpoTanka(vObj) {
	var xIdTenpoBaika;
	var xIdTekiyouKubun;
	switch (vObj.id) {
	case "txtOldHonbuBaika":
		xIdTenpoBaika = "txtOldTenpoBaika";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun";
		break;
	case "txtOldHonbuBaika_2":
		xIdTenpoBaika = "txtOldTenpoBaika_2";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2";
		break;
	case "txtOldHonbuBaika_3":
		xIdTenpoBaika = "txtOldTenpoBaika_3";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3";
		break;
	case "txtNewHonbuBaika":
		xIdTenpoBaika = "txtNewTenpoBaika";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun";
		break;
	case "txtNewHonbuBaika_2":
		xIdTenpoBaika = "txtNewTenpoBaika_2";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2";
		break;
	case "txtNewHonbuBaika_3":
		xIdTenpoBaika = "txtNewTenpoBaika_3";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3";
		break;
	}
	if ($("#hidForceReflectTenpoTankaKubun").val() == "1") {
		$("#" + xIdTenpoBaika).val(vObj.value);
		$("#" + xIdTekiyouKubun).val("<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>");
	} else {
		if ($("#" + xIdTekiyouKubun).val() == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>") {
			if ($("#" + xIdTenpoBaika).val() == "" || $("#" + xIdTenpoBaika).val() - 0 == 0) {
				$("#" + xIdTenpoBaika).val(vObj.value);
			}
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : afCalculateTankaTekiyou()
'*  機能概要    : 金額計算処理
'*  引数        : vIdBaseKingaku       : 基準金額項目のID
'*              : vIdValue             : 指定値項目のID
'*              : vIdTankaTekiyouKubun : 単価適用区分項目のID
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function afCalculateTankaTekiyou(vIdBaseKingaku, vIdValue, vIdTankaTekiyouKubun) {
	var xBaseKingaku = $("#" + vIdBaseKingaku).val() - 0;
	var xValue = $("#" + vIdValue).val() - 0;
	var xTankaTekiyouKubun = $("#" + vIdTankaTekiyouKubun).val() - 0;
	return afCalculateTankaTekiyouValue(xBaseKingaku, xValue, xTankaTekiyouKubun);
}
function afCalculateTankaTekiyouValue(xBaseKingaku, xValue, xTankaTekiyouKubun) {
	var xKingaku = 0;
	switch(xTankaTekiyouKubun) {
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>:
		xKingaku = xBaseKingaku * (100 + xValue) / 100;
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>:
		xKingaku = xBaseKingaku + xValue;
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>:
		xKingaku = xValue;
		break;
	}
	var xResult = cfNumericToCommaString(xKingaku, 2);
	if (xResult == "NaN") {
		xResult = "0";
	}
	return xResult;
}

<%
'************************************************************************
'*  JS関数名    : asReflectTanka()
'*  機能概要    : 単価変更反映処理
'*  引数        : vName : ボタン名称（"imgReflectTanka" or "imgReflectTanka_1" or "imgReflectTanka_2" or "imgReflectTanka_3"）
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asReflectTanka(vName) {
	var xSuf;
	switch (vName) {
	case "imgReflectTanka":
	case "imgReflectTanka_1":
		xSuf = ""
		break;
	case "imgReflectTanka_2":
		xSuf = "_2"
		break;
	case "imgReflectTanka_3":
		xSuf = "_3"
		break;
	}
	<%'入力チェック%>
	if (!afValidate_Action_ByKey("Edit_NewTankaBeginDate")) { return; }
	if (!afValidate_Action_ByKey("Edit_NewHonbuBaika" + xSuf)) { return; }
	if (!afValidate_Action_ByKey("Edit_NewTenpoBaika" + xSuf)) { return; }
	
	if ($("#hidReflectTanka" + xSuf).val() == 0) {

	    <%'～～旧売価に設定%>
        if ($("#hidNewTankaBeginDate_Before").val() != "<%=P_CON_DATE_ALL_9%>") {
		    $("#txtOldHonbuBaika" + xSuf).val($("#txtNewHonbuBaika" + xSuf).val());
		    $("#txtOldTenpoBaika" + xSuf).val($("#txtNewTenpoBaika" + xSuf).val());
		    $("#selOldTenpoTankaTekiyouKubun" + xSuf).val($("#selNewTenpoTankaTekiyouKubun" + xSuf).val());
		    $("#idAreaOldHonbuBaika" + xSuf + "_ReadOnly").html($("#idAreaNewHonbuBaika" + xSuf + "_ReadOnly").html());
		    $("#idAreaOldTenpoBaika" + xSuf + "_ReadOnly").html($("#idAreaNewTenpoBaika" + xSuf + "_ReadOnly").html());
	    }
	}
	
	<%'～～新売価に設定%>
    $("#txtNewTankaBeginDate_Y").val($("#txtEdit_NewTankaBeginDate_Y").val());
	$("#selNewTankaBeginDate_M").val($("#selEdit_NewTankaBeginDate_M").val());
	$("#selNewTankaBeginDate_D").val($("#selEdit_NewTankaBeginDate_D").val());
	$("#txtNewHonbuBaika" + xSuf).val($("#txtEdit_NewHonbuBaika" + xSuf).val());
	$("#txtNewTenpoBaika" + xSuf).val($("#txtEdit_NewTenpoBaika" + xSuf).val());
	$("#selNewTenpoTankaTekiyouKubun" + xSuf).val($("#selEdit_NewTenpoTankaTekiyouKubun" + xSuf).val());
	$("#idAreaNewTankaBeginDate_ReadOnly").html(afGetDateByKey("NewTankaBeginDate"));
	
	$("#idAreaNewHonbuBaika" + xSuf + "_ReadOnly").html(cfNumericToCommaString($("#txtEdit_NewHonbuBaika" + xSuf).val() - 0, 2));
	$("#idAreaNewTenpoBaika" + xSuf + "_ReadOnly").html(afGetTenpoBaikaReadOnlyById("txtEdit_NewHonbuBaika" + xSuf, "txtEdit_NewTenpoBaika" + xSuf, "selEdit_NewTenpoTankaTekiyouKubun" + xSuf));
	
	<%'フラグ立てる%>
	$("#hidReflectTanka" + xSuf).val(1);
	
	<%'再初期化%>

	$("#txtEdit_NewHonbuBaika" + xSuf).val("");
	$("#txtEdit_NewTenpoBaika" + xSuf).val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun" + xSuf).val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	asCalculateBaika();
    asChangeWeekDayName("NewTankaBeginDate");
	asChangeWeekDayName("Edit_NewTankaBeginDate");
	
}
function afGetDateByKey(vKey) {
	return $("#txt" + vKey + "_Y").val() + "/" + $("#sel" + vKey + "_M").val() + "/" + $("#sel" + vKey + "_D").val();
}
function afFormatDateString(vDate) {
//"9999/99/99"を""に編集
    if (vDate == "9999/99/99"){
        return "";
    }else{
        return vDate;
    }
}
function afGetTenpoBaikaReadOnlyById(vIdHonbu, vIdKeyTenpo, vIdTekiyou) {
	var xTenpoBaika = cfNumericToCommaString($("#" + vIdKeyTenpo).val() - 0, 2)
	var xTenpoBaikaResult = afCalculateTankaTekiyou(vIdHonbu, vIdKeyTenpo, vIdTekiyou);
	var xTankaTekiyouKubunName;
	switch ($("#" + vIdTekiyou).val() - 0) {
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>";
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>";
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>";
		break;
	}
	return xTenpoBaika + "（" + xTenpoBaikaResult + "）<br />（" + xTankaTekiyouKubunName + "）";
}
<%
'************************************************************************
'*  JS関数名    : asChangeShohinInfoMngKubun()
'*  機能概要    : 商品情報管理区分変更時の処理
'*  引数        : vValue : 商品情報管理区分ラジオボタンの値
'*  　　        : vConfirmFlg : 確認メッセージを表示するかどうか
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asChangeShohinInfoMngKubun(vValue,vConfirmFlg) {
	switch (vValue) {
	case "<% = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE %>":
	    <%If apintOpenKbn <> P_CON_OPEN_KBN_SHOHININFO Then  %>
		    $("#btnShokuzaiSelect").removeAttr("disabled");
		<%End If %>
		$("#btnDelRelation").removeAttr("disabled");
		break;
	case "<% = P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE %>":
	    if($("#idShohinInfo_ShokuzaiName").val()!='' && vConfirmFlg ){
	        //確認
	        if (!confirm("関連食材の設定を破棄します。よろしいですか？")){
	            $("#rdoShohinInfoMng_<%=P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE %>").attr("checked", "checked");
	            return;
	        }
	    }
	    //関連削除処理
	    asOnClickDelRelationButton();
	    
	    $("#idShohinInfo_ShokuzaiName").val('');
		$("#btnShokuzaiSelect").attr("disabled", "disabled");
		$("#btnDelRelation").attr("disabled", "disabled");

		break;
	}
}
<%
'************************************************************************
'*  JS関数名    : asOnClickShokuzaiSelectButton()
'*  機能概要    : 食材選択ボタン押下時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.10.10 食の安心情報に企業CDが送信不可だった不具合の修正 by末永
'************************************************************************
%>
var apWindowShohinInfo;
function asOnClickShokuzaiSelectButton() {
    if (apWindowShohinInfo != null && !apWindowShohinInfo.closed) {
		apWindowShohinInfo.close();
	}
	
	apWindowShohinInfo
	= window.open("../../../food/common_t/vbs_null.asp"
				, "WindowShohinInfo"
				, "width=1010,height=685,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	
	//ﾗｼﾞｵﾎﾞﾀﾝで企業毎選択時は企業を、全企業選択時は企業CD=0を引数として渡す
	if($("input[name='rdoRelatedShohinInfo']:checked").val()==<%=P_CON_RELATED_SHOHIN_INFO_ALL %>){
	    frmOpenShohinInfo.hidSelectKigyoCd.value = 0;
	} else {
	    frmOpenShohinInfo.hidSelectKigyoCd.value = <%=aplngKigyoCd %>;
	}
	
	frmOpenShohinInfo.submit();
	
}
<%
'************************************************************************
'*  JS関数名    : asOnClickDelRelationButton()
'*  機能概要    : 関連削除ボタン押下時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOnClickDelRelationButton() {
    //ラベルのクリア
    $("#idShohinInfo_ShokuzaiName").val('');
    //関連商品情報の削除
    $("#hidShohinName").val('');
    $("#hidMakerCd").val('');
    $("#hidMakerPCd").val('');
    $("#hidCoShohin").val('');
    $("#hidFDBFLG").val('');
    $("#hidITFCode").val('');
    
    $("input[name='rdoRelatedShohinInfo']").val([<%=P_CON_RELATED_SHOHIN_INFO_ALL %>]);
    
}
<%
'************************************************************************
'*  JS関数名    : asChangeShokuchiKubun()
'*  機能概要    : 諸口区分変更時の処理
'*  引数        : vValue : 諸口セレクトボックス選択値
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asChangeShokuchiKubun(vValue) {
	switch (vValue) {
	case "<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>":
		$("#selSoubahinKubun").removeAttr("disabled");
		if ($("#hidUseNKaKubun").val() == "True") {
		    $("#imgAddTanka2").show();
		}
		break;
	case "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>":
	    $("#selSoubahinKubun").val(<%=P_CON_SOUBAHIN_KUBUN_NORMAL %>);
		$("#selSoubahinKubun").attr("disabled", "disabled");
		if ($("#hidUseNKaKubun").val() == "True") {
		    $("#imgAddTanka2").hide();
		    if ($("#hidEnableTanka_2").val()==1 || $("#hidEnableTanka_3").val()==1){
		        if (!confirm("「諸口」を選択の場合、複数の単価を設定することはできません。表示を削除しますがよろしいですか？")){
	                //変更を元に戻す
	                if ($("#hidEnableTanka_2").val()==0){
	                    $("#imgAddTanka2").show();
	                }
	                $("#selSoubahinKubun").removeAttr("disabled");
	                $("#selShokuchiKubun").val(<%=P_CON_SHOKUCHI_KUBUN_IPPAN %>);
	                return;
	            }
	            //N価の削除
	            asSetTankaN(false, false);
	        }
	    }
		break;
	}
}
<%
'************************************************************************
'*  JS関数名    : asOpenCalendar()
'*  機能概要    : 日付変更処理（カレンダーボタン押下時）
'*  引数        : vKey         : 項目指定用キー
'*              : vTitle       : タイトル名(項目名)
'*              : vCallBackFnc : 日付選択時に実行する関数
'*              : vTop         : Topからの表示位置
'*              : vLeft        : Leftからの表示位置
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOpenCalendar(vKey, vTitle, vCallBackFnc, vTop, vLeft) {
	csSetCalender("txt" + vKey + "_Y", "sel" + vKey + "_M", "sel" + vKey + "_D", vTitle, "", vCallBackFnc, "1900", "2999", vTop, vLeft);
}
<%
'************************************************************************
'*  JS関数名    : asChangeWeekDayName()
'*  機能概要    : 日付変更による曜日処理
'*  引数        : vKey         : 項目指定用キー
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asChangeWeekDayName(vKey) {
	cfSetWeekdayName_ById("txt" + vKey + "_Y","sel" + vKey + "_M","sel" + vKey + "_D","id" + vKey + "_Weekday");
}
function asChangeUsableDateFrom() {
	asChangeWeekDayName("UsableDateFrom");
}
function asChangeUsableDateTo() {
	asChangeWeekDayName("UsableDateTo");
}
function asChangeNewTankaBeginDate() {
	asChangeWeekDayName("NewTankaBeginDate");
}

function asChangeEdit_NewTankaBeginDate() {
    if ($("#idEdit_NewTankaBeginDate_Weekday").length > 0) {
	    asChangeWeekDayName("Edit_NewTankaBeginDate");
	}
}


<%
'************************************************************************
'*  JS関数名    : afCheckInput
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 個別の処理はafValidate_Action_ByKeyを参照
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'************************************************************************
%>
//単価0円チェック用ﾌﾗｸﾞ
var xExistOldTankaZero = false;
var xExistOldTankaNotZero = false;
var xExistNewTankaZero = false;
var xExistNewTankaNotZero = false;
function afCheckInput() {
	xExistOldTankaZero = false;
 	xExistOldTankaNotZero = false;
 	xExistNewTankaZero = false;
 	xExistNewTankaNotZero = false;
    
    if (!afValidate_Action_ByKey("GyoshaShokuzaiCd")) { return false; }
    
    if ($("#hidRegistRule_IsAutoNumber").val() != "True") {
        if (!afValidate_Action_ByKey("KigyoShokuzaiCd")) { return false; }
    }
    
    if (!afValidate_Action_ByKey("GyoshaShokuzaiName")) { return false; }
    if (!afValidate_Action_ByKey("GyoshaShokuzaiKanaName")) { return false; }
    if (!afValidate_Action_ByKey("KigyoShokuzaiName")) { return false; }
    if (!afValidate_Action_ByKey("KigyoShokuzaiKanaName")) { return false; }
    if (!afValidate_Action_ByKey("KikakuName")) { return false; }
    if (!afValidate_Action_ByKey("KikakuKanaName")) { return false; }
    
    //大分類セレクト空白チェック
    if ($("#idDaiBunruiSelector").length == 1 && $("#idDaiBunruiSelector").is(":visible")) {
        if (!cfValidateSelected_ById("idDaiBunruiSelector","大分類","")){ return false; }
    }
    //自動承認の場合 Or 食材大分類入力制御＝2（必須）の場合
    if ($("#hidAutoApproveKubun").val() != <%=P_CON_AUTOAPPROVE_KUBUN_NONE %> || $("#hidRegistRule_DaibunruiInputControl").val() == <%= P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED%>){
        if (!afValidate_Action_ByKey("DaiBunruiSelector")) { return false; }
    }

    //中分類セレクト空白チェック
    if ($("#idChuBunruiSelector").length == 1 && $("#idChuBunruiSelector").is(":visible") ) {
        if (!cfValidateSelected_ById("idChuBunruiSelector","中分類","")){ return false; }
    }
    //食材中分類入力制御＝2（必須）の場合
    if ($("#hidRegistRule_ChubunruiInputControl").val() == <%= P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED%>){
        if (!afValidate_Action_ByKey("ChuBunruiSelector")) { return false; }
    }
    if (!afValidate_Action_ByKey("UsableDateFrom")) { return false; }
	if (!afValidate_Action_ByKey("UsableDateTo")) { return false; }
	
	//配送パターンセレクト空白チェック
	if ($("#selHaisouPatternCd").length == 1 && $("#selHaisouPatternCd").is(":visible") ) {
	    if (!cfValidateSelected_ById("selHaisouPatternCd","配送パターン","")){ return false; }
	}
	//配送パターン
	if (!afValidate_Action_ByKey("HaisouPatternSelector")) { return false; }
	
	//単価(1価目)
	if (!afValidate_Action_ByKey("OldHonbuBaika")) { return false; }
	if (!afValidate_Action_ByKey("OldTenpoBaika")) { return false; }
	if (!afValidate_Action_ByKey("NewTankaBeginDate")) { return false; }
	if (!afValidate_Action_ByKey("NewHonbuBaika")) { return false; }
	if (!afValidate_Action_ByKey("NewTenpoBaika")) { return false; }
	
	if ($("#hidEnableTanka_2").val() == "1") {
	    //単価(2価目)
		if (!afValidate_Action_ByKey("OldHonbuBaika_2")) { return false; }
		if (!afValidate_Action_ByKey("OldTenpoBaika_2")) { return false; }
		if (!afValidate_Action_ByKey("NewTankaBeginDate_2")) { return false; }
		if (!afValidate_Action_ByKey("NewHonbuBaika_2")) { return false; }
		if (!afValidate_Action_ByKey("NewTenpoBaika_2")) { return false; }
	}
	if ($("#hidEnableTanka_3").val() == "1") {
	    //単価(3価目)
		if (!afValidate_Action_ByKey("OldHonbuBaika_3")) { return false; }
		if (!afValidate_Action_ByKey("OldTenpoBaika_3")) { return false; }
		if (!afValidate_Action_ByKey("NewTankaBeginDate_3")) { return false; }
		if (!afValidate_Action_ByKey("NewHonbuBaika_3")) { return false; }
		if (!afValidate_Action_ByKey("NewTenpoBaika_3")) { return false; }
	}
	//単価0円チェック
	if (!afValidate_Action_ByKey("OldTankaZero")) { return false; }
	if (!afValidate_Action_ByKey("NewTankaZero")) { return false; }
	
	if (!afValidate_Action_ByKey("HacchuIrisu")) { return false; }
	if (!afValidate_Action_ByKey("ShokuzaiBikou")) { return false; }
	
	if ($("#hidEnableTanka_2").val() == "1") {
		if (!afValidate_Action_ByKey("HacchuIrisu_2")) { return false; }
		if (!afValidate_Action_ByKey("ShokuzaiBikou_2")) { return false; }
	}
	if ($("#hidEnableTanka_3").val() == "1") {
		if (!afValidate_Action_ByKey("HacchuIrisu_3")) { return false; }
		if (!afValidate_Action_ByKey("ShokuzaiBikou_3")) { return false; }
	}
	
    //単価適用区分
    if ($("#hidUseNKaKubun").val() == "True") {
        if (!afValidate_Action_ByKey("OldTenpoTankaTekiyouKubun")) { return false; }
        if (!afValidate_Action_ByKey("NewTenpoTankaTekiyouKubun")) { return false; }
    }
    
    //単価変更反映
    if ($("#hidOpenKbn").val() == "<%=P_CON_OPEN_KBN_ICHIRAN %>"){
        if (!afValidate_Action_ByKey("ReflectTanka")) { return false; }
        if ($("#hidEnableTanka_2").val() == "1") {
            if (!afValidate_Action_ByKey("ReflectTanka_2")) { return false; }
        }
        if ($("#hidEnableTanka_3").val() == "1") {
            if (!afValidate_Action_ByKey("ReflectTanka_3")) { return false; }
        }
    }
    
    

	return true;

}

<%
'************************************************************************
'*  JS関数名    : afValidate_Action_ByKey
'*  機能概要    : 入力チェック処理(項目指定)
'*  引数        : vKey : 項目指定用キー
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function afValidate_Action_ByKey(vKey) {
	var xTmp;
	var xName;
	var xId;
	var xIdYear;
	var xIdMonth;
	var xIdDate;
	var xSelector;
	var xRequired;
	var xTankatekiyouKubun;
	var xTankatekiyouKubun_2;
	var xTankatekiyouKubun_3;
	var xMessage;
	
	switch (vKey) {
	case "GyoshaShokuzaiCd":
		<%'業者食材コード：必須ﾁｪｯｸ,食材ｺｰﾄﾞﾁｪｯｸ %>
		if ($("#txtGyoshaShokuzaiCd").length == 1) {
			if (!cfValidateIsSyokuzaiCd_ById("txtGyoshaShokuzaiCd", "業者食材コード", false)) {
				return false;
			}
		}
		break;
	case "KigyoShokuzaiCd":
		<%'企業食材コード：必須ﾁｪｯｸ,食材ｺｰﾄﾞﾁｪｯｸ,桁数ﾁｪｯｸ,範囲ﾁｪｯｸ %>
		if ($("#txtKigyoShokuzaiCd").length == 1) {
			if (!cfValidateIsSyokuzaiCd_ById("txtKigyoShokuzaiCd", "企業食材コード", true)) {
				return false;
			}
			<%
			'If apintOpenKbn <> P_CON_OPEN_KBN_ICHIRAN Then
			If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
			%>
			//if ($("#hidAutoApproveKubun").val() != <%=P_CON_AUTOAPPROVE_KUBUN_NONE %> || $("#hidRegistRule_ShokuzaiCdInputControl").val() == "2") {
			if($("#imgKigyoShokuzaiCdRequired").is(':visible')){   
			    //自動承認の場合 Or 食材登録ルールで必須に設定している場合
			    if (!cfValidateIsBlank_ById("txtKigyoShokuzaiCd", "企業食材コード")) {
				    return false;
			    }
			}
			if ($("#hidRegistRule_KigyoShokuzaiCdKetaKubun").val() == "2") {
				if ($("#txtKigyoShokuzaiCd").val().length > ($("#hidRegistRule_KigyoShokuzaiCdSuffixLength").val() - 0)) {
					alert("食材登録ルール設定の桁数" + $("#hidRegistRule_KigyoShokuzaiCdLength").val() + "桁以上の値が入力されています。（※頭文字込み）");
					asFocus($("#txtKigyoShokuzaiCd"));
					return false;
				}
			}
			if ($("#hidRegistRule_CodeRangeKubun").val() == "2") {
			    if ($("#txtKigyoShokuzaiCd").val()!=""){
			        //範囲に合うように0埋めする
					var xTmpShokuzaiCd = "0000000000000" + $("#txtKigyoShokuzaiCd").val();
					xTmpShokuzaiCd = xTmpShokuzaiCd.slice(-$("#hidRegistRule_CodeRangeFrom").val().length);
				    if (xTmpShokuzaiCd < $("#hidRegistRule_CodeRangeFrom").val()
				     || xTmpShokuzaiCd > $("#hidRegistRule_CodeRangeTo").val()) {
					    alert("食材登録ルール設定の使用コード範囲外のコードが入力されています。");
					    asFocus($("#txtKigyoShokuzaiCd"));
					    return false;
				    }
				    $("#txtKigyoShokuzaiCd").val(xTmpShokuzaiCd);
				}
			}
			<%
			End If
			%>
		}
		break;
	case "GyoshaShokuzaiName":
	    <%'業者食材名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(50) %>
	    if ($("#txtGyoshaShokuzaiName").length == 1) {
			if (!cfValidateIsBlank_ById("txtGyoshaShokuzaiName", "業者食材名称")) {
			    return false;
			}
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtGyoshaShokuzaiName")){
			    return false;
			}
			if (!cfValidateZenkakuLength_ById("txtGyoshaShokuzaiName", 50)) {
				return false;
			}
		}
		break;
	case "GyoshaShokuzaiKanaName":
	    <%'業者食材ｶﾅ名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(30) %>
	    if ($("#txtGyoshaShokuzaiKanaName").length == 1) {
			if (!cfValidateIsBlank_ById("txtGyoshaShokuzaiKanaName", "業者食材ｶﾅ名称")) {
			    return false;
			}
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtGyoshaShokuzaiKanaName")){
			    return false;
			}
			if (!cfValidateHankakuLength_ById("txtGyoshaShokuzaiKanaName", 30)) {
				return false;
			}
		}
		break;
	case "KigyoShokuzaiName":
		<%'企業食材名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(50) %>
		if ($("#txtKigyoShokuzaiName").length == 1) {
		    if ($("#hidAutoApproveKubun").val() != <%=P_CON_AUTOAPPROVE_KUBUN_NONE %> || $("#hidRegistRule_KigyoShokuzaiNameInputControl").val() == "2") {
			    //自動承認の場合 Or 食材登録ルールで必須に設定している場合
			    if (!cfValidateIsBlank_ById("txtKigyoShokuzaiName", "企業食材名称")) {
				    return false;
			    }
			}
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtKigyoShokuzaiName")){
			    return false;
			}
			if (!cfValidateZenkakuLength_ById("txtKigyoShokuzaiName", 50)) {
				return false;
			}
		}
		break;
	case "KigyoShokuzaiKanaName":
		<%'企業食材ｶﾅ名称：必須ﾁｪｯｸ,半角ﾁｪｯｸ,桁数ﾁｪｯｸ(30) %>
		if ($("#txtKigyoShokuzaiKanaName").length == 1) {
		    if ($("#hidAutoApproveKubun").val() != <%=P_CON_AUTOAPPROVE_KUBUN_NONE %> || $("#hidRegistRule_KigyoShokuzaiKanaNameInputControl").val() == "2") {
			    //自動承認の場合 Or 食材登録ルールで必須に設定している場合
			    if (!cfValidateIsBlank_ById("txtKigyoShokuzaiKanaName", "企業食材ｶﾅ名称")) {
				    return false;
			    }
			}
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtKigyoShokuzaiKanaName")){
			    return false;
			}
			if (!cfValidateHankakuLength_ById("txtKigyoShokuzaiKanaName", 30)) {
				return false;
			}
		}
		break;
	case "KikakuName":
		<%'規格：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		if ($("#txtKikakuName").length == 1) {
			if ($("#hidRegistRule_KikakuInputControl").val() == "2") {
			    if (!cfValidateIsBlank_ById("txtKikakuName", "規格")) {
				    return false;
			    }
			}
			cfValidateSQL_ById("txtKikakuName");
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtKikakuName")){
			    return false;
			}
			if (!cfValidateZenkakuLength_ById("txtKikakuName", 20)) {
				return false;
			}
		}
		break;
	case "KikakuKanaName":
		<%'規格ｶﾅ名称：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		if ($("#txtKikakuKanaName").length == 1) {
			cfValidateSQL_ById("txtKikakuKanaName");
			//▼半角カンマチェック
			if (!cfValidateRejectComma_ById("txtKikakuKanaName")){
			    return false;
			}
			if (!cfValidateHankakuLength_ById("txtKikakuKanaName", 20)) {
				return false;
			}
		}
		break;
	case "DaiBunruiSelector":
		<%'大分類：必須ﾁｪｯｸ %>
		if ($("#idDaiBunruiSelector").length == 1) {
			if ($("#idDaiBunruiSelector").val() == "0") {
				alert("大分類を選択してください。");
				asFocus($("#idDaiBunruiSelector"))
				return false;
			}
		}
		break;
	case "ChuBunruiSelector":
		<%'中分類：必須ﾁｪｯｸ %>
		if ($("#idChuBunruiSelector").length == 1) {
			if ($("#idChuBunruiSelector").val() == "0") {
				alert("中分類を選択してください。");
				asFocus($("#idChuBunruiSelector"))
				return false;
			}
		}
		break;
		case "UsableDateFrom":
		<%'取扱開始日：日付ﾁｪｯｸ,範囲ﾁｪｯｸ,大小ﾁｪｯｸ %>
		if ($("#txtUsableDateFrom_Y").length == 1) {
			if ($("#txtUsableDateFrom_Y").val() != "" || $("#selUsableDateFrom_M").val() != "" || $("#selUsableDateFrom_D").val() != "") {
				if (!cfValidateIsDate_ById("txtUsableDateFrom_Y", "selUsableDateFrom_M", "selUsableDateFrom_D")) {
					return false;
				}
				xTmp = $("#txtUsableDateFrom_Y").val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#txtUsableDateFrom_Y"))
					return false;
				}
			}
		}
		break;
	case "UsableDateTo":
		<%'取扱終了日：日付ﾁｪｯｸ,範囲ﾁｪｯｸ,大小ﾁｪｯｸ %>
		if ($("#txtUsableDateTo_Y").length == 1) {
			if ($("#txtUsableDateTo_Y").val() != "" || $("#selUsableDateTo_M").val() != "" || $("#selUsableDateTo_D").val() != "") {
				if (!cfValidateIsDate_ById("txtUsableDateTo_Y", "selUsableDateTo_M", "selUsableDateTo_D")) {
					return false;
				}
				xTmp = $("#txtUsableDateTo_Y").val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#txtUsableDateTo_Y"))
					return false;
				}
				if(!cfValidateDateCompare_ById("txtUsableDateFrom_Y", "selUsableDateFrom_M", "selUsableDateFrom_D","txtUsableDateTo_Y", "selUsableDateTo_M", "selUsableDateTo_D")){
				    return false;
				}
				
			}
		}
		break;
	case "HaisouPatternSelector":
	    var xJQueryObj　= $("#selHaisouPatternCd");
	    var xTempList = $("#hidOptionalHaisouPattern").val();
	    var xHaisouPatternCd;
	    if (xJQueryObj.length == 1) {
		    xHaisouPatternCd = xJQueryObj.val();
		    var xstrCodeList = xTempList.split(",");
		    for (xIdx in xstrCodeList) {
			    if (xHaisouPatternCd == xstrCodeList[xIdx]) {
				    alert("選択の配送パターンは、追加配送パターンとして設定済みです。");
				    asFocus(xJQueryObj);
				    return false;
			    }
		    }
	    }
	case "OldHonbuBaika":
	case "OldTenpoBaika":
	case "OldHonbuBaika_2":
	case "OldTenpoBaika_2":
	case "OldHonbuBaika_3":
	case "OldTenpoBaika_3":
		<%'本部売価・店舗売価・本部売価(単価２)・店舗売価(単価２)・本部売価(単価３)・店舗売価(単価３)：必須ﾁｪｯｸ,数値ﾁｪｯｸ(7,2)・諸口要件 %>
		switch (vKey) {
		case "OldHonbuBaika":
			xName = "本部売価";
			xId = "txtOldHonbuBaika";
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   //本部売価は常に10桁でチェックするようにする
			break;
		case "OldTenpoBaika":
			xName = "店舗売価";
			xId = "txtOldTenpoBaika";
			xTankatekiyouKubun = $("#selOldTenpoTankaTekiyouKubun").val();
			break;
		case "OldHonbuBaika_2":
			xName = "本部売価(単価２)";
			xId = "txtOldHonbuBaika_2";
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "OldTenpoBaika_2":
			xName = "店舗売価(単価２)";
			xId = "txtOldTenpoBaika_2";
			xTankatekiyouKubun = $("#selOldTenpoTankaTekiyouKubun_2").val();
			break;
		case "OldHonbuBaika_3":
			xName = "本部売価(単価３)";
			xId = "txtOldHonbuBaika_3";
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "OldTenpoBaika_3":
			xName = "店舗売価(単価３)";
			xId = "txtOldTenpoBaika_3";
			xTankatekiyouKubun = $("#selOldTenpoTankaTekiyouKubun_3").val();
			break;
		}
		xSelector = "#" + xId;
		if ($(xSelector).length == 1) {
			//必須チェック
			if (!cfValidateIsBlank_ById(xId, xName)) {
				return false;
			}
			//桁数チェック
			if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
			    //店舗単価適用区分がUP率の場合は店舗単価の桁数が6桁以内
				if (!cfValidateIsNumeric2_ById(xId, 3, 2)) {
					return false;
				}
			} else {
			    if (!cfValidateIsNumeric2_ById(xId, 7, 2)) {
				    return false;
			    }
			}
			//マイナスﾁｪｯｸ
			if (!cfValidateMinus_ById(xId)) {
				return false;
			}
			if ($(xSelector).val() - 0 == 0) {
				//発注ｺﾝﾄﾛｰﾙが存在しなければ0円入力不可
		        if ($("#hidExistHacchuControl").val()=="True" || $("#selShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>"){
				    if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>"){
				        xExistOldTankaZero = true;
				    }
				}else{
				    if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>"){
				        alert(xName +'を設定してください。');
				        asFocus($(xSelector));
				        return false;
				    }
				}
				
			} else {
				xExistOldTankaNotZero = true;
				if ($("#selShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>") {
					alert("諸口の場合、単価は0を設定してください。");
					asFocus($(xSelector));
					return false;
				}
			}
			
		}
		break;
	case "NewHonbuBaika":
	case "NewTenpoBaika":
	case "NewHonbuBaika_2":
	case "NewTenpoBaika_2":
	case "NewHonbuBaika_3":
	case "NewTenpoBaika_3":
	case "Edit_NewHonbuBaika":
	case "Edit_NewHonbuBaika_2":
	case "Edit_NewHonbuBaika_3":
	case "Edit_NewTenpoBaika":
	case "Edit_NewTenpoBaika_2":
	case "Edit_NewTenpoBaika_3":
		<%'本部新売価・店舗新売価・本部新売価(単価２)・店舗新売価(単価２)・本部新売価(単価３)・店舗新売価(単価３)・新本部売価(編集用)・新店舗売価(編集用)：必須ﾁｪｯｸ,数値ﾁｪｯｸ(8,2)・諸口要件 %>
		switch (vKey) {
		case "NewHonbuBaika":
			xName = "本部新売価";
			xId = "txtNewHonbuBaika";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "NewTenpoBaika":
			xName = "店舗新売価";
			xId = "txtNewTenpoBaika";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = $("#selNewTenpoTankaTekiyouKubun").val();
			break;
		case "NewHonbuBaika_2":
			xName = "本部新売価(単価２)";
			xId = "txtNewHonbuBaika_2";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "NewTenpoBaika_2":
			xName = "店舗新売価(単価２)";
			xId = "txtNewTenpoBaika_2";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = $("#selNewTenpoTankaTekiyouKubun_2").val();
			break;
		case "NewHonbuBaika_3":
			xName = "本部新売価(単価３)";
			xId = "txtNewHonbuBaika_3";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "NewTenpoBaika_3":
			xName = "店舗新売価(単価３)";
			xId = "txtNewTenpoBaika_3";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			xTankatekiyouKubun = $("#selNewTenpoTankaTekiyouKubun_3").val();
			break;
		case "Edit_NewHonbuBaika":
			xName = "新本部売価";
			xId = "txtEdit_NewHonbuBaika";
			xRequired = true;
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "Edit_NewHonbuBaika_2":
			xName = "新本部売価(単価２)";
			xId = "txtEdit_NewHonbuBaika_2";
			xRequired = true;
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "Edit_NewHonbuBaika_3":
			xName = "新本部売価(単価３)";
			xId = "txtEdit_NewHonbuBaika_3";
			xRequired = true;
			xTankatekiyouKubun = <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>;   
			break;
		case "Edit_NewTenpoBaika":
			xName = "新店舗売価";
			xId = "txtEdit_NewTenpoBaika";
			xRequired = true;
			xTankatekiyouKubun = $("#selEdit_NewTenpoTankaTekiyouKubun").val();
			break;
		case "Edit_NewTenpoBaika_2":
			xName = "新店舗売価(単価２)";
			xId = "txtEdit_NewTenpoBaika_2";
			xRequired = true;
			xTankatekiyouKubun = $("#selEdit_NewTenpoTankaTekiyouKubun_2").val();
			break;
		case "Edit_NewTenpoBaika_3":
			xName = "新店舗売価(単価３)";
			xId = "txtEdit_NewTenpoBaika_3";
			xRequired = true;
			xTankatekiyouKubun = $("#selEdit_NewTenpoTankaTekiyouKubun_3").val();
			break;
		}
		xSelector = "#" + xId;
		if ($(xSelector).length == 1) {
			if (xRequired) {
				//必須チェック
				if (!cfValidateIsBlank_ById(xId, xName)) {
					return false;
				}
			}
			if ($(xSelector).val() != "") {
			    //桁数ﾁｪｯｸ
				if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
			        //店舗単価適用区分がUP率の場合は店舗単価の桁数が6桁以内
				    if (!cfValidateIsNumeric2_ById(xId, 3, 2)) {
					    return false;
				    }
			    } else {
			        if (!cfValidateIsNumeric2_ById(xId, 7, 2)) {
				        return false;
			        }
			    }
			    //マイナスﾁｪｯｸ
			    if (!cfValidateMinus_ById(xId)) {
				    return false;
			    }
				if ($(xSelector).val() - 0 == 0) {
				    //発注ｺﾝﾄﾛｰﾙが存在しなければ0円入力不可
		            if ($("#hidExistHacchuControl").val()=="True" || $("#selShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>" || xRequired == false){
					    if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>"){
					        xExistNewTankaZero = true;
					    }
					}else{
					    if (xTankatekiyouKubun == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>"){
					        alert(xName +'を設定してください。');
					        asFocus($(xSelector));
					        return false;
					    }
					}
				} else {
					xExistNewTankaNotZero = true;
					if ($("#selShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>") {
						alert("諸口の場合、単価は0を設定してください。");
						asFocus($(xSelector))
						return false;
					}
				}
			}
		}
		
	case "OldTankaZero":
		<%'旧売価：単価０円ﾁｪｯｸ %>
		if (xExistOldTankaZero && xExistOldTankaNotZero) {
			alert("売価の設定でいずれかの売価を０設定した場合、その他の売価項目は０以外設定できません。※旧売価情報");
			asFocus($("#txtOldHonbuBaika"))
			return false;
		}
		break;
	case "NewTankaZero":
		<%'新売価：単価０円ﾁｪｯｸ %>
		if (xExistNewTankaZero && xExistNewTankaNotZero) {
			alert("売価の設定でいずれかの売価を０設定した場合、その他の売価項目は０以外設定できません。※新売価情報");
			asFocus($("#txtNewHonbuBaika"))
			return false;
		}
		break;
	case "NewTankaBeginDate":
	case "Edit_NewTankaBeginDate":
		<%'新単価開始日：日付ﾁｪｯｸ,範囲ﾁｪｯｸ %>
		xRequired = false;
		switch (vKey) {
		case "NewTankaBeginDate":
			xName = "新単価開始日";
			xIdYear  = "txtNewTankaBeginDate_Y";
			xIdMonth = "selNewTankaBeginDate_M";
			xIdDate  = "selNewTankaBeginDate_D";
			xRequired = ( $("#txtNewHonbuBaika").val()-0 != 0 && $("#txtNewTenpoBaika").val()-0 != 0);
			if ( $("#hidEnableTanka_2").val() == 1){
			    xRequired = ( xRequired ||( $("#txtNewHonbuBaika_2").val()-0 != 0 && $("#txtNewTenpoBaika_2").val()-0 != 0));
			}
			if ( $("#hidEnableTanka_3").val() == 1){
			    xRequired = ( xRequired ||( $("#txtNewHonbuBaika_3").val()-0 != 0 && $("#txtNewTenpoBaika_3").val()-0 != 0));
			}
			break;
		case "Edit_NewTankaBeginDate":
			xName = "新単価開始日";
			xIdYear  = "txtEdit_NewTankaBeginDate_Y";
			xIdMonth = "selEdit_NewTankaBeginDate_M";
			xIdDate  = "selEdit_NewTankaBeginDate_D";
			xRequired = true;
			break;
		}
		if (!xRequired) {
			xRequired = ($("#" + xIdYear).val() != "" || $("#" + xIdMonth).val() != "" || $("#" + xIdDate).val() != "");
		}
		if ($("#" + xIdYear).length == 1) {
			//通常の日付チェック
			if (xRequired) {
				if (!cfValidateIsBlank_ById(xIdYear, xName)) {
					return false;
				}
				if (!cfValidateIsDate_ById(xIdYear, xIdMonth, xIdDate)) {
					return false;
				}
				xTmp = $("#" + xIdYear).val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#" + xIdYear))
					return false;
				}
			}
		}
		//単価変更支援時の妥当性チェック
		if(vKey == "Edit_NewTankaBeginDate"){
	        var xRegisteredDate = $("#hidNewTankaBeginDate_Before").val();    //登録済みの新単価開始日
	        	var now = new Date();
	        var yy;                 //システム日付の取得
	        if (now.getFullYear) {
		        yy = now.getFullYear();
	        } else {
		        yy = now.getYear();
		        if (yy < 1900) yy += 1900;
		        if (yy < 1950) yy += 100;
	        }
	        var mm = now.getMonth() + 1;
	        if (mm < 10) {
		        mm = "0" + mm;
	        }
	        var dd = now.getDate();
	        if (dd < 10) {
		        dd = "0" + dd;
	        } 
		    xTmp = $("#txtEdit_NewTankaBeginDate_Y").val() + "/" + $("#selEdit_NewTankaBeginDate_M").val()+ "/" + $("#selEdit_NewTankaBeginDate_D").val(); 
	        if (xRegisteredDate != "9999/99/99"){
	            if (xRegisteredDate > yy + "/" + mm + "/" + dd ){
	                alert("登録済みの新単価開始日が未来の日付で、まだ適用されていないため、単価の反映はできません。");
	                return false;
	            }
	            if (xRegisteredDate >= xTmp ){
	                alert("登録しようとしている新単価開始日は、登録済みの新単価開始日以前の日付となるため、単価の反映はできません。");
	                return false;
	            }
	        } 
		}
		break;
	case "HacchuIrisu":
	case "HacchuIrisu_2":
	case "HacchuIrisu_3":
	case "HonbuHacchuIrisu":
	    <%'発注入数・発注入数(単価２)・発注入数(単価３)：必須ﾁｪｯｸ,数値ﾁｪｯｸ(6,3) %>
	    switch (vKey) {
	    case "HacchuIrisu":
		    xName = "発注入数";
		    xId = "txtHacchuIrisu";
		    break;
	    case "HacchuIrisu_2":
		    xName = "発注入数(単価２)";
		    xId = "txtHacchuIrisu_2";
		    break;
	    case "HacchuIrisu_3":
		    xName = "発注入数(単価３)";
		    xId = "txtHacchuIrisu_3";
		    break;
	    case "HonbuHacchuIrisu":
		    xName = "発注入数";
		    xId = "txtHonbuHacchuIrisu";
		    break;
	    }
	    if ($("#" + xId).length == 1) {
		    if (!cfValidateIsBlank_ById(xId, xName)) {
			    return false;
		    }
		    if (!cfValidateIsNumeric2_ById(xId, 6, 3)) {
			    return false;
		    }
		    var $HacchuIrisu = $("#" + xId);
			if ($HacchuIrisu.val() <= 0) {
				alert(xName + "に0以下の数値は入力できません。");
				if(!$HacchuIrisu.attr("disabled")){
					asFocus($("#" + xId))
				}
				return false;
			}
	    }
	    break;
	case "ShokuzaiBikou":
	case "ShokuzaiBikou_2":
	case "ShokuzaiBikou_3":
		<%'食材備考：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		switch (vKey) {
		case "ShokuzaiBikou":
			xId = "txtShokuzaiBikou";
			break;
		case "ShokuzaiBikou_2":
			xId = "txtShokuzaiBikou_2";
			break;
		case "ShokuzaiBikou_3":
			xId = "txtShokuzaiBikou_3";
			break;
		}
		if ($("#" + xId).length == 1) {
			cfValidateSQL_ById(xId);
			if (!cfValidateZenkakuLength_ById(xId, 100)) {
				return false;
			}
		}
		break;
    case "OldTenpoTankaTekiyouKubun":
    case "NewTenpoTankaTekiyouKubun":
    //case "Edit_NewTenpoTankaTekiyouKubun":
    <%'単価適用区分一致チェック（エラーにはしない。警告のみ。） %>
        switch (vKey) {
        case "OldTenpoTankaTekiyouKubun":
            xMessage = "単価適用区分が異なりますがよろしいですか？※旧売価情報"
            xTankatekiyouKubun   = $("#selOldTenpoTankaTekiyouKubun").val();
            if ($("#hidEnableTanka_2").val() == 1) { 
                xTankatekiyouKubun_2 = $("#selOldTenpoTankaTekiyouKubun_2").val();
            }else{
                xTankatekiyouKubun_2 = xTankatekiyouKubun;
            }
            if ($("#hidEnableTanka_3").val() == 1) { 
                xTankatekiyouKubun_3 = $("#selOldTenpoTankaTekiyouKubun_3").val();
            }else{
                xTankatekiyouKubun_3 = xTankatekiyouKubun;
            }
            break;
        case "NewTenpoTankaTekiyouKubun" :
            xMessage = "単価適用区分が異なりますがよろしいですか？※新売価情報"
            xTankatekiyouKubun   = $("#selNewTenpoTankaTekiyouKubun").val();
            if ($("#hidEnableTanka_2").val() == 1) { 
                xTankatekiyouKubun_2 = $("#selNewTenpoTankaTekiyouKubun_2").val();
            }else{
                xTankatekiyouKubun_2 = xTankatekiyouKubun;
            }
            if ($("#hidEnableTanka_3").val() == 1) { 
                xTankatekiyouKubun_3 = $("#selNewTenpoTankaTekiyouKubun_3").val();
            }else{
                xTankatekiyouKubun_3 = xTankatekiyouKubun;
            }
            break;
        case "Edit_NewTenpoTankaTekiyouKubun":
            xTankatekiyouKubun   = $("#selEdit_NewTenpoTankaTekiyouKubun").val();
            if ($("#hidEnableTanka_2").val() == 1) { 
                xTankatekiyouKubun_2 = $("#selEdit_NewTenpoTankaTekiyouKubun_2").val();
            }else{
                xTankatekiyouKubun_2 = xTankatekiyouKubun;
            }
            if ($("#hidEnableTanka_3").val() == 1) { 
                xTankatekiyouKubun_3 = $("#selEdit_NewTenpoTankaTekiyouKubun_3").val();
            }else{
                xTankatekiyouKubun_3 = xTankatekiyouKubun;
            }
            break;
        }
        
        xSelector = "#sel" + vKey;
        if (!(xTankatekiyouKubun == xTankatekiyouKubun_2 && xTankatekiyouKubun == xTankatekiyouKubun_3)){
            if(!confirm(xMessage)){
                asFocus($(xSelector));
                return false;
            }
        }
        break;
	
	case "ReflectTanka":
    case "ReflectTanka_2":
    case "ReflectTanka_3":
	<%'単価変更反映済チェック（エラーにはしない。警告のみ。） %>
	    if ($("#hidModifyData").val() == 0){
	        xRequired = ($("#txtEdit_NewTankaBeginDate_Y").val() != "" || $("#selEdit_NewTankaBeginDate_M").val() != "" || $("#selEdit_NewTankaBeginDate_D").val() != "");
	        switch (vKey) {
	        case "ReflectTanka":
	            xRequired = xRequired && ( $("#txtEdit_NewHonbuBaika").val() != "" || $("#txtEdit_NewTenpoBaika").val() != "" )
	            xMessage = "単価変更反映されていませんがよろしいですか（単価１）？\n";
	            break;
	        case "ReflectTanka_2":
	            xRequired = xRequired && ( $("#txtEdit_NewHonbuBaika_2").val() != "" || $("#txtEdit_NewTenpoBaika_2").val() != "" )
	            xMessage = "単価変更反映されていませんがよろしいですか（単価２）？\n";
	            break;
	        case "ReflectTanka_3":
	            xRequired = xRequired && ( $("#txtEdit_NewHonbuBaika_3").val() != "" || $("#txtEdit_NewTenpoBaika_3").val() != "" )
	            xMessage = "単価変更反映されていませんがよろしいですか（単価３）？\n";
	            break;
	        }
	        xMessage = xMessage + "単価変更を反映させるためには、「キャンセル」を押し、\n"
	        xMessage = xMessage + "食材単価変更支援の「単価変更反映」ボタンを押してください。";
	        if (xRequired){
	            if(!confirm(xMessage)){
                    return false;
                }
            }
            break;
        }
	
	}
	return true;
}

<%
'************************************************************************
'*  JS関数名    : asFocus
'*  機能概要    : フォーカス設定用
'*  引数        : xJQueryObj:jQueryオブジェクト
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asFocus(xJQueryObj) {
	<% If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then %>
	setTimeout(function(){xJQueryObj.focus();}, 600);
	<% Else %>
	xJQueryObj.focus();
	<% End If %>
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeHaisouPatternCd
'*  機能概要    : 仕入先配送パターン変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOnChangeHaisouPatternCd() {
	if ($("#selHaisouPatternCd > option").length > 1 && $("#hidExistHacchuControl").val()=="True") {
		$("#trOptionalHaisouPattern").show();
	} else {
		$("#trOptionalHaisouPattern").hide();
	}
}
<%
'************************************************************************
'*  JS関数名    : asOpenPopupOptionalHaisouPatternLayer()
'*  機能概要    : 追加配送パターン設定レイヤ画面画面表示処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOpenPopupOptionalHaisouPatternLayer() {
	<%'明細Divをクリア %>
	$("#idOptionalHaisouPatternLayerMeisai").html("");
	$("#idOptionalHaisouPatternLayer").hide();
	<%'ajaxWait画像を表示 %>
	afAjaxWaitShow();
	<%'Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, strBtnName                : "imgAddOptionalHaisouPattern"
	    , lngKigyoCd                : $("#selKigyoCd").val()
	    , lngShokuzaiId             : "<% = aplngShokuzaiId %>"
		, intHaisouPatternCd        : $("#selHaisouPatternCd").val()
		, strOptionalHaisouPattern  : $("#hidOptionalHaisouPattern").val()
	}
	asDebugShowMap(xDataMap, "asOpenPopupOptionalHaisouPatternLayer");
	$("#idOptionalHaisouPatternLayerMeisai").load
		(  "../tmf490/optionalHaisouPattern_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupOptionalHaisouPatternLayer_CallBack(text, status);}
		);
}
function asOpenPopupOptionalHaisouPatternLayer_CallBack(text, status) {
	<%'セッション切れチェック%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%'処理結果確認%>
	if (status == "success") {
		<%'レイヤーを表示%>
		afShowLayer("idOptionalHaisouPatternLayer");
	} else {
		<%'ajaxエラー%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をHTML表示%>
		$("#idOptionalHaisouPatternLayerMeisai").html(text);
		$("#idOptionalHaisouPatternLayerMeisai").show();
		afShowLayer("idOptionalHaisouPatternLayer");
		<%End If%>
	}
	<%'ajaxWait画面非表示化%>
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asSaveOptionalHaisouPattern()
'*  機能概要    : 追加配送パターン設定の一時保存処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asSaveOptionalHaisouPattern() {
	//◆入力チェック
	var xCount = 0;
	var xstrCheckCodeList = new Array();
	var xstrCheckNameList = new Array();
	var xstrDeletedCodeList = new Array();
	$("input.chkHaisouPattern_Flg:checked").each(function() {
		xstrCheckCodeList.push($("#hidHaisouPatternCode_" + $(this).val()).val());
		xstrCheckNameList.push($("#hidHaisouPatternName_" + $(this).val()).val());
		xCount++;
	});


	if (xCount > 4) {
		alert("追加配送パターンの選択は４つまでです。");
		return;
	}
	
	//◆保存処理
	$("#hidOptionalHaisouPattern").val(xstrCheckCodeList.join());
	$("#idOptionalHaisouPattern").text(xstrCheckNameList.join());
	
	//◆画面表示制御
	$(window).scrollTop(0);
	$("#idOptionalHaisouPatternLayer_MeisaiTbl").hide();
	$("#idOptionalHaisouPatternLayer_MeisaiMessage").show();
	
}


<%
'************************************************************************
'*  JS関数名    : asOnUnload()
'*  機能概要    : アンロード時処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
%>
function asOnUnload() {
	if (apWindowShohinInfo != null && !apWindowShohinInfo.closed) {
		apWindowShohinInfo.close();
	}
}

<%
'************************************************************************
'*	JS関数名    : asOnBlurKigyoShokuzaiName
'*	機能概要    : 企業食材名称変更時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14.5.30 入力チェックの追加 by 佐藤
'************************************************************************
%>
function asOnBlurKigyoShokuzaiName() {
	if ($("#txtKigyoShokuzaiName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurKigyoShokuzaiKanaName
'*	機能概要    : 企業食材ｶﾅ名称変更時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    :Rev 14.5.30 入力チェックの追加 by 佐藤
'************************************************************************
%>
function asOnBlurKigyoShokuzaiKanaName() {
	if ($("#txtKigyoShokuzaiKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("KigyoShokuzaiKanaName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurKikakuName
'*	機能概要    : 規格フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurKikakuName() {
	if ($("#txtKikakuName").val() != "") {
	    if (!afValidate_Action_ByKey("KikakuName")) { return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asOnBlurKikakuKanaName
'*	機能概要    : 規格ｶﾅ名称フォーカス遷移時の処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.30 フォーカス遷移時に入力チェック追加 by 佐藤
'************************************************************************
%>
function asOnBlurKikakuKanaName() {
	if ($("#txtKikakuKanaName").val() != "") {
	    if (!afValidate_Action_ByKey("KikakuKanaName")) { return false; }
	}
}

// -->
</script>
<%
End Sub
%>
