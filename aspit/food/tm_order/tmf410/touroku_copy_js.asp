<!-- touroku_copy_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_TourokuCopy()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TourokuCopy() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 複写登録画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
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
		    case "img_StepPrev":        //『前のステップへ戻る』（ステップ表示）
		        asBack_PreviousStep();
		        break;
		    case "imgSiireSettingLayer":	// 『設定表示』（仕入先別設定）		       
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				// 設定表示				
				var xMaxCount = 15 //初期表示件数
				var xHacchuCDFrom = $("#hidCopySourceHBCode").val();
				var xTenpoCDFrom = $("#hidCopySourcecolumnCD").val();
				asOpenPopupSiireSettingLayer(xHacchuCDFrom,xTenpoCDFrom,0,0,0,0,xMaxCount,0);				
				break;
			case "imgBumonSettingLayer":	// 『設定表示』（部門別設定）		       
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 設定表示				
				var xMaxCount = 15 //初期表示件数
				var xHacchuCDFrom = $("#hidCopySourceHBCode").val();
				var xTenpoCDFrom = $("#hidCopySourcecolumnCD").val();				
				asOpenPopupBumonSettingLayer(xHacchuCDFrom,xTenpoCDFrom,0,0,0,0,xMaxCount,0);
				break;
		    case "imgCmdSettei_OBCtrl_Shiire":	// 『設定表示』（OB設定）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				// 設定表示				
				var xMaxCount = 15 //初期表示件数
				asOpenPopupSetteiLayer_CopyTouroku(0,0,xMaxCount,<%=P_CON_COPY_LAYER_SOURCE_DATA %>,<%=P_CON_NO_SELECT %>,<%=P_CON_NO_SELECT %>);
				break;
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput_Kensaku() == false) {break;};
				if (asCheckInput_Kensaku_CopyTouroku() == false) {break;};
				
				// クッキー値保存				
				asSetCookie_CopyTouroku();
				
				// 検索実行				
				var xMaxCount = $("#sel_MaxCount" ).val();
				asCopyTourokuSearch(0,0,xMaxCount);
				break;
			case "imgCmdCopyCancel":	// 『複写中止』（コマンド）
				//複写中止確認
				if (!confirm("初期画面に戻ります。よろしいですか?")) {break;};
				// 処理モードをセット
				$("#hidTourokuCopyResult").val( "<%= P_CON_COPY_TOUROKU_CANCEL%>" );
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				frmReload.submit();
				break;
			case "imgCmdCheck":	// 『確認』（コマンド）
				
				// 入力内容をチェック
	            if (asCheckInput_CopyTouroku() == false) {break;};
				
				// 確認				
				var xMaxCount = $("#sel_MaxCount" ).val();
				asCopyTourokuSearch_check(0,0,xMaxCount,<%=P_CON_COPYTOUROKU_KAKUNIN %>);
				break;
			case "imgCmdUpdate":	// 『更新』（コマンド）
			    //更新確認
				if (!confirm("<%=MSG_COMF005 %>")) {break;}; 
				asCopyTouroku_Touroku();
			    break;
			case "imgReset":	//『入力リセット』（ボタン）
				if (confirm(MSG_COMF016)) {
					afReset();
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	
	// ステップ画像の表示制御
	$("img[name=imgStep1_on]").css("display", "block");
	$("img[name=imgStep2_off]").css("display", "block");
	$("img[name=imgStep3_off]").css("display", "block");
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdCopyCancel]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//曜日の取得
	afGetYoubi();
		
	<%if apstrwkComType = CON_HONBU Then %>
	//業態セレクトの表示設定
	  asDispSelectbox("<%=apintDefaultHBTanni%>");
	<%End if %>
	
	//発注分類指定テキストボックスの表示制御
	asChangeHacchuBunruiTextbox("<%=P_CON_INPUT_SHITEI_VALUE %>");
	
	//検索項目の非活性化
	asCtrlDisableItem(0);
	
	//使用期間・ラベルの設定
	$(".Shiteibi_Lbl").html($("#hidShiteibi").val());
	
	
	
	//●発注分類設定単位変更時の処理
	$(".HacchuBunruiTanni").live("change", function(){
	    asDispSelectbox($("*[name=rdoHacchuBunruiTanni]:checked").val());
	    asUnitChange($("*[name=rdoHacchuBunruiTanni]:checked").val());
	})
	
	//●登録状況変更時の処理
	$("#chkCopyTouroku_Koushin").live("change", function(){
	    if ($("*[name=chkCopyTouroku_Koushin]:checked").val()==1){
	        asCtrlDisableItem(1);
	    } else {
	       asCtrlDisableItem(0);
	    } 
	})
	
	//●使用期間・日付変更時の処理
	$(".Shiteibi").live("change", function(){
	    afSetShiteibiLbl();
	})
	
	//●発注分類コード・ラジオボタン変更時の処理
	$(".rdo_HB_CDShitei").live("change", function(){
	    asChangeHacchuBunruiTextbox($("*[name=rdoHBShitei]:checked").val());
	})
	
	//●全選択ボタン押下時処理
	    $("#imgCopyTouroku_SelectAll").live("click", function(){
		    asClickAll_Select_Cancel(1);
	    })
	    
	//●全選択解除ボタン押下時処理
	$("#imgCopyTouroku_SelectAll_Cancel").live("click", function(){
	    asClickAll_Select_Cancel(0);
	})
	
	//●明細・チェックボックス変更時の処理
	$(".InputCheckbox").live("change", function(){
	    var J_CON_CHECKBOX_IDX  = 19 //チェックボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_CHECKBOX_IDX);	//インデックスを切り出し

		$("#hidChangeFlg"+index).val(1);    //変更フラグを1:Trueにする
	})
	
	//●明細・新規登録用入力項目変更時の処理
	$(".TourokuForm").live("change", function(){
	    var J_CON_FORM_IDX  = 31 //テキストボックスまたはチェックボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_FORM_IDX);	//インデックスを切り出し
        
        if ($(this).attr("id")=="idtxtHacchuBunruiCD_CopyTouroku"+index || $(this).attr("id")=="idtxtHacchuBunruiNM_CopyTouroku"+index){
            //発注分類コードまたは発注分類名称を変更した場合
            if($(this).val()!=''){
                //空白でない場合
                $("#idchkCopyTarget_Flg"+index).attr("checked",true);    //複写対象フラグをチェックする
            }
        }else{
            $("#idchkCopyTarget_Flg"+index).attr("checked",true);    //複写対象フラグをチェックする
        }
		$("#hidChangeFlg"+index).val(1);    //変更フラグを1:Trueにする
	})
	
	//●明細・ページ移動ボタン部セレクトボックス変更時の処理
	//表示件数セレクトボックス
    $("#selMeisai_MaxCount").live("change",function(){
 	    asChange_MaxCount(this.value);
 	})
    //ページ数選択セレクトボックス
    $("#selMeisai_Page").live("change",function(){
 	    asPageMove_CopyTourokuMeisai(this);
 	})
 	
 	//●複写元の色変更（最初から色付き設定）
 	asColorChange("chkCopy_Name");
 	asColorChange("chkCopy_Kikan");
 	asColorChange("chkCopy_GyomuKbn");
 	
 	//複写先が業態の場合に複写対象外をチェックOFF、表示色も色無し        
 	if($("*[name=rdoHacchuBunruiTanni]:checked").val() == 1){
 	    asColorChange("chkCopy_DispCtrl");
        asColorChange("chkCopy_OBCtrlShiire");
        asColorChange("chkCopy_OBCtrlTenpo"); 
    }else{       
        $(".Class_TenpoSelect").attr("checked", false);
    }
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asUnitChange
'*	機能概要    : 店舗セレクトの表示切替
'*	引数        : 0:店舗セレクト非表示　0以外:店舗セレクト表示
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'*  更新履歴    : Rev 14.7.1 複写対象制御変更 by福岡
'************************************************************************
%>
function asUnitChange(vFlg) {
	
	if (vFlg == 0){	    
	    //複写対象で非表示になるものを全てチェックOFF、表示色も複写対象外に変更
        $(".Class_TenpoSelect").attr("checked", false);
        //表示色変更
        asColorChange("chkCopy_DispCtrl");
        asColorChange("chkCopy_OBCtrlShiire");
        asColorChange("chkCopy_OBCtrlTenpo");
    }
// Add -S- Rev 14.7.1
    else{
        $("#chkCopy_DispCtrl").attr("checked", true);
        $("#chkCopy_OBCtrlShiire").attr("checked", true);
        $("#chkCopy_OBCtrlTenpo").attr("checked", true);
        //表示色変更
        asColorChange("chkCopy_DispCtrl");
        asColorChange("chkCopy_OBCtrlShiire");
        asColorChange("chkCopy_OBCtrlTenpo");
    }
// Add -E- Rev 14.7.1
}

<%
'************************************************************************
'*	JS関数名    : asOpenBefore
'*	機能概要    : 複写先の設定画面表示前処理
'*	引数        : jHacchuCD_T     （複写元）発注分類コード
'*	　　        : jTenpoCD_T      （複写元）業態/店舗コード
'*	            : jMode            0…仕入先別設定表示　1…部門別設定表示
'*	備考        : 無し
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asOpenBefore(jHacchuCD_T,jColumnCD_T,jMode) {

    var xHacchuCD_F;    //（複写元）発注分類コード
    var xColumnCD_F;    //（複写元）業態/店舗コード
    var xMaxCount;      // 表示件数
    var xMode;          // 0...複写元表示 1...複写先表示)
	
	xMaxCount   = 15;		
    xHaxxhuCD_F = $("#hidCopySourceHBCode").val();
    xColumnCD_F = $("#hidCopySourcecolumnCD").val();

    switch(jMode){
    case 0: //仕入先別設定レイヤーを表示
        asOpenPopupSiireSettingLayer(xHaxxhuCD_F,xColumnCD_F,jHacchuCD_T,jColumnCD_T,0,0,xMaxCount,1);
        break;
    case 1: //部門別設定レイヤーを表示
        asOpenPopupBumonSettingLayer(xHaxxhuCD_F,xColumnCD_F,jHacchuCD_T,jColumnCD_T,0,0,xMaxCount,1);
        break;
    }
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupSiireSettingLayer
'*	機能概要    : 仕入先別設定レイヤーの表示(ajax)
'*	引数        : jHacchuCD     （複写元）発注分類コード
'*	　　        : jColumnCD     （複写元）店舗コード
'*	            : jHacchuCD_To  （複写先）発注分類コード
'*	　　        : jColumnCD_To  （複写先）店舗コード
'*              : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jMode         モード（複写元表示 or 複写先表示)
'*	備考        : 無し
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asOpenPopupSiireSettingLayer(jHacchuCD_F,jColumnCD_F,jHacchuCD_T,jColumnCD_T,jDirection,jRcdNumber,jMaxCount,jMode) {

    var xUnit; //設定単位 0=業態 1=店舗
    if(jMode == 0){
        xUnit = 1
    }else{
        xUnit = $("#hidHacchuBunruiTanni").val()
    }

    // 明細Divをクリア  
    $("#idSiireSetteiLayer").html("");
    // ajaxWait画像を表示
    afAjaxWaitShow()
	// Ajax実行    
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , strInitialTime            : $("#hidDefaultWkCreateTime").val()
	    , intHacchuCD_F             : jHacchuCD_F
	    , intColumnCD_F             : jColumnCD_F
	    , intHacchuCD_T             : jHacchuCD_T
	    , intColumnCD_T             : jColumnCD_T	    
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount	
		, intMode                   : jMode
		, intUnit                   : xUnit
	}
    asDebugShowMap(xDataMap)    
    $("#idSiireSetteiLayerMeisai").load
	    (  "../tmf410/siire_layer_ajax.asp"
	      , xDataMap
	      , function(text, status) {asOpenPopupSiireSettingLayer_CallBack(text, status);}
	    );
}
function asOpenPopupSiireSettingLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細Divを表示
	    $("#idSiireSetteiLayerMeisai").show();
		// レイヤーを表示
		afShowLayer("idSetteiLayer_CopySiire");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTourokuCopyMeisai").html(text);
		$("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupBumonSettingLayer
'*	機能概要    : 部門別設定レイヤーの表示(ajax)
'*	引数        : jHacchuCD     （複写元）発注分類コード
'*	　　        : jTenpoCD      （複写元）店舗コード
'*	            : jHacchuCD_To  （複写先）発注分類コード
'*	　　        : jTenpoCD_To   （複写先）店舗コード
'*              : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jMode         モード（複写元表示 or 複写先表示)
'*	備考        : 無し
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asOpenPopupBumonSettingLayer(jHacchuCD_F,jColumnCD_F,jHacchuCD_T,jColumnCD_T,jDirection,jRcdNumber,jMaxCount,jMode) {
    
    var xUnit; // 設定単位 0=業態 1=店舗
    if(jMode == 0){
        xUnit = 1
    }else{
        xUnit = $("#hidHacchuBunruiTanni").val()
    }
    
    // 明細Divをクリア      
    $("#idBumonSetteiLayer").html("");
    // ajaxWait画像を表示
    afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , strInitialTime            : $("#hidDefaultWkCreateTime").val()
	    , intHacchuCD_F             : jHacchuCD_F
	    , intColumnCD_F             : jColumnCD_F
	    , intHacchuCD_T             : jHacchuCD_T
	    , intColumnCD_T             : jColumnCD_T	    
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount	
		, intMode                   : jMode
		, intUnit                   : xUnit	
	}
		
    asDebugShowMap(xDataMap)
    $("#idBumonSetteiLayerMeisai").load
	    (  "../tmf410/bumon_layer_ajax.asp"
	      , xDataMap
	      , function(text, status) {asOpenPopupBumonSettingLayer_CallBack(text, status);}
	    );
}
function asOpenPopupBumonSettingLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細Divを表示
	    $("#idBumonSetteiLayerMeisai").show();
		// レイヤーを表示
		afShowLayer("idSetteiLayer_CopyBumon");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTourokuCopyMeisai").html(text);
		$("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asPageButton
'*	機能概要    : ページ切替処理(ajax)
'*	引数        : jButtonId     押下ボタンID
'*	引数        : jType         0…仕入先別　1…部門別
'*	引数        : jMode         0…複写元　　1…複写先
'*	備考        : 
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asPageButton(jButtonId,jType,jMode){

    var xHacchuCDFrom   = $("#hidCopySourceHBCode").val();
	var xTenpoCDFrom    = $("#hidCopySourcecolumnCD").val();	
	var xDirection;
	var xRcdNum;
	var xMaxCount;
	var xHaxxhuCD_To;
	var xColumnCD_To;
	
	if( jType == 0 ){
	    xMaxCount = $("#selKensu_Siire").val();	
	}else{
	    xMaxCount = $("#selKensu_Bumon").val();	
	}
    
    if( jMode == 0 ){
        xHaxxhuCD_To = 0;
        xColumnCD_To = 0;
    }else{
        if( jType == 0 ){
	        xHaxxhuCD_To = $("#hidHacchuCd_S_To").val();
            xColumnCD_To = $("#hidColumnCD_S_To").val();
	    }else{
	        xHaxxhuCD_To = $("#hidHacchuCd_B_To").val();
            xColumnCD_To = $("#hidColumnCD_B_To").val();
	    }        
    }
    
    switch(jButtonId){
    case "imgPagePrev2": // 先頭ページに戻る
		xDirection = 0;
		xRcdNum    = 0;
		break;
		
    case "imgPagePrev": // 前ページに戻る
        xDirection = 2;
        
        if( jType == 0 ){
	        xRcdNum    = $("#hidRcdNum_S").val(); 
	    }else{
	        xRcdNum    = $("#hidRcdNum_B").val(); 
	    }     
		break;

	case "imgPageNext": // 次ページに進む
	    xDirection = 1;
	    
	    if( jType == 0 ){
	        xRcdNum    = $("#hidRcdNum_S").val(); 
	    }else{
	        xRcdNum    = $("#hidRcdNum_B").val(); 
	    }
		break;
    
    case "imgPageNext2": // 最終ページに進む
        xRcdNum = xMaxCount;		
        xDirection = 1;
		break;
	}

    if( jType == 0 ){
        asOpenPopupSiireSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }else{
        asOpenPopupBumonSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }
}
<%
'************************************************************************
'*	JS関数名    : asRecordChange
'*	機能概要    : 件数切替処理(ajax)
'*	引数        : jValue    選択件数
'*	引数        : jType     0…仕入先別　1…部門別
'*	引数        : jMode     0…複写元　　1…複写先
'*	備考        : 
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asRecordChange(jValue,jType,jMode){

    var xHacchuCDFrom   = $("#hidCopySourceHBCode").val();    
	var xTenpoCDFrom    = $("#hidCopySourcecolumnCD").val();	
	var xDirection      = 0;
	var xRcdNum         = 0;
	var xMaxCount       = jValue;
   	var xHaxxhuCD_To;
	var xColumnCD_To;
	
	if( jMode == 0 ){
        xHaxxhuCD_To = 0;
        xColumnCD_To = 0;
    }else{
        if( jType == 0 ){
	        xHaxxhuCD_To = $("#hidHacchuCd_S_To").val();
            xColumnCD_To = $("#hidColumnCD_S_To").val();
	    }else{
	        xHaxxhuCD_To = $("#hidHacchuCd_B_To").val();
            xColumnCD_To = $("#hidColumnCD_B_To").val();
	    }     
    }
    
   	if( jType == 0 ){
        asOpenPopupSiireSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }else{
        asOpenPopupBumonSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }
}
<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ切替処理(ajax)
'*	引数        : jValue    選択ページ
'*	引数        : jType     0…仕入先別　1…部門別
'*	引数        : jMode     0…複写元　　1…複写先
'*	備考        : 
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asPageChange(jValue,jType,jMode){
    var xHacchuCDFrom   = $("#hidCopySourceHBCode").val();
	var xTenpoCDFrom    = $("#hidCopySourcecolumnCD").val();	
	var xDirection      = 3;
	var xRcdNum         = 0;
	var xMaxCount       = jValue;
   	var xHaxxhuCD_To;
	var xColumnCD_To;
	
	if( jType == 0 ){
	    xRcdNum   = $("#selKensu_Siire").val() * (jValue);
	    xMaxCount = $("#selKensu_Siire").val();
	}else{
	    xRcdNum   = $("#selKensu_Bumon").val() * (jValue);
	    xMaxCount = $("#selKensu_Bumon").val();
    }
    
    if( jMode == 0 ){
        xHaxxhuCD_To = 0;
        xColumnCD_To = 0;
    }else{
        if( jType == 0 ){
	        xHaxxhuCD_To = $("#hidHacchuCd_S_To").val();
            xColumnCD_To = $("#hidColumnCD_S_To").val();
	    }else{
	        xHaxxhuCD_To = $("#hidHacchuCd_B_To").val();
            xColumnCD_To = $("#hidColumnCD_B_To").val();
	    }     
    }
    
	if( jType == 0 ){
        asOpenPopupSiireSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }else{
        asOpenPopupBumonSettingLayer(xHacchuCDFrom,xTenpoCDFrom,xHaxxhuCD_To,xColumnCD_To,xDirection,xRcdNum,xMaxCount,jMode);
    }
}


<%
'************************************************************************
'*	JS関数名    : asColorChange(jId)
'*	機能概要    : 複写元の項目色を変更(ajax)
'*	引数        : jId     チェックボックスのID
'*	備考        : 無し
'*  更新履歴    : Rev 14.6.6 新規作成 by原田
'************************************************************************
%>
function asColorChange(jId){
    var jMode; //チェック状態(true/false)
    
    jMode = $("#" + jId).attr("checked");
    
    if(jMode == true){        
        switch(jId){
        case "chkCopy_Name": //--発注分類名称
            $("[name=HacchuNm_From]").removeClass();
            $("[name=HacchuNm_From]").addClass("cell_left");
            $("[name=HacchuNm_From]").css("padding-left","10px");
            $("[name=HacchuNm_From]").css("border","1px solid lightgray");
            $("[name=HacchuNm_From]").css("background-color", "LightSkyBlue");
            $("[name=HacchuNm_From]").css("border","1px solid lightgray");
            break;
        case "chkCopy_Kikan": //--使用期間
            $("[name=UseTime_From]").removeClass();
            $("[name=UseTime_From]").addClass("cell_center");            
            $("[name=UseTime_From]").css("border","1px solid lightgray");
            $("[name=UseTime_From]").css("background-color", "LightSkyBlue");
            $("[name=UseTime_From]").css("border","1px solid lightgray");
            break;
        case "chkCopy_GyomuKbn": //--使用業務区分
            $("[name=Gyomu_From]").removeClass();
            $("[name=Gyomu_From]").addClass("cell_center");            
            $("[name=Gyomu_From]").css("border","1px solid lightgray");
            $("[name=Gyomu_From]").css("background-color", "LightSkyBlue");
            $("[name=Gyomu_From]").css("border","1px solid lightgray");
            break;
        case "chkCopy_DispCtrl": //--表示制御設定
            //if($("*[name=rdoHacchuBunruiTanni]:checked").val() == 1){
                $("[name=Disp_From]").removeClass();
                $("[name=Disp_From]").addClass("cell_center");            
                $("[name=Disp_From]").css("border","1px solid lightgray");
                $("[name=Disp_From]").css("background-color", "LightSkyBlue");
                $("[name=Disp_From]").css("border","1px solid lightgray");
            //}
            break;
        case "chkCopy_OBCtrlShiire": //--オーダーブックメンテナンス権限（仕入先）
            $("[name=OBMenteSiire_From]").removeClass();
            $("[name=OBMenteSiire_From]").addClass("cell_center");            
            $("[name=OBMenteSiire_From]").css("border","1px solid lightgray");
            $("[name=OBMenteSiire_From]").css("background-color", "LightSkyBlue");
            $("[name=OBMenteSiire_From]").css("border","1px solid lightgray");
            break;
        case "chkCopy_OBCtrlTenpo": //--オーダーブックメンテナンス権限（店舗）
            $("[name=OBMenteTenpo_From]").removeClass();
            $("[name=OBMenteTenpo_From]").addClass("cell_center");            
            $("[name=OBMenteTenpo_From]").css("border","1px solid lightgray");
            $("[name=OBMenteTenpo_From]").css("background-color", "LightSkyBlue");
            $("[name=OBMenteTenpo_From]").css("border","1px solid lightgray");
            break;
        }
    }else{
        switch(jId){
        case "chkCopy_Name": //--発注分類名称
            $("[name=HacchuNm_From]").addClass("cell_field");
            break;
        case "chkCopy_Kikan": //--使用期間
            $("[name=UseTime_From]").addClass("cell_field");
            break;
        case "chkCopy_GyomuKbn": //--使用業務区分
            $("[name=Gyomu_From]").addClass("cell_field");
            break;
        case "chkCopy_DispCtrl": //--表示制御設定
            $("[name=Disp_From]").addClass("cell_field");
            break;
        case "chkCopy_OBCtrlShiire": //--オーダーブックメンテナンス権限（仕入先）
            $("[name=OBMenteSiire_From]").addClass("cell_field");
            break;
        case "chkCopy_OBCtrlTenpo": //--オーダーブックメンテナンス権限（店舗）
            $("[name=OBMenteTenpo_From]").addClass("cell_field");
            break;
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : afReset
'*	機能概要    : リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
%>
function afReset(){
    frmSearch.reset();
    
    
    //セレクトボックスのセット
	$("#idGyotaiSelector").val(0);
	$("#idTenpoSelector").val(0);
	
    //曜日の取得
	afGetYoubi();
    
    <%if apstrwkComType = CON_HONBU Then %>
	//業態セレクトの表示設定
	  asDispSelectbox("<%=apintDefaultHBTanni%>");
	<%End if %>
	
	//発注分類指定テキストボックスの表示制御
	asChangeHacchuBunruiTextbox("<%=P_CON_INPUT_SHITEI_VALUE %>");
	
	//検索項目の非活性化
	asCtrlDisableItem(0);
	
	//使用期間・ラベルの設定
	$(".Shiteibi_Lbl").html($("#hidShiteibi").val());
   
    	
}
<%
'************************************************************************
'*	JS関数名    : asCheckInput_Kensaku_CopyTouroku
'*	機能概要    : 検索条件入力部の入力チェック（複写対象項目））
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_Kensaku_CopyTouroku(){
    //◆登録状況・必須チェック
	if (!$("#chkCopyTouroku_Shinki").is(':checked') && !$("#chkCopyTouroku_Koushin").is(':checked') ){
	    alert("登録状況を設定してください");
	    $("#chkCopyTouroku_Shinki").focus();
	    return false;
	}
    //◆複写対象・必須チェック
	if (!$("#chkCopy_Name").is(':checked') && !$("#chkCopy_Kikan").is(':checked') && !$("#chkCopy_GyomuKbn").is(':checked') 
	    && !$("#chkCopy_OBCtrlShiire").is(':checked') && !$("#chkCopy_OBCtrlTenpo").is(':checked') && !$("#chkCopy_DispCtrl").is(':checked')){
	    alert("複写対象を設定してください");
	    $("#chkTenpoCtrl_SetteiLayer_AddDelete").focus();
	    return false;
	}
}

<%
'************************************************************************
'*  JS関数名    : asCheckInput_CopyTouroku
'*  機能概要    :  明細部のページ遷移時の入力チェック
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_CopyTouroku(){
    var i;          //現在のページに表示されているデータのインデックス
	var j = $("#hidCopyMeisaiCnt").val()-0;
	for (i = 0; i < j+1; i++) {
	    if ($("#hidTourokuJoukyou" + i).val() ==<%=P_CON_COPYTOUROKU_SHINKI %>&& $("#idchkCopyTarget_Flg" + i).is(':checked')) {             //複写対象の場合→入力チェック
	        //◆発注分類コード
	        //--必須チェック
	        if (!cfValidateIsBlank_ById("idtxtHacchuBunruiCD_CopyTouroku" + i, "発注分類コード")) {
		        return false;
	        }
	        //--コードチェック
	        if (!cfValidateIsCode_ById("idtxtHacchuBunruiCD_CopyTouroku" + i, 1)) {
		        return false;
	        }
	        //◆発注分類名称
	        //SQLチェック
	        cfValidateSQL_ById("idtxtHacchuBunruiNM_CopyTouroku" + i);
	        //--必須チェック
	        if (!cfValidateIsBlank_ById("idtxtHacchuBunruiNM_CopyTouroku" + i, "発注分類名称")) {
		        return false;
	        }
	        //--バイト数チェック
	        if (!cfValidateZenkakuLength_ById("idtxtHacchuBunruiNM_CopyTouroku" + i, 20)) {
		        return false;
	        }
	        //◆使用業務区分
	        //--必須チェック
	        if (!$("#idchkUseKubun_Hachu_CopyTouroku" + i).is(':checked') && !$("#idchkUseKubun_Zaiko_CopyTouroku" + i).is(':checked')){
	            alert("使用業務区分を設定してください");
	            $("#idchkUseKubun_Hachu_CopyTouroku" + i).focus();
	            return false;
	        }
	        
	    }
	}
}

<%
'************************************************************************
'*	JS関数名    : asCopyTourokuSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCopyTourokuSearch(jDirection,jRcdNumber,jMaxCount) {
	
	
	// 明細Divをクリア
	$("#divTourokuCopyMeisai").html("");
	$("#divTourokuCopyMeisai").hide();
	$("#divTourokuCopyKakunin").html("");
	$("#divTourokuCopyKakunin").hide();
	// ajaxWait画像を表示
	//alert('【prototype】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	//◆店舗Idxの取得
	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
		xstrTenpo = "0";
		$("#idTenpoSelector").val("0");
	} else {
		xstrTenpo = xstrTenpo.substring(1);
	}
	
	//◆業態CDの取得
	var xstrGyotai = "," + $("#idGyotaiSelector").val();
	if ((xstrGyotai.indexOf(",0,") >= 0)||(xstrGyotai.indexOf("null") >= 0)) {
		xstrGyotai = "0";
		$("#idGyotaiSelector").val("0");
	} else {
		xstrGyotai = xstrGyotai.substring(1);
	}
	
	//◆使用業務区分の設定
	var xGyomuKbn = 0;
	if($("#chkUse_ZaikoHacchu").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 1;
	}
	if($("#chkUse_HacchuOnly").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 10;
	}
	if($("#chkUse_ZaikoOnly").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 100;
	}
	
	
	//◆発注分類コードの設定
	var xHacchuBunruiCd_F
	var xTemp
	var xTempArray　
	if($("*[name=rdoHBShitei]:checked").val() == "<%= P_CON_INPUT_SHITEI_MULTI %>"){
		// 複数選択時
		xTemp = $("#idtxtHacchuBunruiCD").val();
		xTemp = xTemp.replace(/\r\n/g, ",");
		xTemp = xTemp.replace(/\r/g, ",");
		xTemp = xTemp.replace(/\n/g, ",");
		xTemp = xTemp.replace(",,", ",");
		xTempArray = xTemp.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xHacchuBunruiCd_F = xTempArray.join(",");
		//alert(xHacchuBunruiCd_F);
	}else{
		// 複数選択以外
		xHacchuBunruiCd_F = $("#idtxtHacchuBunruiCD_F").val();
	}	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	    //▼検索条件
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , intFcMode                 : "<% = apintFcMode %>"
	    , intShoriMode              : "<%=P_CON_COPYTOUROKU_KENSAKU %>"
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intWkCreateFlg            : "<%=P_CON_WK_CREATE %>"
		, intHacchuBunruiTanni      : $("*[name=rdoHacchuBunruiTanni]:checked").val()
		, strGyotai                 : xstrGyotai
		, strTenpo                  : xstrTenpo
		, strShiteibi               : $("#hidShiteibi").val()
		, chkShiyouKikanEnd         : $("*[name=chkUse_End]:checked").val()
		, chkShiyouKikanNow         : $("*[name=chkUse_Now]:checked").val()
		, chkShiyouKikanBefore      : $("*[name=chkUse_Before]:checked").val()
		, intShiyouGyomuKbn         : xGyomuKbn
		, intHacchuBunruiShitei     : $("*[name=rdoHBShitei]:checked").val()
		, strHacchuBunruiCD_From    : xHacchuBunruiCd_F
		, intHacchuBunruiCD_To      : $("#idtxtHacchuBunruiCD_T").val()
		, strHacchuBunruiNM         : afAjaxSearch_EscapeSJIS($("#idtxtHacchuBunruiNM").val())
		//, strWkCreateTime           : xCreateTime
		, intShinkiFlg              : $("*[name=chkCopyTouroku_Shinki]:checked").val()
		, intKoushinFlg             : $("*[name=chkCopyTouroku_Koushin]:checked").val()
		//▼複写対象
		, HBNameCopyFlg             : $("*[name=chkCopy_Name]:checked").val()
		, ShiyouKikanCopyFlg        : $("*[name=chkCopy_Kikan]:checked").val()
		, ShiyouGyomuKbnCopyFlg     : $("*[name=chkCopy_GyomuKbn]:checked").val()
		, OBCtrlSHiireCopyFlg       : $("*[name=chkCopy_OBCtrlShiire]:checked").val()
		, OBCtrlTenpoCopyFlg        : $("*[name=chkCopy_OBCtrlTenpo]:checked").val()
	    //▼複写元データ	
	    , intSourceColumnCD         : "<% =apintColumnCD %>"
	    , intSourceHBTanni          : "<% =apintHacchuBunruiTanni %>"
	    , intSourceHBCode           : "<% =apintHacchuBunruiCD %>"
	    , strSourceHBName           : afAjaxSearch_EscapeSJIS("<%=apstrHacchuBunruiNM %>")
	    , strSourceStartDay         : "<% =apstrUseStartDay %>"
	    , strSourceEndDay           : "<% =apstrUseEndDay %>"
	    , intSourceGyomuKbn         : "<% =apintShiyouGyomuKbn %>"
	    , SourceOBShiireFlg         : "<% =apOBMaintenance_ShiireFlg %>"
	    , SourceOBTenpoFlg          : "<% =apOBMaintenance_TenpoFlg %>"
	    , intTourokuMode            : "<%=apintTourokuMode %>"
	    , strInitialTime            : $("#hidDefaultWkCreateTime").val()
	    
	}
	asDebugShowMap(xDataMap)
	$("#divTourokuCopyMeisai").load
		(  "../tmf410/touroku_copy_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asCopyTourokuSearch_CallBack(text, status);}
		);
}
function asCopyTourokuSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_ERR001%>");
			// 検索条件入力部非表示化
	        $("#divTourokuCopySearchFrame").show();
			break;
		case 'data_none':	// 検索データ無し
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_INF007%>");
			// 検索条件入力部非表示化
	        $("#divTourokuCopySearchFrame").show();
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divTourokuCopyMeisai").show();
			// ステップ画像の表示制御
			$("img[name=imgStep1_off]").css("display", "block");
	        $("img[name=imgStep1_on]").css("display", "none");
	        $("img[name=imgStep2_off]").css("display", "none");
	        $("img[name=imgStep2_on]").css("display", "block");
	        $("img[name=imgStep3_off]").css("display", "block");
	        $("img[name=imgStep3_on]").css("display", "none");
	        
	        //複写検索説明部非表示化
	        $("#CopyExplanation_Kensaku").hide();
	        //複写確認説明部表示
	        $("#CopyExplanation_Kakunin").show();
	        	        
	        //前のステップへ戻るボタンの表示
	        $("img[name=img_StepPrev]").css("display", "block");
	        //コマンドボタンの表示制御
	        //--検索ボタン
			$("img[name=imgCmdSearch]").css("display", "none");
	        //--確認ボタン
			$("img[name=imgCmdCheck]").css("display", "block");
						
			// 検索条件入力部非表示化
	        $("#divTourokuCopySearchFrame").hide();
	        
	        //矢印部表示化
	        $("#divArrow").show();
	        
	        
	        
	        break;
		}
	} else {
		// ajaxエラー
		//$("div.forMessage").width("900px");
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divTourokuCopyMeisai").html(text);
		    $("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asPageMove_CopyTourokuMeisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asPageMove_CopyTourokuMeisai(vObj) {
    
    // 入力内容をチェック
	if (asCheckInput_CopyTouroku() == false) {
	    $("#selMeisai_Page").val($("#hidMeisai_SelectedPage").val());
	    return;
	};
    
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
    }
   
    
    asCopyTourokuSearch_check(xintPageHoukou,xlngRcdNumber,xintMaxCount,<%=P_CON_COPYTOUROKU_KENSAKU %>);
    
}

<%
'************************************************************************
'*  JS関数名    : asChange_MaxCount
'*  機能概要    : 明細部のページ表示件数変更時の処理（ajax画面更新）
'*  引数        : vMaxCount : 表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChange_MaxCount(vMaxCount) {
    
    // 入力内容をチェック
	if (asCheckInput_CopyTouroku() == false) {
	    $("#selMeisai_MaxCount").val($("#hidMeisai_MaxCount").val());
	    return;
	};
    
    asCopyTourokuSearch_check(0,0,vMaxCount,<%=P_CON_COPYTOUROKU_KENSAKU %>);
}

<%
'********************************************************************************************
'*	JS関数名    : asOpenPopupSetteiLayer_CopyTouroku
'*	機能概要    : 設定レイヤーの表示(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jMode         0:複写元データを表示    1:比較データを表示
'*              : jKeyCD        業態コード or 店舗コード
'*              : jHBCD         発注分類コード
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'********************************************************************************************
%>
    function asOpenPopupSetteiLayer_CopyTouroku(jDirection,jRcdNumber,jMaxCount,jMode,jKeyCD,jHBCD) {
	    // 明細Divをクリア  
	    $("#idSetteiLayerDefault").html("");
	    $("#idSetteiLayerMeisai").html("");
	    $("#idSetteiLayer").hide();
	    // ajaxWait画像を表示
	    //alert('【prototype】ajax処理中のWait画像を表示します');
	    afAjaxWaitShow()

        // Ajax実行
	    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	    // ⇒英数字のみの項目をエスケープするべきではありません
	    var xDataMap = {
		      strLogName                : "<% = apstrLogName %>"
		    , strKitenDay               : "<% = apstrKitenDay %>"
		    , intFcMode                 : "<% = apintFcMode %>"
		    , strInitialTime            : $("#hidDefaultWkCreateTime").val()
		    , intTourokuMode            : $("#hidDefaultTourokuMode").val()
		    , intDirection              : jDirection
		    , lngRcdNumber              : jRcdNumber
		    , intMaxCount               : jMaxCount
		    , intShoriMode              : jMode
		    //複写元データ
		    , intHacchuBunruiTanni      : $("#hidCopySourceHBTanni").val()
		    , intKeyCD                  : $("#hidCopySourcecolumnCD").val()
		    , intHacchuBunruiCD         : $("#hidCopySourceHBCode").val()
		    //複写先データ
		    , intHBTanniTarget          : $("*[name=rdoHacchuBunruiTanni]:checked").val()
		    , intKeyCDTarget            : jKeyCD
		    , intHBCDTarget             : jHBCD
		    //共通データ（発注分類表示制御使用フラグ）
		    , intHBDisp_ShiiresakiFlg   : $("#hidCopySourceHBDisp_ShiireFlg").val()
		    
		}
		
		asDebugShowMap(xDataMap)
	    $("#idSetteiLayerMeisai").load
		    (  "../tmf410/touoku_copy_layer_ajax.asp"
		      , xDataMap
		      , function(text, status) {asOpenPopupSetteiLayer_CopyTouroku_CallBack(text, status);}
		    );
}
function asOpenPopupSetteiLayer_CopyTouroku_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細Divを表示
	    $("#idSetteiLayerMeisai").show();
		// レイヤーを表示
		afShowLayer("idSetteiLayer_CopyTouroku");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTourokuCopyMeisai").html(text);
		$("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	//asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asPageMove_SetteiLayer
'*  機能概要    : 設定レイヤー  明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asPageMove_SetteiLayer(vObj) {
    var xintPageHoukou;
    var xlngRcdNumber = $("#hidSettei_RcdNumber").val();
    var xintMaxCount  = $("#hidSettei_MaxCount").val();
    var xMode         = $("#hidSettei_ShoriMode").val();
    var xKeyCD        = $("#hidSettei_KeyCD").val();
    var xHBCD         = $("#hidSettei_HBCD").val();
    switch (vObj.id) {
    case "imgSettei_PagePrev2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidSettei_MaxCount").val() - 0) * (-1);
	    break;
    case "imgSettei_PagePrev":
	    xintPageHoukou = -1;
	    break;
    case "selSettei_Page":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidSettei_MaxCount").val() - 0) * (vObj.value - 2);
	    break;
    case "imgSettei_PageNext":
	    xintPageHoukou = 1;
	    break;
    case "imgSettei_PageNext2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidSettei_MaxCount").val() - 0) * ($("#hidSettei_PageMax").val() - 2);
	    break;
    }
   
    
    asReSearchSetteiLayer_CopyTouroku(xintPageHoukou,xlngRcdNumber,xintMaxCount,xMode,xKeyCD,xHBCD);
    
}
<%
'********************************************************************************************
'*	JS関数名    : asReSearchSetteiLayer_CopyTouroku
'*	機能概要    : 設定レイヤーのページ遷移(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jMode         0:複写元データを表示    1:比較データを表示
'*              : jKeyCD        業態コード or 店舗コード
'*              : jHBCD         発注分類コード
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'********************************************************************************************
%>
    function asReSearchSetteiLayer_CopyTouroku(jDirection,jRcdNumber,jMaxCount,jMode,jKeyCD,jHBCD) {
	    // 明細Divをクリア  
	    $("#idSetteiLayerDefault").html("");
	    //$("#idSetteiLayerMeisai").html("");
	    //$("#idSetteiLayer").hide();
	    // ajaxWait画像を表示
	    //alert('【prototype】ajax処理中のWait画像を表示します');
	    afAjaxWaitShow()

        // Ajax実行
	    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	    // ⇒英数字のみの項目をエスケープするべきではありません
	    var xDataMap = {
		      strLogName                : "<% = apstrLogName %>"
		    , strKitenDay               : "<% = apstrKitenDay %>"
		    , intFcMode                 : "<% = apintFcMode %>"
		    , strInitialTime            : $("#hidDefaultWkCreateTime").val()
		    , intTourokuMode            : $("#hidDefaultTourokuMode").val()
		    , intDirection              : jDirection
		    , lngRcdNumber              : jRcdNumber
		    , intMaxCount               : jMaxCount
		    , intShoriMode              : jMode
		    //複写元データ
		    , intHacchuBunruiTanni      : $("#hidCopySourceHBTanni").val()
		    , intKeyCD                  : $("#hidCopySourcecolumnCD").val()
		    , intHacchuBunruiCD         : $("#hidCopySourceHBCode").val()
		    //複写先データ
		    , intHBTanniTarget          : $("*[name=rdoHacchuBunruiTanni]:checked").val()
		    , intKeyCDTarget            : jKeyCD
		    , intHBCDTarget             : jHBCD
		    //共通データ（発注分類表示制御使用フラグ）
		    , intHBDisp_ShiiresakiFlg   : $("#hidCopySourceHBDisp_ShiireFlg").val()
		    
		}
		
		asDebugShowMap(xDataMap)
	    $("#idSetteiLayerMeisai").load
		    (  "../tmf410/touoku_copy_layer_ajax.asp"
		      , xDataMap
		      , function(text, status) {asReSearchSetteiLayer_CopyTouroku_CallBack(text, status);}
		    );
}
function asReSearchSetteiLayer_CopyTouroku_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細Divを表示
	    $("#idSetteiLayerMeisai").show();
		// レイヤーを表示
		//afShowLayer("idSetteiLayer_CopyTouroku");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTourokuCopyMeisai").html(text);
		$("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	//asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCopyTouroku_Touroku
'*	機能概要    : 複写登録処理(ajax)
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCopyTouroku_Touroku() {
    
    //ワークテーブルの作成日時の取得
	var xCreateTime = $("#hidMeisai_WkCreateTime").val();

    // 明細Divをクリア
    $("#divTourokuCopyResult").html("");
	$("#divTourokuCopyResult").hide();
	$("#divTourokuCopyMeisai").hide();
	$("#divTourokuCopyKakunin").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	    //▼検索条件
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , intFcMode                 : "<% = apintFcMode %>"
	    , intShoriMode              : "<%=P_CON_COPYTOUROKU_TOUROKU %>"
	    , intWkCreateFlg            : "<%=P_CON_WK_NOT_CREATE %>"
	    , strWkCreateTime           : xCreateTime
	    , intHacchuBunruiTanni      : $("*[name=rdoHacchuBunruiTanni]:checked").val()
	    , intShinkiFlg              : $("*[name=chkCopyTouroku_Shinki]:checked").val()
 		, intKoushinFlg             : $("*[name=chkCopyTouroku_Koushin]:checked").val()
 		//▼複写対象
 		, HBNameCopyFlg             : $("*[name=chkCopy_Name]:checked").val()
 		, ShiyouKikanCopyFlg        : $("*[name=chkCopy_Kikan]:checked").val()
 		, ShiyouGyomuKbnCopyFlg     : $("*[name=chkCopy_GyomuKbn]:checked").val()
 		, OBCtrlSHiireCopyFlg       : $("*[name=chkCopy_OBCtrlShiire]:checked").val()
 		, OBCtrlTenpoCopyFlg        : $("*[name=chkCopy_OBCtrlTenpo]:checked").val()
 		, DispCtrCopyFlg            : $("*[name=chkCopy_DispCtrl]:checked").val()
 		
        //▼複写元データ
        , intSourceColumnCD         : $("#hidCopySourcecolumnCD").val()
        , intSourceHBTanni          : $("#hidCopySourceHBTanni").val()
        , intSourceHBCode           : $("#hidCopySourceHBCode").val()
        , strSourceHBName           : afAjaxSearch_EscapeSJIS($("#hidCopySourceHBName").val())
        , strSourceStartDay         : $("#hidCopySourceUseStartDay").val()
        , strSourceEndDay           : $("#hidCopySourceUseEndDay").val()
        , intSourceGyomuKbn         : $("#hidCopySourceShiyouGyomuKbn").val()
        , SourceOBShiireFlg         : $("#hidCopySourceOBShiireFlg").val()
        , SourceOBTenpoFlg          : $("#hidCopySourceOBTenpo").val()
        , intTourokuMode            : $("#hidDefaultTourokuMode").val()
        , strInitialTime            : $("#hidDefaultWkCreateTime").val()
 		
 	}
 	
 	asDebugShowMap(xDataMap)
 	$("#divTourokuCopyResult").load
		(  "../tmf410/touroku_copy_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asCopyTouroku_Touroku_CallBack(text, status);}
		);
	
}

function asCopyTouroku_Touroku_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("#divTourokuCopyKakunin").show();
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			$("#divTourokuCopyKakunin").show();
			break;
		default:	// 正常終了	
		    //コマンドボタンを非表示化
		    $("img[name=imgCmdSearch]").css("display", "none");
		    $("img[name=imgCmdCopyCancel]").css("display", "none");
		    $("img[name=imgCmdCheck]").css("display", "none");
		    $("img[name=imgCmdUpdate]").css("display", "none");
		    //複写ステップdivを非表示化
		    $("#divTourokuCopyStep").hide();
		    //複写元情報divを非表示化
		    $("#divTourokuCopySource").hide();
		    //複写確認説明を非表示化
		    $("#CopyExplanation_Koushin").hide();
		    //矢印部を非表示化
		    $("#divArrow").hide();	    
		    // 処理モードと複写結果をセット→初期画面へ
		    $("#hidTourokuCopyResult").val( "<%= P_CON_COPY_TOUROKU_SUCCESS%>" );
			$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
			frmReload.submit();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divTourokuCopyMeisai").html(text);
		    $("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	$("#divTourokuCopySearchFrame").hide();
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asBack_PreviousStep
'*  機能概要    : 『前のステップへ戻る』押下時の処理
'*  引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asBack_PreviousStep() {
    if($("img[name=imgStep2_on]").css("display")=="block"){
        // ステップ画像の表示制御
        $("img[name=imgStep1_off]").css("display", "none");
        $("img[name=imgStep1_on]").css("display", "block");
        $("img[name=imgStep2_off]").css("display", "block");
        $("img[name=imgStep2_on]").css("display", "none");
        $("img[name=imgStep3_off]").css("display", "block");
        $("img[name=imgStep3_on]").css("display", "none");
        //複写検索説明部表示化
	    $("#CopyExplanation_Kensaku").show();
        //複写確認説明部非表示化
	    $("#CopyExplanation_Kakunin").hide();
        //メッセージ部の非表示化
        $("#idCommonMessageBlock").hide();
        //検索条件部入力部の表示
        $("#divTourokuCopySearchFrame").show();
        //複写先検索結果の非表示化
        $("#divTourokuCopyResult").hide();
        $("#divTourokuCopyMeisai").hide();
        //矢印部非表示化
	    $("#divArrow").hide();
        //前のステップへ戻る画像の非表示化
        $("img[name=img_StepPrev]").css("display", "none");
        //コマンドボタンの表示制御
        //--検索ボタン
		$("img[name=imgCmdSearch]").css("display", "block");
        //--確認ボタン
        $("img[name=imgCmdCheck]").css("display", "none");      
    } else if ($("img[name=imgStep3_on]").css("display")=="block"){
        // ステップ画像の表示制御
        $("img[name=imgStep1_off]").css("display", "block");
        $("img[name=imgStep1_on]").css("display", "none");
        $("img[name=imgStep2_off]").css("display", "none");
        $("img[name=imgStep2_on]").css("display", "block");
        $("img[name=imgStep3_off]").css("display", "block");
        $("img[name=imgStep3_on]").css("display", "none");
        
        //複写確認説明部表示
	    $("#CopyExplanation_Kakunin").show();
	    //複写更新説明部非表示化
	    $("#CopyExplanation_Koushin").hide();
        
        //メッセージ部の非表示化
        $("#idCommonMessageBlock").hide();
        
        //複写先検索結果の表示
        $("#divTourokuCopyMeisai").show();
        //複写先確認部の非表示化
        $("#divTourokuCopyKakunin").hide();
        //前のステップへ戻る画像の表示
        $("img[name=img_StepPrev]").css("display", "block");
        //コマンドボタンの表示制御
        //--確認ボタン
        $("img[name=imgCmdCheck]").css("display", "block"); 
        //--更新ボタン
        $("img[name=imgCmdUpdate]").css("display", "none"); 
    }

}


<%
'************************************************************************
'*	JS関数名    : asSetCookie_CopyTouroku
'*	機能概要    :クッキー値の保存 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asSetCookie_CopyTouroku(){
    csSetCookie("DefaultMaxCount_CopyTouroku", $("#sel_MaxCount").val());   //表示件数
    
    <%If apstrwkComType = CON_HONBU Then %>
        csSetCookie("DefaultHacchuBunruiTanni_CopyTouroku", $("*[name=rdoHacchuBunruiTanni]:checked").val());   //発注分類設定単位 
    <%End If %>
    
    csSetCookie("DefaultShiyouKikan_End_CopyTouroku", $("*[name=chkUse_End]:checked").val());           //使用期間：使用終了
    csSetCookie("DefaultShiyouKikan_Now_CopyTouroku", $("*[name=chkUse_Now]:checked").val());           //使用期間：使用中
    csSetCookie("DefaultShiyouKikan_Before_CopyTouroku", $("*[name=chkUse_Before]:checked").val());     //使用期間：使用開始前

    csSetCookie("DefaultGyomuKbn_ZaikoHacchu_CopyTouroku", $("*[name=chkUse_ZaikoHacchu]:checked").val());  //使用業務区分：在庫・発注で使用
    csSetCookie("DefaultGyomuKbn_HacchuOnly_CopyTouroku", $("*[name=chkUse_HacchuOnly]:checked").val());    //使用業務区分：発注でのみ使用
    csSetCookie("DefaultGyomuKbn_ZaikoOnly_CopyTouroku", $("*[name=chkUse_ZaikoOnly]:checked").val());      //使用業務区分：在庫でのみ使用


}

<%
'************************************************************************
'*	JS関数名    : asCtrlDisableItem
'*	機能概要    : 検索項目の活性・非活性の切り替え
'*	引数        : 0:非活性にする 0以外:活性にする
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCtrlDisableItem(vFlg) {
    
    if (vFlg == 0) {
        
        //◆使用期間
        $("#Shitei_Year").attr("disabled", "disabled");
        $("#Shitei_Year").addClass("txtDisabled");
        $("#Shitei_Month").attr("disabled", "disabled");
		$("#Shitei_Day").attr("disabled", "disabled");
		$("#idCalender_Shiteibi").hide();
		$("#idCalender_Shiteibi_Disabled").show();
		//--チェックボックス
		$("#chkUse_End").attr("disabled", "disabled");
		$("#chkUse_Now").attr("disabled", "disabled");
		$("#chkUse_Before").attr("disabled", "disabled");
		//--「指定無し」ボタン
		$("#btnKikanNoSelect").attr("disabled", "disabled");
		
		//◆使用業務区分
		$("#chkUse_ZaikoHacchu").attr("disabled", "disabled");
		$("#chkUse_HacchuOnly").attr("disabled", "disabled");
		$("#chkUse_ZaikoOnly").attr("disabled", "disabled");
		
		//◆発注分類CD
		$("#idtxtHacchuBunruiCD_F").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD_F").addClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_F").val('');
		
		$("#idtxtHacchuBunruiCD").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD").addClass("txtDisabled");
		$("#idtxtHacchuBunruiCD").val('');
		
		$("#idtxtHacchuBunruiCD_T").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD_T").addClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_T").val('');
		//--ラジオボタン
		$("#rdoHBShitei_0").attr("disabled", "disabled");
	    $("#rdoHBShitei_1").attr("disabled", "disabled");
	    $("#rdoHBShitei_2").attr("disabled", "disabled");
	    $("#rdoHBShitei_3").attr("disabled", "disabled");
	    
	    //◆発注分類名称
	    $("#idtxtHacchuBunruiNM").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiNM").addClass("txtDisabled");
		$("#idtxtHacchuBunruiNM").val('');
		
	} else {
	    //◆使用期間
        $("#Shitei_Year").removeAttr("disabled");
        $("#Shitei_Year").removeClass("txtDisabled");
        $("#Shitei_Month").removeAttr("disabled");
		$("#Shitei_Day").removeAttr("disabled");
		$("#idCalender_Shiteibi_Disabled").hide();
		$("#idCalender_Shiteibi").show();
		//--チェックボックス
		$("#chkUse_End").removeAttr("disabled");
		$("#chkUse_Now").removeAttr("disabled");
		$("#chkUse_Before").removeAttr("disabled");
		//--「指定無し」ボタン
		$("#btnKikanNoSelect").removeAttr("disabled");
		
		//◆使用業務区分
		$("#chkUse_ZaikoHacchu").removeAttr("disabled");
		$("#chkUse_HacchuOnly").removeAttr("disabled");
		$("#chkUse_ZaikoOnly").removeAttr("disabled");
		
		//◆発注分類CD
		$("#idtxtHacchuBunruiCD_F").removeAttr("disabled");
		$("#idtxtHacchuBunruiCD_F").removeClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_F").val('');
		
		$("#idtxtHacchuBunruiCD").removeAttr("disabled");
		$("#idtxtHacchuBunruiCD").removeClass("txtDisabled");
		$("#idtxtHacchuBunruiCD").val('');
		
		$("#idtxtHacchuBunruiCD_T").removeAttr("disabled");
		$("#idtxtHacchuBunruiCD_T").removeClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_T").val('');
		//--ラジオボタン
		$("#rdoHBShitei_0").removeAttr("disabled");
	    $("#rdoHBShitei_1").removeAttr("disabled");
	    $("#rdoHBShitei_2").removeAttr("disabled");
	    $("#rdoHBShitei_3").removeAttr("disabled");
	    
	    asChangeHacchuBunruiTextbox($("*[name=rdoHBShitei]:checked").val());
	    
	    //◆発注分類名称
	    $("#idtxtHacchuBunruiNM").removeAttr("disabled");
		$("#idtxtHacchuBunruiNM").removeClass("txtDisabled");
		$("#idtxtHacchuBunruiNM").val('');
	}
}

<%
'************************************************************************
'*	JS関数名    : asClickAll_Select_Cancel
'*	機能概要    :  全選択・解除押下時処理
'*	引数        : 0:全選択解除  1:全選択
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asClickAll_Select_Cancel(jFlg){
    if (jFlg == 0) {
        $(".InputCheckbox").attr("checked",false);
    } else {
        $(".InputCheckbox").attr("checked",true);
    }
    $(".ChangeFlg").val(1);       
}
		
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_TourokuCopy_AfterCheck()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TourokuCopy_AfterCheck() 
'*  機能概要    : 複写登録画面・チェック処理後のjavascript
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
<script type="text/javascript">
<!--
$(function() {
   <%If apintCopyTouroku = P_CON_COPY_PROC_REGISTERED Then %>
        $("#divTourokuCopyMeisai").show();
        //ページ移動ボタン部セレクトボックスの値を元に戻す
        $("#selMeisai_Page").val($("#hidMeisai_SelectedPage").val());
        $("#selMeisai_MaxCount").val($("#hidMeisai_MaxCount").val());
   <%ElseIf apintCopyTouroku = P_CON_COPY_PROC_NOSELECT Then %>
        alert("複写対象を設定してください");
        $("#divTourokuCopyMeisai").show();
        $("#idchkCopyTarget_Flg0").focus();
        
   <%Else %>
        asCopyTourokuSearch_PageMove(<%=xintDirection %>,<%=xlngRcdNum %>,<%=xintMaxCount %>);
   <%End If %> 
})
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_TourokuCopy_Kakunin()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TourokuCopy_Kakunin() 
'*  機能概要    : 複写登録画面・確認ボタン押下後のjavascript
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
<script type="text/javascript">
<!--
$(function() {
    // ステップ画像の表示制御
    $("img[name=imgStep1_off]").css("display", "block");
    $("img[name=imgStep1_on]").css("display", "none");
    $("img[name=imgStep2_off]").css("display", "block");
    $("img[name=imgStep2_on]").css("display", "none");
    $("img[name=imgStep3_off]").css("display", "none");
    $("img[name=imgStep3_on]").css("display", "block");
    
    //前のステップへ戻る画像の表示
    $("img[name=img_StepPrev]").css("display", "block");
    //確認ボタンの非表示
    $("img[name=imgCmdCheck]").css("display", "none");
    //複写確認説明部非表示化
    $("#CopyExplanation_Kakunin").hide();
    //複写更新説明部表示
    $("#CopyExplanation_Koushin").show();
    //確認divの表示
    $("#divTourokuCopyKakunin").show();
    //コマンドボタンの表示制御
    $("img[name=imgCmdCheck]").css("display", "none");
    $("img[name=imgCmdUpdate]").css("display", "block");
      
})
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_TourokuCopy_AjaxSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TourokuCopy_AjaxSearch() 
'*  機能概要    : 複写登録画面・検索処理後のjavascript
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
    Dim xIdx
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*	JS関数名    : asCopyTourokuSearch_PageMove
'*	機能概要    : 検索実行（ページ遷移時）(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCopyTourokuSearch_PageMove(jDirection,jRcdNumber,jMaxCount) {
	
	//ワークテーブルの作成日時の取得
	var xCreateTime = $("#hidMeisai_WkCreateTime").val();
		
	// ajaxWait画像を表示
	//alert('【prototype】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	

		
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	    //▼検索条件
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , intFcMode                 : "<% = apintFcMode %>"
	    , intShoriMode              : $("#hidCopyAfterShoriMode").val() 
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intWkCreateFlg            : "<%=P_CON_WK_NOT_CREATE %>"
		, intHacchuBunruiTanni      : $("*[name=rdoHacchuBunruiTanni]:checked").val()
 		, strWkCreateTime           : xCreateTime
 		, intShinkiFlg              : $("*[name=chkCopyTouroku_Shinki]:checked").val()
 		, intKoushinFlg             : $("*[name=chkCopyTouroku_Koushin]:checked").val()
 		//▼複写対象
 		, HBNameCopyFlg             : $("*[name=chkCopy_Name]:checked").val()
 		, ShiyouKikanCopyFlg        : $("*[name=chkCopy_Kikan]:checked").val()
 		, ShiyouGyomuKbnCopyFlg     : $("*[name=chkCopy_GyomuKbn]:checked").val()
 		, OBCtrlSHiireCopyFlg       : $("*[name=chkCopy_OBCtrlShiire]:checked").val()
 		, OBCtrlTenpoCopyFlg        : $("*[name=chkCopy_OBCtrlTenpo]:checked").val()
	    //▼複写情報
	    , intCopyMeisaiCnt          : $("#hidCopyMeisaiCnt").val() 
	    <%for xIdx = 0 To UBound(aparrMeisaiData,2)%>
	    , CopyChangeFlg<%=xIdx %>   : $("#hidChangeFlg<%=xIdx %>").val()
	    , CopyFlg<%=xIdx %>         : $("#idchkCopyTarget_Flg<%=xIdx %>:checked").val()
	    , CopyKeyCD<%=xIdx %>       : "<%=aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx) %>"
	    , CopyTourokuKbn<%=xIdx %>  : $("#hidTourokuJoukyou<%=xIdx %>").val()
	        <%if CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then %>
	        ,CopyHBCode<%=xIdx %>   : $("#idtxtHacchuBunruiCD_CopyTouroku<%=xIdx %>").val()
	        ,CopyHBName<%=xIdx %>   : afAjaxSearch_EscapeSJIS($("#idtxtHacchuBunruiNM_CopyTouroku<%=xIdx %>").val())
	        ,CopyGyomuKbnH<%=xIdx %>: $("#idchkUseKubun_Hachu_CopyTouroku<%=xidx %>:checked").val()
	        ,CopyGyomuKbnZ<%=xIdx %>: $("#idchkUseKubun_Zaiko_CopyTouroku<%=xidx %>:checked").val()
	        <%Else %>
	        ,CopyHBCode<%=xIdx %>   : "<%=aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx) %>"
	        <%End If %>
	    <%next%>
	    , intSourceHBTanni          : $("#hidCopySourceHBTanni").val()
	}
	
	// 明細Divをクリア
	if ($("#hidCopyAfterShoriMode").val()==<%=P_CON_COPYTOUROKU_KENSAKU %>){
	    $("#divTourokuCopyMeisai").html("");
	}
	$("#divTourokuCopyMeisai").hide();
	
	asDebugShowMap(xDataMap)
	//読み込みdivの設定
	var jDivID
	if ($("#hidCopyAfterShoriMode").val()==<%=P_CON_COPYTOUROKU_KENSAKU %>){
	    jDivID = "#divTourokuCopyMeisai" ;
	} else {
	    jDivID = "#divTourokuCopyKakunin" ;
	}
	
	$(jDivID).load
		(  "../tmf410/touroku_copy_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asCopyTourokuSearch_PageMove_CallBack(text, status);}
		);
}

function asCopyTourokuSearch_PageMove_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("#CopyExplanation_Kakunin").hide();
			$("#divArrow").hide();
		    $("#divTourokuCopyMeisai").hide();
		    $("#divTourokuCopyKakunin").hide();
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			$("#CopyExplanation_Kakunin").hide();
			$("#divArrow").hide();
		    $("#divTourokuCopyMeisai").hide();
		    $("#divTourokuCopyKakunin").hide();
			break;
		default:	// 正常終了
			if ($("#hidCopyAfterShoriMode").val()==<%=P_CON_COPYTOUROKU_KENSAKU %>){
			    // 明細Divを表示化
			    $("#divTourokuCopyMeisai").show();
			    $("img[name=imgCmdCheck]").css("display", "block");
			}
			break;
		}
	} else {
		// ajaxエラー
		//$("div.forMessage").width("900px");
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divTourokuCopyMeisai").html(text);
		    $("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	$("#divTourokuCopySearchFrame").hide();
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCopyTourokuSearch_check
'*	機能概要    : 登録前チェック(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jMode         登録チェック後の処理モード
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCopyTourokuSearch_check(jDirection,jRcdNumber,jMaxCount,jMode) {
	
	//ワークテーブルの作成日時の取得
	var xCreateTime = $("#hidMeisai_WkCreateTime").val();
		
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	
			
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	    //▼検索条件
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , intFcMode                 : "<% = apintFcMode %>"
	    , intShoriMode              : "<%=P_CON_COPYTOUROKU_CHECK %>"
	    , intAfterShoriMode         : jMode
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intWkCreateFlg            : "<%=P_CON_WK_NOT_CREATE %>"
		, intHacchuBunruiTanni      : $("*[name=rdoHacchuBunruiTanni]:checked").val()
 		, strWkCreateTime           : xCreateTime
 		, intShinkiFlg              : $("*[name=chkCopyTouroku_Shinki]:checked").val()
 		, intKoushinFlg             : $("*[name=chkCopyTouroku_Koushin]:checked").val()
 		//▼複写対象
 		, HBNameCopyFlg             : $("*[name=chkCopy_Name]:checked").val()
 		, ShiyouKikanCopyFlg        : $("*[name=chkCopy_Kikan]:checked").val()
 		, ShiyouGyomuKbnCopyFlg     : $("*[name=chkCopy_GyomuKbn]:checked").val()
 		, OBCtrlSHiireCopyFlg       : $("*[name=chkCopy_OBCtrlShiire]:checked").val()
 		, OBCtrlTenpoCopyFlg        : $("*[name=chkCopy_OBCtrlTenpo]:checked").val()
	    //▼複写情報
	    , intCopyMeisaiCnt          : $("#hidCopyMeisaiCnt").val() 
	    <%for xIdx = 0 To UBound(aparrMeisaiData,2)%>
	    , CopyChangeFlg<%=xIdx %>   : $("#hidChangeFlg<%=xIdx %>").val()
	    , CopyFlg<%=xIdx %>         : $("#idchkCopyTarget_Flg<%=xIdx %>:checked").val()
	    , CopyKeyCD<%=xIdx %>       : "<%=aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx) %>"
	    , CopyTourokuKbn<%=xIdx %>  : $("#hidTourokuJoukyou<%=xIdx %>").val()
	        <%if CInt(aparrMeisaiData(P_CON_COL_TOUROKU_JOUKYOU_KBN,xIdx)) = P_CON_COPYTOUROKU_SHINKI Then %>
	        ,CopyHBCode<%=xIdx %>   : $("#idtxtHacchuBunruiCD_CopyTouroku<%=xIdx %>").val()
	        ,CopyHBName<%=xIdx %>   : afAjaxSearch_EscapeSJIS($("#idtxtHacchuBunruiNM_CopyTouroku<%=xIdx %>").val())
	        ,CopyGyomuKbnH<%=xIdx %>: $("#idchkUseKubun_Hachu_CopyTouroku<%=xidx %>:checked").val()
	        ,CopyGyomuKbnZ<%=xIdx %>: $("#idchkUseKubun_Zaiko_CopyTouroku<%=xidx %>:checked").val()
	        <%Else %>
	        ,CopyHBCode<%=xIdx %>   : "<%=aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx) %>"
	        <%End If %>
	    <%next%>	    
	}
	
	// 明細Divをクリア	
	$("#divTourokuCopyMeisai").hide();
	
	asDebugShowMap(xDataMap)
	$("#divTourokuCopyResult").load
		(  "../tmf410/touroku_copy_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asCopyTourokuSearch_check_CallBack(text, status);}
		);
}
function asCopyTourokuSearch_check_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    $("#CopyExplanation_Kakunin").hide();
		    $("#divTourokuCopyResult").hide();
		    $("#divTourokuCopyMeisai").hide();
		    $("#divTourokuCopyKakunin").hide();
		    $("#divArrow").hide();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("#CopyExplanation_Kakunin").hide();
		    $("#divTourokuCopyResult").hide();
		    $("#divTourokuCopyMeisai").hide();
		    $("#divTourokuCopyKakunin").hide();
		    $("#divArrow").hide();
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示
			$("#divTourokuCopyResult").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divTourokuCopyMeisai").html(text);
		    $("#divTourokuCopyMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	$("#divTourokuCopySearchFrame").hide();
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%End Sub%>
