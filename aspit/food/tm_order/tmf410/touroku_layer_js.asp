<!-- touroku_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascript_TourokuLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_TourokuLayer() 
'*  機能概要    : レイヤー読み込み時のJavaScript
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    '本部ログイン時のみ
    If apstrwkComType = CON_HONBU Then
        If xintTouroku = P_CON_LAYER_PROC_DISPLAY And apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI  Then
            'セレクトボックスの中身を取得
	        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_Layer", apblnConst_DebugMode)
	        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector_Layer", apblnConst_DebugMode)
	    End If
	End If
%>
<script type="text/javascript">
<!--
    $(function() {
        <%If xintTouroku = P_CON_LAYER_PROC_DISPLAY Then %>
            asDispSelectbox_Layer($("#hidHBTanni_Touroku" ).val());
            <%if apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then %>
                $("#idShiiresakiDisp_ExistFlg" ).val(<%=P_CON_SETTEI_NONE %>);
                $("#idBumonDisp_ExistFlg" ).val(<%=P_CON_SETTEI_NONE %>);
                $("#idOBMaintenance_ExistFlg" ).val(<%=P_CON_SETTEI_NONE %>);
            <%Elseif apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN  Then %>
                <%If apintHBDispFlg_Shiiresaki = 1 Then %>
                    $("#idShiiresakiDisp_ExistFlg" ).val(<%=CInt(aparrDataTbl(P_CON_COL_DISP_HBSELECT_FLG,0)) %>);
                <%Else %>
                    $("#idShiiresakiDisp_ExistFlg" ).val(<%=P_CON_SETTEI_NONE %>);
                <%End If %>
                <%If apintHBDispFlg_Bumon = 1 Then %>
                    $("#idBumonDisp_ExistFlg" ).val(<%=CInt(aparrDataTbl(P_CON_COL_DISP_BUMON_HBSELECT_FLG,0)) %>);
                <%Else %>
                    $("#idBumonDisp_ExistFlg" ).val(<%=P_CON_SETTEI_NONE %>);
                <%End If %>
                $("#idOBMaintenance_ExistFlg" ).val(<%=CInt(aparrDataTbl(P_CON_COL_DISP_HBCTRL_SHIIRE_FLG,0)) %>);
                
                afGetYoubi_Layer_StartDay();
                afGetYoubi_Layer_EndDay();
            <%End If %>
            asChangeSetteiLabel();
            $("div.forMessage").width("600px");
            //編集中ﾌﾗｸﾞの初期化
            asReset_ChangeMeisaiFlg();
        <%End If %>
        <%If xintTouroku = P_CON_LAYER_PROC_TOUROKU Then %>
            $("#idTourokuLayerMeisai").hide();
            //編集中ﾌﾗｸﾞの初期化
            $("#hidChangeMeisaiFlg").val('false');
            $("div.forMessage").width("600px");
            if ($("#selMeisai_Page").length == 1) {
                //明細画面リロード
                asPageMove_Meisai(document.getElementById("selMeisai_Page"));
            }
            
        <%End If %>
        
	})
	    
//-->
</script>    
<%End Sub %>

<%
Sub asCreateJSProcedure_TourokuLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSProcedure_TourokuLayer() 
'*  機能概要    : レイヤーで使用するJavaScript関数
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
%>
<script type="text/javascript">
<!--
$(function() {
     //発注分類設定単位変更時の処理
    $(".HacchuBunruiTanni_Layer").live("change", function(){
    asDispSelectbox_Layer($("*[name=rdoHacchuBunruiTanni_Layer]:checked").val());
    })
    
    //設定ボタン押下時の処理
    $(".img_button").live("click", function(){
        // 全画像ボタンをdisabled化
	    $(".img_button").attr("disabled", "true");
		
	    // name属性からどの画像ボタンが押下されたかを判断
	    var xName = $(this).attr("name");
	    switch (xName) {
	        case "imgCmdSettei_Disp_Shiire":	//◆『設定』（コマンド：表示制御・仕入先別）
            // 一番上にScrollTopさせる
			$(window).scrollTop(0);
			
			// 入力検索条件をチェック
			if (asCheckInput_SetteiOpen() == false) {break;};
			
			// 設定レイヤーの表示
			asOpenPopupSetteiLayer(<%=P_CON_SETTEI_LAYER_DISP_SHIIRE %>);
			break;
			case "imgCmdSettei_Disp_Bumon":    //◆『設定』（コマンド：表示制御・部門別）
			// 一番上にScrollTopさせる
			$(window).scrollTop(0);
							
			// 入力検索条件をチェック
			if (asCheckInput_SetteiOpen() == false) {break;};
			
			// 設定レイヤーの表示
			asOpenPopupSetteiLayer(<%=P_CON_SETTEI_LAYER_DISP_BUMON %>);
			break;
			case "imgCmdSettei_OBCtrl_Shiire":    //◆『設定』（コマンド：オーダーブックメンテナンス権限・仕入先）
			// 一番上にScrollTopさせる
			$(window).scrollTop(0);
			
			// 入力検索条件をチェック
			if (asCheckInput_SetteiOpen() == false) {break;};
			
			// 設定レイヤーの表示
			//alert('【prototype】レイヤ表示前処理(ajax)を起動します');
			asOpenPopupSetteiLayer(<%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %>);
			break;
			case "imgCmdTouroku":    //◆『登録』
			// 一番上にScrollTopさせる
			$(window).scrollTop(0);
			
			// クッキー値保存
			//alert('【prototype】クッキー値保存を行います');
			
			// 入力登録内容をチェック
			if (asCheckInput_Touroku() == false) {break;};
			
			//登録確認
			if (!confirm(MSG_COMF002)) {break;};
			
			
			if ($("#hidTourokuMode").val() == <%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %>){
			    // 登録実行
			    asLayer_Touroku(<%=P_CON_TOUROKU_LAYER_INSERT_MODE %>);
			}else{
			    //更新実行
			    asLayer_Touroku(<%=P_CON_TOUROKU_LAYER_UPDATE_MODE %>);
			}
			break;
			case "imgCmdDelete":    //◆『削除』
			// 一番上にScrollTopさせる
			$(window).scrollTop(0);
			
					
							
			//削除確認
			if (!confirm(MSG_COMF004)) {break;};
			
			//オーダーブック削除確認
			if ($("#hidOBExistFlg").val() == 1){ 
			    if (!confirm("登録済みのオーダーブックも削除されますがよろしいですか？")) {break;};
			}

			//削除実行
			asLayer_Touroku(<%=P_CON_TOUROKU_LAYER_DELETE_MODE %>);
			
			break;
			case "imgCmdTouroku_Copy":    //◆『複写登録』
			    
			    // 入力登録内容をチェック
			    if (asCheckInput_Touroku() == false) {break;};
			    
			    //hidden項目の設定
			    document.frmTouroku.hidShoriMode.value = <%=P_CON_SHORI_MODE_TOUROKU_COPY %>;
			    //disable項目の解除（submitで読み取り用）
			    $("*[name=rdoTenpoSettei_Touroku]").attr("disabled",false);
			    //submit処理
			    frmTouroku.submit();
			    break;
			
		}
		// 全画像ボタンのDisabled解除
	    $(".img_button").removeAttr("disabled");
    })

    //発注分類複写ボタン押下時の処理（登録後画面）
    $("#idcmdCopyBtn").live("click", function(){
        //hidden項目の設定
		document.frmTouroku.hidShoriMode.value = <%=P_CON_SHORI_MODE_TOUROKU_COPY %>;
		//disable項目の解除（submitで読み取り用）
		$("*[name=rdoTenpoSettei_Touroku]").attr("disabled",false);
		//submit処理
		frmTouroku.submit();
	})
	
	//閉じる前にアラート
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
 	cfClosePopup = function() {
 	    if ($("#idTourokuLayer").is(':visible')){
		    //登録レイヤ表示時→確認
		    if ($("#hidChangeMeisaiFlg").val() != undefined){
			    if ($("#hidChangeMeisaiFlg").val() == 'true') {
    				if (!confirm("編集内容が破棄されますがよろしいですか？")) {
					    return false;
				    }
			    }
		    }
		    funcOriginal();
		}else if($("#idSetteiLayer").is(':hidden')){
		    //設定レイヤが表示されていない場合（項目説明レイヤ等が表示されている場合）→レイヤを閉じる
		    funcOriginal();
		}
	}
	

    //明細変更時の処理
    $(".Touroku_Meisai").live("change", function(){
	    asOnChange_TourokuLayerMeisai();
	})
    
})

<%
'************************************************************************
'*	JS関数名    : asLayer_Touroku
'*	機能概要    : 登録処理
'*	引数        : jMode    2:新規登録　3:更新   4:削除
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asLayer_Touroku(jMode) {
	
	
	// ajaxWait画像を表示
	//alert('【prototype】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	//新規登録時→選択業態or店舗をhiddenにセット（複写登録用）
	if (jMode == <%=P_CON_TOUROKU_LAYER_INSERT_MODE %>){
	    <%'※本部ログイン時
        If apstrwkComType = CON_HONBU Then  %>
	        $("#hidHBTanni_Touroku").val($("*[name=rdoHacchuBunruiTanni_Layer]:checked").val());
	        $("#hidHBCode_Touroku").val($("#idtxtHacchuBunruiCD_Layer").val());
	        if ($("*[name=rdoHacchuBunruiTanni_Layer]:checked").val() == <%=P_CON_HB_TANNI_GYOTAI %>) {
	            $("#hidColumnNM").val($("#idGyotaiSelector_Layer option:selected ").text());
	        } else {
	            $("#hidColumnNM").val($("#idTenpoSelector_Layer option:selected " ).text());
	        }
	        if ($("*[name=rdoHacchuBunruiTanni_Layer]:checked").val() == <%=P_CON_HB_TANNI_GYOTAI %>) {
	            $("#hidColumnCD_Touroku").val($("#idGyotaiSelector_Layer option:selected ").val());
	        } else {
	            $("#hidColumnCD_Touroku").val($("#idTenpoSelector_Layer option:selected " ).val());
	        }
	    <%Else %>
	        $("#hidHBTanni_Touroku").val(<%=P_CON_HB_TANNI_TENPO %>);
	        $("#hidColumnCD_Touroku").val(<%=apintLogonTenpoCd %>);
	        $("#hidHBCode_Touroku").val($("#idtxtHacchuBunruiCD_Layer").val());
	    <%End If %>
	}
		
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , strInitialTime            : $("#hidInitialTime").val()
	    , intShoriMode              : jMode
	    //新規登録用情報
	    , intHBTanni_Shinki         : $("*[name=rdoHacchuBunruiTanni_Layer]:checked").val()
	    , intGyotai_Shinki          : $("#idGyotaiSelector_Layer" ).val()
	    , intTenpo_Shinki           : $("#idTenpoSelector_Layer" ).val()
	    //更新・削除用情報
	    , intHBTanni_Koushin        : $("#hidHacchuBunruiTanni" ).val()
	    , intColumnCD_Koushin       : $("#hidColumnCD_Touroku" ).val()
	    //共通情報
	    , intHacchuBunruiCD         : $("#idtxtHacchuBunruiCD_Layer").val()
	    , strHacchuBunruiNM         : afAjaxSearch_EscapeSJIS($("#idtxtHacchuBunruiNM_Layer").val())
	    , strStartDay               : $("#Start_Year" ).val() + "/" + $("#Start_Month" ).val() + "/" + $("#Start_Day" ).val()
	    , strEndDay                 : $("#End_Year" ).val() + "/" + $("#End_Month" ).val() + "/" + $("#End_Day" ).val()
	    , chkGyomuKbn_Hacchu        : $("*[name=chkUse_Hacchu_Layer]:checked").val()
	    , chkGyomuKbn_Zaiko         : $("*[name=chkUse_Zaiko_Layer]:checked").val()
	    , intOBTenpoSettei          : $("*[name=rdoTenpoSettei_Touroku]:checked").val()
	    
   
	}
	asDebugShowMap(xDataMap)
	$("#idTourokuLayerResult").load
		(  "../tmf410/touroku_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asLayer_Touroku_CallBack(text, status);}
		);
}
function asLayer_Touroku_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		//switch (text) {
		//case 'err':	// エラー
		//	afShowMessage("<%= MSG_ERR001%>");
		//	break;
		//case 'data_none':	// 検索データ無し
		//	afShowMessage("<%= MSG_INF007%>");
		//	break;
		//default:	// 正常終了
			// 登録処理結果Divを表示化
			$("#idTourokuLayerResult").show();
		//	break;
		//}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		cfClosePopup();
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	//asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'********************************************************************************************
'*	JS関数名    : asOpenPopupSetteiLayer
'*	機能概要    : 設定レイヤーの表示(ajax)
'*	引数        : 0:仕入先別表示設定 1:部門別表示設定 2:オーダーブックメンテナンス仕入先設定
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'********************************************************************************************
%>
    function asOpenPopupSetteiLayer(jMode) {
	    // 明細Divをクリア  
	    $("#idSetteiLayerDefault").html("");
	    $("#idSetteiLayerMeisai").html("");
	    $("#idSetteiLayer").hide();
	    
	    // ajaxWait画像を表示
	    afAjaxWaitShow()
	    
	    // 新規登録画面を非表示
	    $("#idTourokuLayer").hide();
	    
	    //--発注分類設定単位の指定
	    var xHacchuBunruiTanni
	    if ($("#hidTourokuMode").val() ==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %> ) {
	        xHacchuBunruiTanni = $("*[name=rdoHacchuBunruiTanni_Layer]:checked").val();
	    } else if ($("#hidTourokuMode").val()==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN %>) {
	        xHacchuBunruiTanni = $("#hidHBTanni_Touroku").val();
	    }
	    
	    //--選択店舗の指定
	    var xSelectedTenpo
	    if ($("#hidTourokuMode").val() ==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %> ) {
	        xSelectedTenpo = $("#idTenpoSelector_Layer").val();
	    } else if ($("#hidTourokuMode").val()==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN %>) {
	        if (xHacchuBunruiTanni == <%=P_CON_HB_TANNI_TENPO %>){
	            xSelectedTenpo = $("#hidColumnCD_Touroku").val();
	        }
	    }
	    
	    //--店舗名の設定
	    var xTenpoName
	    if ($("#hidTourokuMode").val() ==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %> ) {
	        xTenpoName = afAjaxSearch_EscapeSJIS($("#idTenpoSelector_Layer option:selected").text());
	    } else if ($("#hidTourokuMode").val()==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN %>) {
	        xTenpoName = afAjaxSearch_EscapeSJIS($("#idxColumnNM_Touroku").text());
	    }
	    
	    //--業態CDの指定
	    var xSelectedGyotai
	    if ($("#hidTourokuMode").val() ==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %> ) {
	        xSelectedGyotai = $("#idGyotaiSelector_Layer").val();
	    } else if ($("#hidTourokuMode").val()==<%=P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN %>) {
	        if (xHacchuBunruiTanni == <%=P_CON_HB_TANNI_GYOTAI %>){
	            xSelectedGyotai = $("#hidColumnCD_Touroku").val();
	        }
	    }
	    
	    // Ajax実行
	    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	    // ⇒英数字のみの項目をエスケープするべきではありません
	    var xDataMap = {
		      strLogName                : "<% = apstrLogName %>"
		    , strKitenDay               : "<% = apstrKitenDay %>"
		    , intFcMode                 : "<% = apintFcMode %>"
		    , strInitialTime            : $("#hidInitialTime").val()
		    , intSetteiMode             : jMode
		    , intShoriMode              : <%=P_CON_SETTEI_LAYER_OPEN_MODE %>
		    , intTourokuMode            : $("#hidTourokuMode").val()
		    , intHacchuBunruiTanni      : xHacchuBunruiTanni 
		    , strTenpo                  : xSelectedTenpo
		    , strTenpoNM                : xTenpoName
		    , intGyotai                 : xSelectedGyotai
		    , intHacchuBunruiCD         : $("#idtxtHacchuBunruiCD_Layer").val()
		    
		    
	    }
	    asDebugShowMap(xDataMap)
	    $("#idSetteiLayerDefault").load
		    (  "../tmf410/settei_layer_ajax.asp"
		      , xDataMap
		      , function(text, status) {asOpenPopupSetteiLayer_CallBack(text, status);}
		    );
    }
    function asOpenPopupSetteiLayer_CallBack(text, status) {
	    // セッション切れチェック
	    if (!csSessionCheck_Ajax(text)) {return;}
	    // 処理結果確認
	    if (status == "success") {
		    // レイヤーを表示
		    afShowLayer("idSetteiLayer");
		    $("#idPopupBackgroundWrapper").removeClass("PopupBackgroundWrapper").addClass("PopupBackgroundWrapper_SetteiLayer");
	    } else {
		    // ajaxエラー
		    afShowMessage("<%= MSG_ERR001%>");
		    <%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		    $("#divMeisai").html(text);
		    $("#divMeisai").show();
		    <%End If%>
	    }
	    // 検索条件入力部非表示化
	    //asSetKensakuDisplay(0);
	    // ajaxWait画面非表示化
	    afAjaxWaitHide();
    }
    
<%
'************************************************************************
'*	JS関数名    : afGetYoubi_Layer_StartDay
'*	機能概要    : 曜日の取得（レイヤー・開始日）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
    function afGetYoubi_Layer_StartDay(){
		cfSetWeekdayName_ById("Start_Year","Start_Month","Start_Day","Start_Youbi");
		asOnChange_TourokuLayerMeisai();
    }

<%
'************************************************************************
'*	JS関数名    : afGetYoubi_Layer_EndDay
'*	機能概要    : 曜日の取得（レイヤー・終了日）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
    function afGetYoubi_Layer_EndDay(){
		cfSetWeekdayName_ById("End_Year","End_Month","End_Day","End_Youbi");
		asOnChange_TourokuLayerMeisai();
    }

<%
'************************************************************************
'*	JS関数名    : asDispSelectbox_Layer
'*	機能概要    : レイヤーの業態セレクト・店舗セレクトの表示切替
'*	引数        : 0:業態セレクト　0以外:店舗セレクト
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
    function asDispSelectbox_Layer(vFlg) {
	    $("#GyotaiSelect_Area").hide();
	    $("#TenpoSelect_Area").hide();
	    if (vFlg == 0){
	        //業態セレクトを表示
	   	    $("#GyotaiSelect_Area").show();
	   	    //OBメンテナンス・店舗設定用エリアを非表示
	   	    $(".OBCtrl_Tenpo_SetteiArea").hide();
        }else{
            //店舗セレクトを表示
      	    $("#TenpoSelect_Area").show();
      	    //OBメンテナンス・店舗設定用エリアを表示
	   	    $(".OBCtrl_Tenpo_SetteiArea").show();    
        }
    }

<%
'************************************************************************
'*	JS関数名    : asReset_ChangeMeisaiFlg
'*	機能概要    : 登録レイヤー　編集中判断ﾌﾗｸﾞの初期化処理
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asReset_ChangeMeisaiFlg(){
    var xAllLoaded;
    
    //セレクトを読み込むのを待つ
    xAllLoaded = true;
    
	if ($("#idGyotaiSelector_Layer").attr("disabled")){
        xAllLoaded = false;
	}
	if ($("#idTenpoSelector_Layer").attr("disabled")){
        xAllLoaded = false;
	}

    if (!xAllLoaded) {
        setTimeout('asReset_ChangeMeisaiFlg()',100);
	    return;
    }
    
    $("#hidChangeMeisaiFlg").val('false');
}

<%
'************************************************************************
'*	JS関数名    : asOnChange_TourokuLayerMeisai
'*	機能概要    : 登録レイヤー　明細変更時の処理
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asOnChange_TourokuLayerMeisai(){
    $("#hidChangeMeisaiFlg").val('true');
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Touroku
'*	機能概要    : 登録内容の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_Touroku(){
	//alert('【prototype】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。');
	
	//◆発注分類コード
	//--必須チェック
	if (!cfValidateIsBlank_ById("idtxtHacchuBunruiCD_Layer", "発注分類コード")) {
		return false;
	}
	//--コードチェック
	if (!cfValidateIsCode_ById("idtxtHacchuBunruiCD_Layer", 1)) {
		return false;
	}
	//◆発注分類名称
	//--必須チェック
	if (!cfValidateIsBlank_ById("idtxtHacchuBunruiNM_Layer", "発注分類名称")) {
		return false;
	}
	//--バイト数チェック
	if (!cfValidateZenkakuLength_ById("idtxtHacchuBunruiNM_Layer", 20)) {
		return false;
	}
	//◆使用期間
	//--開始日・妥当性チェック
	if (!($("#Start_Year").val()=="" && $("#Start_Month").val() =="99" && $("#Start_Day").val() == "99")){
	    if (!cfValidateIsDate_ById("Start_Year", "Start_Month", "Start_Day")) {
		    return false;
	    }
	}
	//--終了日・妥当性チェック
	if (!($("#End_Year").val()=="" && $("#End_Month").val() =="99" && $("#End_Day").val() == "99")){
	    if (!cfValidateIsDate_ById("End_Year", "End_Month", "End_Day")) {
		    return false;
	    }
	}
	//--日付大小チェック
	if (!($("#Start_Year").val()=="" && $("#Start_Month").val() =="99" && $("#Start_Day").val() == "99") && !($("#End_Year").val()=="" && $("#End_Month").val() =="99" && $("#End_Day").val() == "99")){
	    if (!cfValidateDateCompare_ById("Start_Year", "Start_Month", "Start_Day","End_Year", "End_Month", "End_Day")) {
		    return false;
	    }
	}
	//◆仕様業務区分
	//--必須チェック
	if (!$("#chkUse_Hacchu_Layer").is(':checked') && !$("#chkUse_Zaiko_Layer").is(':checked')){
	    alert("使用業務区分を設定してください");
	    $("#chkUse_Hacchu_Layer").focus();
	    return false;
	}
	
	
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_SetteiOpen
'*	機能概要    : 設定ボタン押下時の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_SetteiOpen(){
    //◆発注分類コード
	//--必須チェック
	if (!cfValidateIsBlank_ById("idtxtHacchuBunruiCD_Layer", "発注分類コード")) {
		return false;
	}
	//--コードチェック
	if (!cfValidateIsCode_ById("idtxtHacchuBunruiCD_Layer", 1)) {
		return false;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeSetteiLabel
'*	機能概要    : 設定ボタン・設定あり／設定無しの切り替え
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChangeSetteiLabel() {
    if ($("#idShiiresakiDisp_ExistFlg" ).val() == <%=P_CON_SETTEI_EXIST %>){
        $("#idDispShiiresakiLbl").text("設定有り");
    } else {
        $("#idDispShiiresakiLbl").text("設定無し");
    }
    if ($("#idBumonDisp_ExistFlg" ).val() == <%=P_CON_SETTEI_EXIST %>){
        $("#idDispBumonLbl").text("設定有り");
    } else {
        $("#idDispBumonLbl").text("設定無し");
    }
    if ($("#idOBMaintenance_ExistFlg" ).val() == <%=P_CON_SETTEI_EXIST %>){
        $("#idOBMaintenanceLbl").text("設定有り");
    } else {
        $("#idOBMaintenanceLbl").text("設定無し");
    }
}

<%
'************************************************************************
'*	JS関数名    : asLockKeyObject
'*	機能概要    : キー項目設定オブジェクトの活性／非活性の切り替え
'*	引数        : vFlg  0:活性化    0以外:非活性化
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asLockKeyObject(vFlg) {
    if (vFlg == 0){
        //◆活性化
        //--発注分類単位ラジオボタン
        $("*[name=rdoHacchuBunruiTanni_Layer]").attr('disabled', false);
        //--セレクトボックス
        $("#idGyotaiSelector_Layer").attr('disabled', false);
        $("#idTenpoSelector_Layer").attr('disabled', false);
        //--発注分類コード
        $("#idtxtHacchuBunruiCD_Layer").removeAttr("disabled");
		$("#idtxtHacchuBunruiCD_Layer").removeClass("txtDisabled");
    
    }else{
        //◆非活性化
        //--発注分類単位ラジオボタン
        $("*[name=rdoHacchuBunruiTanni_Layer]").attr('disabled', true);
        //--セレクトボックス
        $("#idGyotaiSelector_Layer").attr('disabled', true);
        $("#idTenpoSelector_Layer").attr('disabled', true);
        //--発注分類コード
        $("#idtxtHacchuBunruiCD_Layer").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD_Layer").addClass("txtDisabled");
    }

}

//-->
</script>    
<%End Sub %>