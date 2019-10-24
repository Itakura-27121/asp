<!-- support_js_jisseki.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Support_Jisseki()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Support_Jisseki() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	'--------------------------------------------------
	' パターン設定画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'If  apstrComType <> CON_TENPO Then
		'店舗セレクトボックスを利用
		Call asIncludeTenpoSelectHeader_Param("idTenpoSelector_JissekiSettei", apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call asIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)	
	    
	    '店舗セレクトボックスを利用（実績元用）
	    Call asIncludeTenpoSelectHeader_Param("idTenpoSelector_JissekiMoto", apblnConst_DebugMode)
	'End If
	
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
	
	'店舗発注分類セレクトボックス・検索レイヤーを利用
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	Call csIncludeHacchuBunruiTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>
var apDateFrom;
var apDateTo;
var apKensakuParameter_Jisseki;
var apMeisaiParameter_Jisseki;
var apTanaCal;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter_Jisseki = cfCreateParameterObj("frmKensaku_Jisseki");
	apMeisaiParameter_Jisseki = cfCreateParameterObj();
	
	<%'DateObj取得 '%>
	apDateFrom = cfCreateDateObj("dateDateFrom", "対象期間(From)");
	apDateTo = cfCreateDateObj("dateDateTo", "対象期間(To)");

	<%'カレンダー初期化処理'%>
	
	apTanaCal = cfGetTgCalenderObj(G_CON_TG_URIAGE_JISSEKI_KINGAKU);
	apTanaCal.strCalenderId	 = "";
	apTanaCal.intFcMode		 = <% = apintFcMode %>;
	apTanaCal.intTenpoKbn	 = <% = apintTenpoKbn %>;
	apTanaCal.strKitenDay	 = "<% = apstrKitenDay %>";
	apTanaCal.strKigyoId	 = "idSelect_Common_LogonKigyoCd";
	apTanaCal.strTenpoId	 = "idTenpoSelector_JissekiMoto";
	apTanaCal.strNameFrom	 = "対象期間FROM";
	apTanaCal.strIdFromY	 = "dateDateFrom_Y";
	apTanaCal.strIdFromM	 = "dateDateFrom_M";
	apTanaCal.strIdFromD	 = "dateDateFrom_D";
	apTanaCal.intMinYearFrom = <% = cfYear(apstrKitenDay) - 1 %>;
	apTanaCal.intMaxYearFrom = <% = cfYear(apstrKitenDay) %>;
	apTanaCal.callbackFrom	 = apDateFrom.setWeekName;
	apTanaCal.strNameTo		 = "対象期間TO";
	apTanaCal.strIdToY		 = "dateDateTo_Y";
	apTanaCal.strIdToM		 = "dateDateTo_M";
	apTanaCal.strIdToD		 = "dateDateTo_D";
	apTanaCal.intMinYearTo	 = <% = cfYear(apstrKitenDay) - 1 %>;
	apTanaCal.intMaxYearTo	 = <% =  cfYear(apstrKitenDay) %>;
	apTanaCal.callbackTo	 = apDateTo.setWeekName;	
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
	
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
		
		    //---------------------------------------------------
            //   複写・実績共通処理
            //---------------------------------------------------
			case "imgCmdSupportCancel":	// 『マスタ作成支援中止』（コマンド）
				// 処理モードをセット
	            if (!confirm("マスタ作成支援を中止しますが、よろしいですか？")) {
		            break;
                }
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_MEISAI%>");
				frmReload.submit();
				break;
				
			case "imgCmdUpdate_Jisseki":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch_Jisseki()) {
					break;
				}

				<%'明細更新実行 '%>
				asUpdate_Meisai_Jisseki(<%=P_CON_UPDATE_PHASE_CHECK%>);			
				
				break;
				
			case "imgReturnStep":   //『前のステップへ戻る』（ボタン）
			
                if (document.getElementById('divJisseki').style.display == 'block'){
                //実績
                    
                    var xStepMode = $("#intStepMode").val();
                    switch (xStepMode) {
                    case "1":
                        break;
                     case "2":
                        //ステップ2→ステップ1
                        asStepImageChange_Jisseki(1);
                        break;
                    case "3":
                        //ステップ3→ステップ2
                        asStepImageChange_Jisseki(2);
                        break;
                    case "4":
                        //ステップ4→ステップ3
                        asStepImageChange_Jisseki(3);
                        break;
                    case "5":
                        //ステップ5→ステップ4
                         asStepImageChange_Jisseki(4);
                        break;
                    }
                
                }else{
                //複写
                     var xStepMode = $("#intStepMode").val();
                    switch (xStepMode) {
                    case "1":
                        break;
                     case "2":
                        //ステップ2→ステップ1
                        asStepImageChange_Fukusha(1);
                        break;
                    case "3":
                        //ステップ3→ステップ2
                        asStepImageChange_Fukusha(2);
                        break;
                    case "4":
                        //ステップ4→ステップ3
                        asStepImageChange_Fukusha(3);
                        break;
                    case "5":
                        //ステップ5→ステップ4
                         asStepImageChange_Fukusha(4);
                        break;
                    }               
                }
                
			    break;

		    //---------------------------------------------------
            //   実績個別処理
            //---------------------------------------------------
			
	        //------------------------------------
	        //     STEP1
	        //------------------------------------	
			case "imgJisseiki":	// 『実績』（ボタン）
		        asStepImageChange_Jisseki(2);
		        $("#divStep5_Fukusha").html("");
                break;			

	        //------------------------------------
	        //     STEP2
	        //------------------------------------
	        case "imgSetteiTenpoKakutei":	    // 『設定対象店舗確定』（ボタン）
	            asStepImageChange_Jisseki(3);
	            break;
      
	            
	        //------------------------------------
	        //     STEP3
	        //------------------------------------
	        case "imgJissekiMotoTenpoKakutei":	// 『実績元情報確定』（ボタン）
	            
	            //入力チェック
				<%'入力検索条件を検証する '%>
				if (!afValidateInput_Step3()) {
					break;
				}	            
	            
	            asUpdate_Anzen();
	            break;
	            
			case "imgDateFrom_Calender":	<%' 『対象期間(From)』（カレンダー） '%>
				apTanaCal.showFrom();
				break;
			case "imgDateTo_Calender":	    <%' 『対象期間(To)』（カレンダー） '%>
				apTanaCal.showTo();
				break;		            
					                 
	        //------------------------------------
	        //     STEP4
	        //------------------------------------
	        case "imgShokuzaiKakutei":	        // 『食材絞込み条件確定』（ボタン）
	        
	            //入力チェックいろいろ
				<%'入力検索条件を検証する '%>
				if (!afValidateInput_Jisseki()) {
					break;
				}
	            
				<%'検索実行 '%>
				asMeisaiSearch_Jisseki();
				asStepImageChange_Jisseki(5);
					            
	            break; 

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdShohin]").show();
    $("img[name=imgCmdSupportCancel]").show();
	
	
	<%'カレンダーの設定 '%>
	$("#dateDateFrom_Y, #dateDateFrom_M, #dateDateFrom_D").change(apDateFrom.setWeekName);
	$("#dateDateTo_Y, #dateDateTo_M, #dateDateTo_D").change(apDateTo.setWeekName);
	apDateFrom.setWeekName();
	apDateTo.setWeekName();	

	<%'コード・指定方法 '%>
	$("input[name=intShiteiMethod]").click(asChangeCodeShiteiMethod);
	
    //発注支援方式変更時
    $(document).on('change', '.clsShienKubun', function() {
        var xId = $(this).attr('id');
        var xIdx = xId.substring(xId.lastIndexOf('_') + 1);
        
        if( $("#hidHacchuShienKubun").val() == "<% = P_CON_COL_SHIEN_KUBUN_HACCHUTEN %>" ){
        	asjOnChangeHatchuShienHoshiki(xIdx);
        }else{
        	asjOnChangeHatchuShienHoshiki_syukan(xIdx);
        }
    });	
	
		
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	
	// 初期表示メッセージを表示
    if (<%= apstrWkComType%> == <%= CON_HONBU%>) {
    //本部ログイン
        asStepImageChange_Jisseki(1);
    }else if(<%= apstrWkComType%> == <%=CON_TENPO%> && <%=apintSyukanHituyouAvailableFlg%> == 1 ){
    //店舗ログイン
        asStepImageChange_Jisseki(3);
	}else{
		$("#divStepImg").hide();
	    //店舗ログインかつ週間必要が使えない場合は処理を抜ける（複写不可のため）
	    afShowMessage("<%= MSG_TMFJ70_INF003%>");
    }
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%
'************************************************************************
'*	JS関数名    : asStepImageChange
'*	機能概要    : ステップ画像・ボタン表示非表示を切り替え
'*	引数        : vFlg      ：ステップ数
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asStepImageChange_Jisseki(vFlg) {
    switch(vFlg) {
        case 1:     //ステップ1
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_ON%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_DEFAULT_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_DEFAULT_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_DEFAULT_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_DEFAULT_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "none");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate_Jisseki]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'block';
            document.getElementById('divJisseki').style.display = 'none';

            $("#intStepMode").val(1);
           break;
        case 2:     //ステップ2
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_ON%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate_Jisseki]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divJisseki').style.display = 'block';
            
            document.getElementById('divStep2_Jisseki').style.display = 'block';
            document.getElementById('divStep3_Jisseki').style.display = 'none';
            document.getElementById('divStep4_Jisseki').style.display = 'none';
            document.getElementById('divStep5_Jisseki').style.display = 'none';
            $("#intStepMode").val(2);
            break;
        case 3:     //ステップ3
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_ON%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
                       
            if (<%= apstrWkComType%> == <%= CON_HONBU%>) {
            //本部ログイン時
        	    $("img[name=imgReturnStep]").css("display", "block");
           }else{
            //店舗ログイン時
                $("img[name=imgReturnStep]").css("display", "none");
            }            

        	//コマンドボタン
        	$("img[name=imgCmdUpdate_Jisseki]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divJisseki').style.display = 'block';
            
            document.getElementById('divStep2_Jisseki').style.display = 'none';
            document.getElementById('divStep3_Jisseki').style.display = 'block';
            document.getElementById('divStep4_Jisseki').style.display = 'none';
            document.getElementById('divStep5_Jisseki').style.display = 'none';
            $("#intStepMode").val(3);
            break;
         case 4:     //ステップ4
            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_ON%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_OFF%>'
        	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate_Jisseki]").css("display", "none");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divJisseki').style.display = 'block';
            
            document.getElementById('divStep2_Jisseki').style.display = 'none';
            document.getElementById('divStep3_Jisseki').style.display = 'none';
            document.getElementById('divStep4_Jisseki').style.display = 'block';
            document.getElementById('divStep5_Jisseki').style.display = 'none';       
            $("#intStepMode").val(4);
            break;
         case 5:     //ステップ5

            //ステップ画像
            document.imgStep1.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP1_OFF%>'
            document.imgStep2.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP2_OFF%>'
            document.imgStep3.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP3_OFF%>'
            document.imgStep4.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_OFF%>'
            document.imgStep5.src = '<%=G_CON_IMG_ICON_SUPPORT_STEP5_ON%>'
       	$("img[name=imgReturnStep]").css("display", "block");
        	//コマンドボタン
        	$("img[name=imgCmdUpdate_Jisseki]").css("display", "block");
            //div領域
            document.getElementById('idCommonMessageBlock').style.display = 'none';
            document.getElementById('divStep1').style.display = 'none';
            document.getElementById('divJisseki').style.display = 'block';
            
            document.getElementById('divStep2_Jisseki').style.display = 'none';
            document.getElementById('divStep3_Jisseki').style.display = 'none';
            document.getElementById('divStep4_Jisseki').style.display = 'none';
            document.getElementById('divStep5_Jisseki').style.display = 'block';
            $("#intStepMode").val(5);
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Anzen
'*  機能概要    : 設定店舗の安全値を更新
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asUpdate_Anzen() {

    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JISSEKI_KAKUTEI %>);
    
 	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter_Jisseki.getDataMap();
	xDataMap["idAnzenchi"] = $("#idAnzenchi").val();
	xDataMap["idAnzenKbn"] = $("#idAnzenKbn").val();
	
	xDataMap["dateDateFrom"] = $("#dateDateFrom_Y").val() + '/' + $("#dateDateFrom_M").val() + '/' + $("#dateDateFrom_D").val();
	xDataMap["dateDateTo"] = $("#dateDateTo_Y").val() + '/' + $("#dateDateTo_M").val() + '/' + $("#dateDateTo_D").val();
	
	$("#divDummy").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	$("#divDummy").load
		(  "../tmfj70/support_ajax_jisseki.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Anzen_CallBack(text, status);}
		);

}

//安全値取得(コールバック)
function asUpdate_Anzen_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
		if (status == "success") {
		
		
		    switch ($("#hidTanaoroshiCheckResult").val() - 0) {
		    case <% = P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_FROM %>:
		    //棚卸日FROMチェックエラー
		        alert("棚卸日を入力してください。");
		        $("#dateDateFrom_Y").focus();
		        break;
		    case <% = P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_TO %>:
		    //棚卸日FROMチェックエラー
		        alert("棚卸日を入力してください。");
		        $("#dateDateTo_Y").focus();
		        break;		    
		   
		    default:
		    
		        switch ($("#hidMeisaiSearchResult").val() - 0) {
		        case <% = G_CON_RESULT_CODE_NG %>:
                //NG
                    <%' エラー '%>
                    document.getElementById('divStep3_Jisseki').style.display = 'none';
                    afShowMessage("<%= MSG_ERR001 %>");
		            break;
		        default:
		            asStepImageChange_Jisseki(4);
		            break;
		        }
		        break;
		    }
            
		}else{
		    <%' ajaxエラー '%>
		    afShowMessage("<%= MSG_ERR001%>");
		
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}

}
<%'
'************************************************************************
'*  JS関数名    : asLoadAnzenData
'*  機能概要    : 設定対象店舗の変更時処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asLoadAnzenData() {

    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_SETTEITENPO %>);
 	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter_Jisseki.getDataMap();
	<%' 明細Divをクリア '%>
	$("#divAnzen").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	$("#divAnzen").load
		(  "../tmfj70/support_ajax_jisseki.asp"
		  , xDataMap
		  , function(text, status) {afLoadAnzen_CallBack(text, status);}
		);

}

//安全値取得(コールバック)
function afLoadAnzen_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
	
		if (status == "success") {

		    //エラー時の処理
		    if ($("#hidMeisaiSearchResult").val() - 0 == <% = G_CON_RESULT_CODE_NG %>) {
            //NG
                <%' エラー '%>
                afShowMessage("<%= MSG_ERR001 %>");
                $("#divStep1").html("");
		    }
		
		}else{
		
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}

}
<%'
'************************************************************************
'*  JS関数名    : asLoadTaishoDate
'*  機能概要    : 実績元店舗の変更時処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asLoadTaishoDate() {

    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JISSEKITENPO %>);

 	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter_Jisseki.getDataMap();
	  
	<%' 明細Divをクリア '%>
	$("#divTaishoKikan").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	$("#divTaishoKikan").load
		(  "../tmfj70/support_ajax_jisseki.asp"
		  , xDataMap
		  , function(text, status) {afLoadTaishoDate_CallBack(text, status);}
		);    


}

//対象期間取得(コールバック)
function afLoadTaishoDate_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {
		return;
	} else {
	
		if (status == "success") {
		
             if ($("#hidMeisaiSearchResult").val() - 0 == <% = G_CON_RESULT_CODE_NG %>) {
            //NG
               document.getElementById('divStep3_Jisseki').style.display = 'none';
                 <%' エラー '%>
                 afShowMessage("<%= MSG_ERR001 %>");
                 $("#divStep1").html("");
             }else{
	            //曜日セット
	            apDateFrom.setWeekName();
	            apDateTo.setWeekName();	
             }
            
		}else{
		    <%' ajaxエラー '%>
		    afShowMessage("<%= MSG_ERR001%>");
		
			if (window.console) {
			    window.console.log(text);
		    }
		}
	}
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_Jisseki
'*  機能概要    : 食材絞込み条件確定実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asMeisaiSearch_Jisseki() {

	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divStep5_Jisseki").hide();
	$("img[name=imgCmdUpdate_Jisseki]").hide();
	
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()

	<%' 検索条件表示用 '%>
	$("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
	
	$("#idTenpoMeisho_JissekiSettei").val($("#idTenpoSelector_JissekiSettei option:selected").text());
	$("#idTenpoMeisho_JissekiMoto").val($("#idTenpoSelector_JissekiMoto option:selected").text());
    $("#idShiiresakiMeisho").val($("#idShiiresakiSelector option:selected").text());
    $("#idHattyuBunruiMeisho").val($("#idHacchuBunruiSelector option:selected").text());
    $("#idDaiBunruiMeisho").val($("#idDaiBunruiSelector option:selected").text());
    $("#idDateFrom_W").val($("#dateDateFrom_W").text());
    $("#idDateTo_W").val($("#dateDateTo_W").text());


	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter_Jisseki.getDataMap();
	xDataMap["idAnzenchi"] = $("#idAnzenchi").val();
	xDataMap["idAnzenKbn"] = $("#idAnzenKbn").val();
	xDataMap["dateDateFrom"] = $("#dateDateFrom_Y").val() + '/' + $("#dateDateFrom_M").val() + '/' + $("#dateDateFrom_D").val();
	xDataMap["dateDateTo"] = $("#dateDateTo_Y").val() + '/' + $("#dateDateTo_M").val() + '/' + $("#dateDateTo_D").val();
	xDataMap["intAnzenKubun"] = $("#intAnzenKubun").val();

	
	<%' 明細Divをクリア '%>
	$("#divStep5_Jisseki").html("");
	
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divStep5_Jisseki").load
		(  "../tmfj70/support_ajax_jisseki.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_Jisseki_CallBack(text, status);}
		);
}
function asMeisaiSearch_Jisseki_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}

	
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divStep5_Jisseki").show();
			$("img[name=imgCmdUpdate_Jisseki]").show();
			
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
	
			apMeisaiParameter_Jisseki.initialize();
			apMeisaiParameter_Jisseki.addFormDefById("intCurrentPage");
			apMeisaiParameter_Jisseki.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter_Jisseki.addFormDefById("strWorkCreateDate");
			apMeisaiParameter_Jisseki.addFormDefById("lngRecordCnt");
			apMeisaiParameter_Jisseki.addFormDefById("hidCurrentPage");
			apMeisaiParameter_Jisseki.addFormDefById("hidMaxPage");
			apMeisaiParameter_Jisseki.addFormDefById("strSourceId");
			apMeisaiParameter_Jisseki.addFormDefById("intShoriMode");
			apMeisaiParameter_Jisseki.addFormDefById("idTenpoSelector_JissekiSettei");
			apMeisaiParameter_Jisseki.addFormDefById("idTenpoSelector_JissekiMoto");
			apMeisaiParameter_Jisseki.addFormDefById("idKijunNissu");
	
			apMeisaiParameter_Jisseki.addFormDefById("idKijunNissu");
			apMeisaiParameter_Jisseki.addFormDefById("idUriageNissu");
			apMeisaiParameter_Jisseki.addFormDefById("idUriageKingaku");
			apMeisaiParameter_Jisseki.addFormDefById("idKikanNissu");
			apMeisaiParameter_Jisseki.addFormDefById("idAnzenchi");
			apMeisaiParameter_Jisseki.addFormDefById("idAnzenKbn");
			apMeisaiParameter_Jisseki.addFormDefById("idKijunUriageKingaku");
			apMeisaiParameter_Jisseki.addFormDefById("idTenpoCd");

			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter_Jisseki.addFormDefById("strShokuzaiCode_" + xIdx);
				apMeisaiParameter_Jisseki.addFormDefById("txtTeiryo_" + xIdx);
				apMeisaiParameter_Jisseki.addFormDefById("intShienKubun_" + xIdx);
				apMeisaiParameter_Jisseki.addFormDefById("hidPatternCd_" + xIdx);
				apMeisaiParameter_Jisseki.addFormDefById("hidTeiryosu_HacchuTanni_" + xIdx);
			}
		
			asConsoleLog("明細ParameterObjの初期化完了");
			break;

		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divStep5_Jisseki").html(text);
		$("#divStep5_Jisseki").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		
		if (window.console) {
			window.console.log(text);
		}
	}
	
	
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Jisseki
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_Jisseki(){
	
	//G_CON_SHITEI_METHOD_VALUE					= 1		'値指定
	//G_CON_SHITEI_METHOD_RANGE					= 4		'範囲指定

	
	<%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku_Jisseki input[name=intShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
    case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":

		$xObj = $("#strCodeFrom");
		$xObj2 = $("#strCodeTo");
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
	    $xObj = $("#strCode");
	    $xObj2 = $("#strCodeTemp");
	    cfValidateSQL_jQueryObj($xObj);
	    cfConvertToHankaku_jQueryObj($xObj);
	    <%'空白削除・配列に分解'%>
	    var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
	    xArray = _.filter(xArray, function(str) {return (str != "")});
	    $xObj.val(xArray.join("\n"));
	    for (var xIdx in xArray) {
	        var xTempValue = xArray[xIdx].trim();
	        if (xTempValue != "") {
	            $xObj2.val(xTempValue);
	            if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
	                $xObj.focus();
	                return false;
	            }
	        } else {
	            xArray.splice(xIdx, 1);
	        }
	    }
	    if (xArray.length > <%=P_CON_MAX_CODE_MULTIPLE%>) {
	        alert("<%=P_CON_MAX_CODE_MULTIPLE%>件まで指定可能です");
	        $xObj.focus();
	        return false;
	    }
	    $xObj.val(xArray.join("\n"));
	    break;
	}
	
	
	
	<%'名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strShokuzaiMeisho");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	
	<%'発注支援方式　未選択チェック '%>
	if ($('#chkMisettei').prop('checked') == false 
	&& $('#chkKotei').prop('checked') == false 
	&& $('#chkRendo').prop('checked') == false 
	&& $('#chkYosoku').prop('checked') == false 
	&& $('#chkTaishogai').prop('checked') == false) {
	
	    alert('発注支援方式を選択してください');
	    return false;
	}	

	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Jisseki
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_Step3(){
var $xObj;
	
    //対象期間の日付チェック・大小チェック
 	<%'更新日付：日付妥当性チェック・大小比較チェック '%>
	var $xFromY = $("#dateDateFrom_Y");
	var $xFromM = $("#dateDateFrom_M");
	var $xFromD = $("#dateDateFrom_D");
	var $xToY = $("#dateDateTo_Y");
	var $xToM = $("#dateDateTo_M");
	var $xToD = $("#dateDateTo_D");
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}
		if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				return false;
			}
		}
	} 
    
    
    //安全日数/安全率のチェック
	if ($("#idAnzenchi").val() != "") {

         $xObj = $("#idAnzenchi");
         
        //全角文字から半角文字へ変換
        if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
	        return false;
        }

        //数値チェック
        if (!cfValidateIsCode_jQueryObj($xObj,0)) {
	        return false;
        }
	        
	    if ($("#idAnzenKbn").val() == <%= G_CON_ANZEN_DAY%>) {
	    //安全日数チェック(0以上9以下)
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 1, 0)) {
		        return false;
	        }	        
    	
	    }else{
	    //安全率チェック(0以上99以下)
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 2, 0)) {
		        return false;
	        }        
	    }
	}
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力項目を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function afValidateInput_MeisaiSearch_Jisseki() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;


    $xObj = $("#idKijunUriageKingaku");
    //必須チェック
	if (!cfValidateIsBlank_jQueryObj($xObj,'基準売上金額')) {
        return false;
	}
	
    //全角文字から半角文字へ変換
    if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
        return false;
    }		                
    
    if (!cfValidateMinus_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
        return false;
    }	

	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        switch ($("#intShienKubun_" + xIdx).val()) {
            case "1":   //定量(売上連動)
            case "5":   //定量(固定)
		        <%'定量数：数値チェック(6,0) '%>
		        $xObj = $("#txtTeiryo_" + xIdx);
		        if (!cfValidateIsBlank_jQueryObj($xObj,'定量数')) {
			        return false;
		        }
		        
                //全角文字から半角文字へ変換
                if (!cfConvertToHankaku_jQueryObj($xObj,0)) {
	                return false;
                }		        
		        
		        if (!cfValidateMinus_jQueryObj($xObj)) {
			        return false;
		        }
		        if (!cfValidateIsNumeric2_jQueryObj($xObj, 6, 0)) {
			        return false;
		        }
                break;
            default:
        }
	}
	return true;
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asReDisplay_MeisaiSearch_Jisseki(vObj) {

	
	if (vObj != undefined) {
	
	    $("#strSourceId").val(vObj.id);
	    
	    switch (vObj.id) {
	    case "imgIkkatsu_Settei":   <%'一括設定'%>
	        if ($("#intShienKubun_Ikkatsu").val() == "<% = P_CON_SHIEN_KUBUN_SENTAKUNASHI %>") {
	            alert("発注支援方式を選択してください");
	            return;
	        }
	        break;
	    case "imgIkkatsu_Hanei":	<%'一括反映'%>
	        //入力チェックなし
	        break;
	    default:
	        <%'入力値を検証する '%>
	        if (!afValidateInput_MeisaiSearch_Jisseki()) {
	        	if (vObj.tagName.toLowerCase() == "select") {
		            vObj.value = vObj.prevValue;
		        }
		        return;
	        }	
	        break;
        }

		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_JOKENKAKUTEI %>);
			$("#hidCurrentPage").val(1);
			break;
		case "imgSaikeisan":	            <%'再計算'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_SAIKEISAN %>);
			$("#hidCurrentPage").val(1);
			break;
		case "imgSiborikomiJikko":	        <%'明細絞込み実行'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_SHIBORIKOMIJIKKO %>);
			$("#hidCurrentPage").val(1);
			break;
		case "imgSiborikomiKaijo":	        <%'明細絞込み解除'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_SHIBORIKOMIKAIJO %>);
		    $("#hidCurrentPage").val(1);
		    <%'明細絞込み解除の場合は、絞込み条件部の情報もリセットする'%>
		    $("#intShienKubun_Shiborikomi").val(<% = P_CON_SHIEN_KUBUN_SENTAKUNASHI %>);
		    $("#chkSetteiSa").prop("checked",false);
			break;			
		case "imgIkkatsu_Settei":	        <%'一括設定'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_IKKATSUSETTEI %>);
		    $("#hidCurrentPage").val(1);
			break;			
		case "imgIkkatsu_Hanei":	<%'一括反映'%>
		    $("#intShoriMode").val(<% = P_CON_JISSEKI_MODE_IKKATSUHANEI %>);
		    $("#hidCurrentPage").val(1);
			break;			
		}
	}
	
	
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divStep5_Jisseki").hide();
	$("img[name=imgCmdUpdate_Jisseki]").hide();
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%' パラメータ取得 '%>
	<%'apMeisaiParameter_Jissekiの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	
	var xDataMap = apMeisaiParameter_Jisseki.getDataMap();  
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	
		
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgSaikeisan":	<%'再計算'%>
			break;
			
		case "imgSiborikomiJikko":	<%'明細絞込み実行'%>
            xDataMap["intShienKubun_Shiborikomi"] = $("#intShienKubun_Shiborikomi").val();
            xDataMap["intchkSetteiSa"] = $("#chkSetteiSa").prop("checked") ? 1 : 0;
			break;
			
		case "imgIkkatsu_Settei":	<%'一括設定'%>
            xDataMap["intShienKubun_Ikkatsu"] = $("#intShienKubun_Ikkatsu").val();
			break;			
		
		}	
	
	}
	
	asConsoleLog("パラメータ取得完了");
	
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divPage_Meisai").html("");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divPage_Meisai").load
		(  "../tmfj70/support_ajax_jisseki.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_Jisseki_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asjOnChangeHatchuShienHoshiki_syukan
'*  機能概要    : 発注支援方式切替
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asjOnChangeHatchuShienHoshiki_syukan(vid) {
	var xShienKbn = $("#intShienKubun_" + vid).val();
    switch (xShienKbn) {
	case "<% = P_CON_SHIEN_KUBUN_RENDO %>": //定量(売上連動)
	case "<% = P_CON_SHIEN_KUBUN_KOTEI %>": //定量(固定)
		$("#txtTeiryo_" + vid).prop("disabled", false);
		$("#txtTeiryo_" + vid).removeClass("txtDisabled");
		$("#btnPlusTeiryo_" + vid).prop("disabled", false);
	    $("#btnMinusTeiryo_" + vid).prop("disabled", false);
	    if ($("#hidMeisaiFlg_" + vid).val() == "0") {
	        $("#idYajirushi_" + vid).css("visibility","visible");
	    }else{
	        $("#idYajirushi_" + vid).css("visibility","hidden");
	    }
		$("#tdTeiryosu_HacchuTanni_" + vid).toggleClass("cell_field_gray",false);
		break;
    default:
		$("#txtTeiryo_" + vid).prop("disabled",true);
		$("#txtTeiryo_" + vid).addClass("txtDisabled");
		$("#btnPlusTeiryo_" + vid).prop("disabled", true);
	    $("#btnMinusTeiryo_" + vid).prop("disabled", true);
	    $("#idYajirushi_" + vid).css("visibility","hidden");
		$("#tdTeiryosu_HacchuTanni_" + vid).toggleClass("cell_field_gray",true);
		break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asSetTeiryosu
'*  機能概要    : 計算値を定量数にセット
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asSetTeiryosu(vid) {

var xKeisanchi = $("#idKeisanchi_" + vid).text();
    $("#txtTeiryo_" + vid).val(parseInt(xKeisanchi));
	asTeiryoChange_HacchuTanniCalc("#txtTeiryo_" + vid);
}


<%'
'************************************************************************
'*  JS関数名    : asTeiryoChange_HacchuTanniCalc
'*  機能概要    : 定量数が変更された際に定量数(発注単位)のラベルの値を再計算する
'*  引数        : vObj : 変更されたテキストのオブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asTeiryoChange_HacchuTanniCalc(vObjId){
	var xIdx = vObjId.substring(vObjId.lastIndexOf('_') + 1);
	
	var xHacchuValue
	xHacchuValue = $("#txtTeiryo_" + xIdx).val() / $("#hidHacchuIrisu_" + xIdx).val();
	xHacchuValue = Math.ceil(xHacchuValue);
	
	$("#lblTeiryosu_HacchuTanni_" + xIdx).html(xHacchuValue);
	$("#hidTeiryosu_HacchuTanni_" + xIdx).val(xHacchuValue);
}


<%'
'************************************************************************
'*  JS関数名    : asBtnPlusMinusTapped
'*  機能概要    : (タブレット)＋/－のプラスボタン押下時処理
'*  引数        : vTextId : 値を操作するテキストボックスのId
'*              : vAddValue : 加算する値（減算の場合はマイナス値）
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
%>
function asBtnPlusMinusTapped(vTextId,vAddValue,xSyousuten) {
	var xValue = $("#" + vTextId).val() - 0;
	var xAddValue = vAddValue - 0;
	xValue = xValue + xAddValue;
	
	//計算不能(数値以外文字の混入)は、処理を抜ける
	if( isNaN(xValue) == true ){
		return false;
	}
	
	//0以上1000000以下の数値以外の場合、処理を抜ける
	if( xValue >= 1000000 || xValue < 0){
		return false;
	}
	
	$("#" + vTextId).val(xValue.toFixed(xSyousuten));
	cfTekiseiZaikoSuChange(document.getElementById(vTextId));
	asTeiryoChange_HacchuTanniCalc(vTextId);
}



<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai_Jisseki
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asUpdate_Meisai_Jisseki(vPhase) {
    var xDiv
    xDiv = "#divDummy";
	
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter_Jisseki.getDataMap();
    xDataMap.UpdatePhase = vPhase;
		
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai_Jisseki");
	
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$(xDiv).load
		(  "../tmfj70/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_Jisseki_CallBack(text, status);}
		);
}
function asUpdate_Meisai_Jisseki_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if( xResult.intResultCode != 0 && xResult.intResultCode != <% = P_CON_RESULT_CODE_UPDATE_CHECK_NEED %>){
				throw new Error(xResult.intResultCode);
			}
            switch (xResult.intUpdatePhase) {
                case <%=P_CON_UPDATE_PHASE_CHECK%>:
                
                    if (xResult.intResultCode == <%=P_CON_RESULT_CODE_UPDATE_CHECK_NEED %>) {
                        
                        alert("表示ページ以外の明細に、発注量が未入力のデータがあります");
                        break;
	                    
                    }

				    if (!confirm(MSG_COMF003)) {
					    break;
				    }
				    
                    //実際の更新処理へ
                   asUpdate_Meisai_Jisseki(<%=P_CON_UPDATE_PHASE_UPDATE%>);
                   
                    return;
                    break;
                    
                 case <%=P_CON_UPDATE_PHASE_UPDATE%>:
                    //通常画面に戻り実績完了メッセージを表示 
				    $("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JISSEKI_COMPLETE%>");
				    frmReload.submit();                   
                    break;
                default:
            }
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asChangeCodeShiteiMethod() {
	var xPrototypeCodeShiteiMethod = $("input[name=intShiteiMethod]:checked").val();
	switch (xPrototypeCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeFromText").show();
        $("#strCodeFromTextArea").hide();
		break;
    case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
        //複数指定
        $("#strCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strCode").prop("disabled", false).removeClass("txtDisabled");
        $("#strCodeFromText").hide();
        $("#strCodeFromTextArea").show();
        break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strCode").prop("disabled", true).addClass("txtDisabled");
        $("#strCodeFromText").show();
        $("#strCodeFromTextArea").hide();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asDispShiborikomi
'*  機能概要    : 発注支援方式切替
'*  引数        : vid : 行index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asDispShiborikomi() {

    if (document.getElementById('divMeisaiShiborikomi').style.display == 'block'){
        document.getElementById('divMeisaiShiborikomi').style.display = 'none';
        $("#spanShiborikomiLink").text("明細絞り込み条件を表示");
    }else{
        document.getElementById('divMeisaiShiborikomi').style.display = 'block';
        $("#spanShiborikomiLink").text("明細絞り込み条件を非表示");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asSetWeekName_From
'*  機能概要    : 対象期間FROMの曜日セット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asSetWeekName_From() {
    apDateFrom.setWeekName();
}
<%'
'************************************************************************
'*  JS関数名    : asSetWeekName_To
'*  機能概要    : 対象期間TOの曜日セット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
function asSetWeekName_To() {
    apDateTo.setWeekName();
}
// -->
</script>
<%
End Sub
%>
