<!-- settei_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascript_SetteiLayer_Open()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_SetteiLayer_Open() 
'*  機能概要    : レイヤー読み込み時のJavaScript（初期表示）
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
   Dim xTitle      'レイヤーのタイトル
   Select Case apintSetteiMode
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTitle = "仕入先別表示制御設定"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTitle = "部門別表示制御設定"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTitle = "オーダーブックメンテナンス権限　仕入先設定"
    End Select
    'セレクトボックスの中身を取得
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI And apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
	    Call csIncludeTenpo_tmf410_SelectHeader_Param("idTenpoSelector_LayerSecond", apblnConst_DebugMode)
	End If
%>
<script type="text/javascript">
<!--
    $(function() {
        
        $("#SetteiLayer_Title").html("<%=xTitle %>");
        //コード指定テキストボックスの表示制御
        asChangeTextbox_Layer("<%=P_CON_INPUT_SHITEI_VALUE %>");

    })
    
-->
</script>
<%End Sub 

Sub asCreateJavascript_SetteiLayer_AfterTempSave(Byval vExistFlg)
'************************************************************************
'*  関数名      : Sub asCreateJavascript_SetteiLayer_AfterTempSave() 
'*  機能概要    : レイヤー読み込み時のJavaScript（一時保存後）
'*  引数        : vExistFlg　設定データの有無
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    
   
%>
<script type="text/javascript">
<!--
    $(function() {

        <%Select Case apintSetteiMode 
          Case P_CON_SETTEI_LAYER_DISP_SHIIRE %>
            $("#idShiiresakiDisp_ExistFlg" ).val(<%=vExistFlg %>);
            $("#idOBMaintenance_ExistFlg" ).val(<%=xHBCtrlShiire_ExistFlg %>);
        <%Case P_CON_SETTEI_LAYER_DISP_BUMON %>
            $("#idBumonDisp_ExistFlg" ).val(<%=vExistFlg %>);
        <%Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %>
            $("#idOBMaintenance_ExistFlg" ).val(<%=vExistFlg %>);
        <%End Select %>
        
        asChangeSetteiLabel();
        
        <%if xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then %>
            var xShiireFlg = $("#idShiiresakiDisp_ExistFlg" ).val();
            var xBumonFlg = $("#idBumonDisp_ExistFlg" ).val();
            var xOBFlg = $("#idOBMaintenance_ExistFlg" ).val();
            if ((xShiireFlg == <%=P_CON_SETTEI_NONE %>) && (xBumonFlg == <%=P_CON_SETTEI_NONE %>) && (xOBFlg == <%=P_CON_SETTEI_NONE %>)){
                asLockKeyObject(0);
            }else{
                asLockKeyObject(1);
            }
        <%End If %>
    })
    
-->
</script>
<%End Sub %>

<%
Sub asCreateJSProcedure_SetteiLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSProcedure_SetteiLayer() 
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
         
	    //ボタン押下時の処理
	    $(".img_button").live("click", function(){
	        // 全画像ボタンをdisabled化
		    $(".img_button").attr("disabled", "true");
    		
		    // name属性からどの画像ボタンが押下されたかを判断
		    var xName = $(this).attr("name");
		    switch (xName) {
		        case "imgCmdKensaku_Layer":	// 『検索』
	            //処理モードのセット
	            $("#hidShoriMode_SetteiLayer").val(<%=P_CON_SETTEI_LAYER_KENSAKU_MODE %>);
	            
	            // 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput_Kensaku_Settei() == false) {break;};
				
				// クッキー値保存
				asSetCookie_SetteiLayer()
				
				// 検索実行
				var xMaxCount = $("#sel_MaxCount_LayerSecond" ).val();
				asSetteiLayer_Search(0,0,xMaxCount,<%=P_CON_WK_CREATE %>);
				break;
				
				case "imgCmdTempSave":	// 『一時保存』（コマンド）
	            //処理モードのセット
	            $("#hidShoriMode_SetteiLayer").val(<%=P_CON_SETTEI_LAYER_TEMPSAVE_MODE %>);
	            
	            // 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 一時保存
				var xMaxCount = $("#sel_MaxCount_LayerSecond" ).val();
				asSetteiLayer_Search(0,0,xMaxCount,<%=P_CON_WK_NOT_CREATE %>);
				break;
			}
		    // 全画像ボタンのDisabled解除
		    $(".img_button").removeAttr("disabled");
	    })
	    
	    //●コード指定・ラジオボタン変更時の処理
	    $(".InputShitei").live("change", function(){
	    asChangeTextbox_Layer($("*[name=rdoInputShitei]:checked").val());
	    })
	    
	    //●設定レイヤの背景押下時処理
	    $(".PopupBackgroundWrapper_SetteiLayer").live("click", function(){
		    if (afCheckChangeLayer()){
		        asChangeLayerSettei();
		    }
	    })
	    
	    //●設定レイヤの閉じる押下時処理
	    $(".ChangeLayer_Settei").live("click", function(){
		    if (afCheckChangeLayer()){
		        asChangeLayerSettei();
		    }
	    })
	    
	    //●全選択ボタン押下時処理
	    $("#imgSettei_SelectAll").live("click", function(){
		    asClickAll_Select_Cancel(1);
	    })
	    
	    //●全選択解除ボタン押下時処理
	    $("#imgSettei_SelectAll_Cancel").live("click", function(){
		    asClickAll_Select_Cancel(0);
	    })
	    

	    //●明細・ラジオボタン変更時の処理（OBメンテナンス権限設定レイヤー用）
	    $(".rdoOBCtrl_Shiire").live("change", function(){
	        var J_CON_RADIOBTN_IDX  = 16 //ラジオボタンのnameのインデックス部分
	        var xIdx  = $(this).attr("name").substring(J_CON_RADIOBTN_IDX);	//インデックスを切り出し
	        asOnChange_OBCtrlKubun(xIdx);
	    })
	
	})

<%
'************************************************************************
'*	JS関数名    : asSetteiLayer_Search
'*	機能概要    : 設定レイヤー  検索実行(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*              : jWkCreateFlg  0:Wkを作成しない　1:Wkを作成する
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asSetteiLayer_Search(jDirection,jRcdNumber,jMaxCount,jWkCreateFlg) {
	//◆ワークを作成しない場合→更新用に画面情報を取得
	if (jWkCreateFlg == <%=P_CON_WK_NOT_CREATE %>){
	    if ($("hidSetteiMode").val() != <%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %>) {
	        // 入力内容をチェック
		    if (asCheckInputCheckBox_Settei() == false) {return;};
		}
	    
	    var xTenpoCDTbl;
	    var xColmnCDTbl;
	    var xDispFlgTbl;
	    var xDefaultFlgTbl;
	    var xCtrlKbnTbl;
	    var xPriorityKbnTbl;
	    var i;          //現在のページに表示されているデータのインデックス
	    var j = $("#hidDataCnt").val()-0;
	    var h = 0;      //変更したデータのインデックス
	    for (i = 0; i < j+1; i++) {
	        if ($("#hidChangeFlg" + i).val() ==1) {             //データが変更された場合→配列に保存
	            if ($("#hidSetteiMode" ).val() == <%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %>){  //◆OBメンテナンス権限レイヤーの場合
	                if (h == 0){
	                    //--項目CD
	                    xColmnCDTbl = $("#hidShiiresakiCD" + i).val();
	                    //--OBメンテナンス権限区分
	                    xCtrlKbnTbl =  $("*[name=rdoOBCtrl_Shiire" + i + "]:checked").val();
	                    //--優先順位権限区分
	                    xPriorityKbnTbl =  $("*[name=rdoOB_Priority" + i + "]:checked").val();
	                }else{
	                    //--項目CD
	                    xColmnCDTbl = xColmnCDTbl + "," +  $("#hidShiiresakiCD" + i).val();
	                    //--OBメンテナンス権限区分
	                    xCtrlKbnTbl = xCtrlKbnTbl + "," +  $("*[name=rdoOBCtrl_Shiire" + i + "]:checked").val();
	                    //--優先順位権限区分
	                    xPriorityKbnTbl = xPriorityKbnTbl + "," + $("*[name=rdoOB_Priority" + i + "]:checked").val();
	                }
	                h = h + 1;
	            }else {         //◆仕入先別／部門別表示制御レイヤーの場合
	                if (h == 0){
	                    //--店舗CD
	                    xTenpoCDTbl = $("#hidTenpoCDtxt" + i).val();
	                    //--項目CD
	                    xColmnCDTbl = $("#hidColumnCDtxt" + i).val();
	                    //--表示ﾌﾗｸﾞ
	                    if ($("#idchkDisplay_Flg" + i).is(':checked')){
	                        xDispFlgTbl = 1;
	                    } else {
	                        xDispFlgTbl = 0;
	                    }
	                    //--規定値ﾌﾗｸﾞ
	                    if ($("#idchkDefault_Flg" + i).is(':checked')){
	                        xDefaultFlgTbl = 1;
	                    } else {
	                        xDefaultFlgTbl = 0;
	                    }
        	            
	                } else {
	                    //--店舗CD
	                    xTenpoCDTbl = xTenpoCDTbl + "," + $("#hidTenpoCDtxt" + i).val();
	                    //--項目CD
	                    xColmnCDTbl = xColmnCDTbl + "," + $("#hidColumnCDtxt" + i).val();
	                    //--表示ﾌﾗｸﾞ
	                    if ($("#idchkDisplay_Flg" + i).is(':checked')){
	                        xDispFlgTbl = xDispFlgTbl + "," + 1;
	                    } else {
	                        xDispFlgTbl = xDispFlgTbl + "," + 0;
	                    }
	                    //--規定値ﾌﾗｸﾞ
	                    if ($("#idchkDefault_Flg" + i).is(':checked')){
	                        xDefaultFlgTbl = xDefaultFlgTbl + "," + 1;
	                    } else {
	                        xDefaultFlgTbl = xDefaultFlgTbl + "," + 0;
	                    }
	                }
	                h = h + 1;
	            }
	        }
	    }
	}
	
	// 明細Divをクリア
	$("#idSetteiLayerMeisai").html("");
	$("#idSetteiLayerMeisai").hide();
	// ajaxWait画像を表示
	//alert('【prototype】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	//--入力コードの設定
	var xInputCDF;
	var xTemp;
	var xTempArray;
	if($("*[name=rdoInputShitei]:checked").val() == "<%= P_CON_INPUT_SHITEI_MULTI %>"){
		// 複数選択時
		xTemp = $("#idtxtInputCD").val();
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
			xInputCDF = xTempArray.join(",");
		    //alert(xInputCDF);
	}else{
		// 複数選択以外
		xInputCDF = $("#idtxtInputCD_F").val();
	}
	
	//--店舗CDの設定
	var xLayerType = $("#hidSetteiMode" ).val();
	var xHBTanni = $("#hidHBTanni" ).val();
	var xTenpo
	if (xLayerType != <%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %> && xHBTanni == <%=P_CON_HB_TANNI_GYOTAI %>){
	    xTenpo = "," + $("#idTenpoSelector_LayerSecond" ).val();
	    if ((xTenpo.indexOf(",0,") >= 0)||(xTenpo.indexOf("null") >= 0)) {
		    xTenpo = "0";
		    //$("#idTenpoSelector").val("0");
	    } else {
		    xTenpo = xTenpo.substring(1);
	    }
	} else {
	    xTenpo = $("#hidSelectedTenpo_LayerSecond" ).val();
	}
		
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
	    , strInitialTime            : $("#hidInitialTime_SetteiLayer" ).val()
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intWkCreateFlg            : jWkCreateFlg
		, intSetteiMode             : $("#hidSetteiMode" ).val()
		, intShoriMode              : $("#hidShoriMode_SetteiLayer").val()
		, intTourokuMode            : $("#hidTourokuMode_SetteiLayer").val()
		, intHacchuBunruiTanni      : xHBTanni
		, strTenpo                  : xTenpo
		, intGyotai                 : $("#hidSelectedGyotai_LayerSecond").val()
		, intHacchuBunruiCD         : $("#hidSelectedHacchuBunruiCD").val()
		, intInputCDShitei          : $("*[name=rdoInputShitei]:checked").val()
		, strInputCD_From           : xInputCDF
		, intInputCD_To             : $("#idtxtInputCD_T").val()
		, strInputNM                : afAjaxSearch_EscapeSJIS($("#idtxtInputNM").val())
		, chkCtrlAddDelete          : $("*[name=chkTenpoCtrl_SetteiLayer_AddDelete]:checked").val()
		, chkCtrlAddOnly         	: $("*[name=chkTenpoCtrl_SetteiLayer_AddOnly]:checked").val()
		, chkCtrlUnavailable        : $("*[name=chkTenpoCtrl_SetteiLayer_Unavailable]:checked").val()
		, arrTenpoCD                : xTenpoCDTbl
		, arrColumnCD               : xColmnCDTbl
		, arrDispFlg                : xDispFlgTbl
		, arrDefaultFlg             : xDefaultFlgTbl
		, arrCtrlKbn                : xCtrlKbnTbl
		, arrPriorityKbn            : xPriorityKbnTbl
		, intHBDisp_ShiiresakiFlg   : $("#hidHBDispFlg_Shiiresaki").val()
		
	
	}
	asDebugShowMap(xDataMap)
	$("#idSetteiLayerMeisai").load
		(  "../tmf410/settei_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asSetteiLayer_Search_CallBack(text, status);}
		);
}
function asSetteiLayer_Search_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#idSetteiLayerMeisai").show();
			if ($("#hidShoriMode_SetteiLayer").val()==<%=P_CON_SETTEI_LAYER_TEMPSAVE_MODE %>){
			//一時保存後は編集中ﾌﾗｸﾞをtrueにする
			    $("#hidChangeMeisaiFlg").val('true');
			}
			break;
		}
	} else {
		// ajaxエラー
		$("div.forMessage").width("900px");
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	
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
   
    
    asSetteiLayer_Search(xintPageHoukou,xlngRcdNumber,xintMaxCount,<%=P_CON_WK_NOT_CREATE %>);
    
}
<%
'************************************************************************
'*	JS関数名    : afCheckChangeLayer
'*	機能概要    : 設定レイヤー  閉じる前の確認処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function afCheckChangeLayer(){
    var i;          //現在のページに表示されているデータのインデックス
	var j = $("#hidDataCnt").val()-0;
    
    if ($("img[name=imgCmdTempSave]").length>0){
	    for (i = 0; i < j+1; i++) {
	        if ($("#hidChangeFlg" + i).val() ==1) {             //データが変更された場合
                if(!confirm('編集内容が破棄されますがよろしいですか？')){
		            return false;
		        }else{
		            return true;
		        }
		    }
		}
    }
    return true;
}
<%
'************************************************************************
'*	JS関数名    : asChangeLayerSettei
'*	機能概要    : 設定レイヤー  閉じる画像押下時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChangeLayerSettei(){
    $("#idSetteiLayer").hide();
	$("#idPopupBackgroundWrapper").removeClass("PopupBackgroundWrapper_SetteiLayer").addClass("PopupBackgroundWrapper");
	$("#idTourokuLayer").show();

}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Kensaku_Settei
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_Kensaku_Settei(){
    
    if ($("#hidSetteiMode").val() != <%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE %>) {
        //◆店舗セレクト・必須チェック（発注分類設定単位が業態の時のみ）
	    if ($("#hidHBTanni").val() == <%=P_CON_HB_TANNI_GYOTAI %>){
	        if ($("select[name='selTenpo_LayerSecond']").val()==null) {
		        alert('店舗名を選択してください');
		        $("#idTenpoSelector_LayerSecond").focus();
		        return false;
	        }
	    }
	}else{
	    //◆チェックボックス・必須チェック
	    if (!$("#chkTenpoCtrl_SetteiLayer_AddDelete").is(':checked') && !$("#chkTenpoCtrl_SetteiLayer_AddOnly").is(':checked') && !$("#chkTenpoCtrl_SetteiLayer_Unavailable").is(':checked')){
	        alert("制御区分を選択してください");
	        $("#chkTenpoCtrl_SetteiLayer_AddDelete").focus();
	        return false;
	    }
	}
	
	//◆入力コード
	switch($("input[name='rdoInputShitei']:checked").val() - 0) {
	case <%=P_CON_INPUT_SHITEI_VALUE%>:
	case <%=P_CON_INPUT_SHITEI_FRONTMATCH%>:
	case <%=P_CON_INPUT_SHITEI_RANGE%>:
	    //入力コードFromコードチェック
	    if (!cfValidateIsCode_ById("idtxtInputCD_F", 1)) {
		    return false;
	    }
	    if ($("input[name='rdoInputShitei']:checked").val() - 0 == <%=P_CON_INPUT_SHITEI_RANGE%>) {
	        //入力コードToコードチェック
	        if (!cfValidateIsCode_ById("idtxtInputCD_T", 1)) {
		        return false;
	        }
	    }
	    // 大小比較チェック
		if (!cfValidateNumCompare_ById("idtxtInputCD_F", "idtxtInputCD_T")) {
		    return false;
		}
	    break;
	case <%=P_CON_INPUT_SHITEI_MULTI%>:
	    var xArray = $("#idtxtInputCD").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
	    //チェックを通った値を保存用
	    var xCheckedCdArray = new Array();
	    for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$("#hidInputCodeMulti").val(jQuery.trim(xArray[xIdx]));
				//桁数チェック
				var jKeta
				if ($("hidSetteiMode").val() == <%=P_CON_SETTEI_LAYER_DISP_BUMON %>) {
				    jKeta = 4;
				} else {
				    jKeta = 8;
				}
				if (!cfValidateHankakuLength_ById("hidInputCodeMulti", jKeta)) {
					$("#idtxtInputCD").focus();
					return false;
				}
				//コードチェック
				if (!cfValidateIsCode_ById("hidInputCodeMulti", 1)) {
					$("#idtxtInputCD").focus();
					return false;
				}
				//コードチェックを通った値を保存
				xCheckedCdArray.push($("#hidInputCodeMulti").val());
				
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		//件数チェック
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$("#idtxtInputCD").focus();
			return false;
		}
		//コードチェックを通った値をセット
		$("#idtxtInputCD").val(xCheckedCdArray.join());
		break;  
	}  
	
	//◆入力名称
	//--SQLチェック
	cfValidateSQL_ById("idtxtInputNM");
}

<%
'************************************************************************
'*  JS関数名    : asCheckInputCheckBox_Settei
'*  機能概要    : 設定レイヤー  明細部のページ遷移時の入力チェック
'*  引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInputCheckBox_Settei(){
    var i;          //現在のページに表示されているデータのインデックス
	var j = $("#hidDataCnt").val()-0;
	for (i = 0; i < j+1; i++) {
	    if ($("#hidChangeFlg" + i).val() ==1) {             //データが変更された場合→データ関連チェック
	        if ($("#idchkDefault_Flg" + i).is(':checked')  && !($("#idchkDisplay_Flg" + i).is(':checked') )) {
	            alert('発注分類初期値として登録する場合は、表示にチェックを入れてください');
	            $("#idchkDisplay_Flg" + i).focus();
	            return false;
	        }
	    }
	}
}

<%
'************************************************************************
'*	JS関数名    : asClickAll_Select_Cancel
'*	機能概要    : 設定レイヤー  全選択・解除押下時処理
'*	引数        : 0:全選択解除  1:全選択
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asClickAll_Select_Cancel(jFlg){
    if (jFlg == 0) {
        $(".SelectColumn").attr("checked",false);
    } else {
        $(".SelectColumn").attr("checked",true);
    }
    $(".ChangeFlg").val(1);       
}

<%
'************************************************************************
'*	JS関数名    : asOnChange_SetteiLayerMeisai
'*	機能概要    : 設定レイヤー  OBメンテナンスラジオボタン変更時の処理
'*  引数        : vIdx : インデックス
'*              : vType: チェックボックスのタイプ（1:表示   2：初期値）
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asOnChange_SetteiLayerMeisai(vIdx, vType){
    if (vType =='<%=P_CON_SETTEI_CHECKBOX_DISPLAY %>'){
        <%'表示の場合 %>
        if (!$("#idchkDisplay_Flg" + vIdx).is(':checked')) {
            $("#idchkDefault_Flg" + vIdx).attr("checked",false);
        }
    }else{
        <%'規定値の場合 %>
        if ($("#idchkDefault_Flg" + vIdx).is(':checked')) {
            $("#idchkDisplay_Flg" + vIdx).attr("checked",true);
        }
    }
    //変更フラグを1:Trueにする
    $("#hidChangeFlg"+vIdx).val(1);	
}

<%
'************************************************************************
'*	JS関数名    : asOnChange_OBCtrlKubun
'*	機能概要    : 設定レイヤー  OBメンテナンスラジオボタン変更時の処理
'*  引数        : vIdx : インデックス
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asOnChange_OBCtrlKubun(vIdx){
    //alert(vIdx);
    if ($("input[name='rdoOBCtrl_Shiire" + vIdx +"' ]:checked").val()=="2"){
    //メンテナンス権限区分が「全て不可」の場合→優先順位権限も「不可」
        //$("input[name='rdoOB_Priority" + vIdx +"' ]").val("<%=P_CON_OBPRIORITY_DISABLED %>");
        $("#rdoOB_Priority"+ vIdx +"_0").attr("checked", "true");
        $("input[name='rdoOB_Priority" + vIdx +"' ]").attr("disabled", "disabled");
    }else{
        $("input[name='rdoOB_Priority" + vIdx +"' ]").removeAttr("disabled");
    }
}
    
<%
'************************************************************************
'*	JS関数名    : asChangeTextbox_Layer
'*	機能概要    : レイヤーのコード指定テキストボックスの切り替え
'*	引数        : 0:値指定 1:複数指定 2:前方一致 3:範囲指定
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChangeTextbox_Layer(vFlg) {
    switch (vFlg) {
        
    //【値指定】【前方一致】
    case "<%=P_CON_INPUT_SHITEI_VALUE %>":
    case "<%=P_CON_INPUT_SHITEI_FRONTMATCH %>":
    	
        $(".textbox_to").attr("disabled", "disabled");
	    $(".textbox_to").addClass("txtDisabled");
	    $(".textbox_to").val('');
    	
	    $(".textbox_from").show();
	    $(".textbox_multiple").hide();
    		
	    break;
    	
    //【範囲指定】	
    case "<%= P_CON_INPUT_SHITEI_RANGE %>": 
    	
        $(".textbox_to").removeAttr("disabled");
	    $(".textbox_to").removeClass("txtDisabled");
	    $(".textbox_to").val('');
    	
	    $(".textbox_from").show();
	    $(".textbox_multiple").hide();
    	
	    break;
    		
    //【複数指定】
    case "<%= P_CON_INPUT_SHITEI_MULTI %>": 
    	
        $(".textbox_to").attr("disabled", "disabled");
	    $(".textbox_to").addClass("txtDisabled");
	    $(".textbox_to").val('');
    	
	    $(".textbox_from").hide();
	    $(".textbox_multiple").show();
    		
	    break;
    }       
}
<%
'************************************************************************
'*	JS関数名    : asSetCookie_SetteiLayer
'*	機能概要    :クッキー値の保存 (表示件数)
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asSetCookie_SetteiLayer(){
    var jName;  //クッキーの名称
    switch ($("#hidSetteiMode").val()){
        case "<%=P_CON_SETTEI_LAYER_DISP_SHIIRE %>":  //仕入先別表示設定
            jName = "DefaultCount_ShiireDispLayer";
            break;
        case "<%=P_CON_SETTEI_LAYER_DISP_BUMON%>":    //部門別表示設定
            jName = "DefaultCount_BumonDispLayer";
            break;
        case "<%=P_CON_SETTEI_LAYER_OBCTRL_SHIIRE%>":    //オーダーブックメンテナンス設定
            jName = "DefaultCount_OBCtrlLayer";
            break;
    }
        
    csSetCookie(jName, $("#sel_MaxCount_LayerSecond").val());   //表示件数
}
//-->
</script>    
<%End Sub %>