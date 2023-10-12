<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

%>

<%
Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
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
            case "imgCmdMenuRecipe": // 『メニューレシピ』（コマンド）
                document.frmMenuRecipeTransition.submit();
                break;
            case "imgCmdHanseihinRecipe": // 『半製品レシピ』（コマンド）
                document.frmHanseihinRecipeTransition.submit();
                break;			
            case "imgCmdSearch": // 『検索実行』（コマンド）
                // 一番上にScrollTopさせる
                $(window).scrollTop(0);
                $("#divGenkaUpdate").html('');
                $("#divGenkaUpdate").hide();
                <%'クッキー保存 %>
		        
				<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
					csSetCookie("rdoMeisaiTani", $("input[name=rdoMeisaiTani]:checked").val());
                <%else%>
					csSetCookie("rdoRecipeTani", $("input[name=rdoRecipeTani]:checked").val());
                <%end if%>
				csSetCookie("rdoMenuCode", $("input[name=rdoMenuCode]:checked").val());
                csSetCookie("rdoSyokuzaiCode", $("input[name=rdoSyokuzaiCode]:checked").val());
                csSetCookie("selKensu", $("#selKensu").val());
				
                // 入力検索条件をチェック
                if (asCheckInput() == false) {break;};
                // 検索実行
                <%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
					asMeisaiSearch();
                <%else%>
					asHanseihinMeisaiSearch();
                <%end if%>
				break;
						
            case "imgCmdSyokuzaiChange": // 『レシピ変更食材選択』（コマンド）
                // レシピ変更食材選択実行
                asSyokuzaiChange();
                break;
				
            case "imgRecipeSyokuzaiChange": // 『レシピ変更食材更新』（食材変更画面）
                // レシピ変更更新前チェック
                if(afChkRecipeSyokuzaiChange() == false){break;};
                if(confirm("更新してもよろしいですか？")){
                    asRecipeSyokuzaiChange();
                }
                break;
			
            case "imgCmdGenkaKoushin": //『原価更新』（コマンド）
                if(confirm("原価更新を行ってもよろしいですか？")){					
                    <%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
						var xPhase
                    switch($("#hidPhase").val()){
                        case '<%=P_CON_SHORI_MODE_MEISAI_GYOTAITENPO%>':
                        case '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO%>':
                            xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO%>';
                            break;
                        case '<%=P_CON_SHORI_MODE_MEISAI_TANITU%>':
                        case '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_TANITU%>':
                            xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU%>';
                            break;
                        case '<%=P_CON_SHORI_MODE_MEISAI_MULTI%>':
                        case '<%=P_CON_SHORI_MODE_MEISAI_TRANSITION_MULTI%>':
                            xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI%>';
                            break;
                        default:
                            switch($("#hidMeisaiPhase").val()){
                                case '<%=P_CON_SHORI_MODE_MEISAIPHASE_GYOTAITENPO%>':
                                    xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO%>';
                                    break;
                                case '<%=P_CON_SHORI_MODE_MEISAIPHASE_TANITU%>':
                                    xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU%>';
                                    break;
                                case '<%=P_CON_SHORI_MODE_MEISAIPHASE_MULTI%>':
                                    xPhase = '<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI%>';
                                    break;
                            }
                            break;
                    }
                    afMeisaiGenkaKoshin(xPhase);
                    <%else%>
						afMeisaiHanseihinGenkaKoshin(<%=P_CON_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU%>);
                    <%end if%>
				}
                break;
            case "imgCmdUpload": // 『アップロード』（コマンド）
                asUpload(0);
                break;
			
            case "imgCmdUploadHistory": // 『アップロード履歴』（コマンド）
                asUploadHistoryDirect();
                break;
				
            case "idSyokuzaiShiteiClear": //『食材指定部クリア押下』 （検索画面）
                $("#spanSyokuzaiShitei").html(' ');
                $("#hidSyokuzaiShiteiCd").val('');
                break;

            case "imgSearchReset": //『入力リセット押下』 （検索画面）
                if (confirm(MSG_COMF016)) {
                    asReset(true);		           
                }		       
                break;
								
            case "imgMenuMeisai_PagePrev2": //『先頭のページ押下』（明細部）
                //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
                //チェック処理
                asjMovePrevPage2();
                break;
            case "imgMenuMeisai_PagePrev": //『前のページ押下』（明細部）
                //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
                //チェック処理
                asjMovePrevPage();
                break;
            case "imgMenuMeisai_PageNext": //『次のページ押下』（明細部）
                //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
                //チェック処理
                asjMoveNextPage();
                break;
            case "imgMenuMeisai_PageNext2": //『最終のページ押下』（明細部）
                //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用不可
                //チェック処理
                asjMoveNextPage2();
                break;
            case "imgDownload": //『ダウンロード押下』
                //ダウンロード処理
                // ajaxWait画像を表示
                afAjaxWaitShow()
                $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
                frmRecipeDownload.hidPhaseDL.value = frmKensaku.hidPhase.value	
                var xDataMap =
                    {   
                        hidPhaseDL					:   frmKensaku.hidPhase.value
                        ,hidMenuPhase				:   $("#hidMenuPhase").val()				
                        ,hidLogName					:   afAjaxSearch_EscapeSJIS($("#hidLogName").val())
                        ,hidSyoriTime				:   $("#hidSyoriTime").val()	
                        ,hidMenuSiyoFlg             :   $("#hidMenuSiyoFlg").val()
                        ,hidKigyoCd					:   $("#hidKigyoCd").val()					
                        ,hidSelGyotaiList			:   $("#hidSelGyotaiList").val()			
                        ,hidSelTenpoList			:   $("#hidSelTenpoList").val()			
                        ,hidMenuGroupList			:   $("#hidMenuGroupList").val()			
                        ,hidMenuBumonList			:   $("#hidMenuBumonList").val()			
                        ,hidMenuBunrui1List			:   $("#hidMenuBunrui1List").val()			
                        ,hidMenuBunrui2List			:   $("#hidMenuBunrui2List").val()			
                        ,hidMenuCodeSearchKbn		:   $("#hidMenuCodeSearchKbn").val()		
                        ,txtMenuCodeFrom			:   $("#txtMenuCodeFrom").val()			
                        ,txtMenuCodeTo				:   $("#txtMenuCodeTo").val()				
                        ,hidMenuCodeMulti			:   $("#hidMenuCodeMulti").val()			
                        ,hidSearchMenuNm			:   afAjaxSearch_EscapeSJIS($("#hidSearchMenuNm").val())
                        ,hidSyokuzaiShiteiCd		:   $("#hidSyokuzaiShiteiCd").val()		
                        ,hidSyokuzaiCodeSearchKbn	:	$("#hidSyokuzaiCodeSearchKbn").val()	
                        ,txtSyokuzaiCodeFrom		:   $("#txtSyokuzaiCodeFrom").val()		
                        ,txtSyokuzaiCodeTo			:   $("#txtSyokuzaiCodeTo").val()			
                        ,hidSyokuzaiCodeMulti		:   $("#hidSyokuzaiCodeMulti").val()		
                        ,hidSearchSyokuzaiNm		:   afAjaxSearch_EscapeSJIS($("#hidSearchSyokuzaiNm").val())
                        ,hidMeisaiTani				:   $("#hidMeisaiTani").val()				
                        ,hidHanseihinRecipeTani     :   $("#hidHanseihinRecipeTani").val()
                        ,hidExecuteChk		        :   "<%= P_CON_CSVDL_CHECK %>"
                        ,hidTaisyoDate              :   $("#hidTaisyoDate").val()
                    }
                $.ajax
                ({
                   url      :  "../tmf310/recipe_csvDownload.asp"
                 , data     :xDataMap
                 , success  :function(text, status) {asRecipeDownload_CallBack(text, status);}
                });
		        break;
		}
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})

	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// ガイダンスリンク
	$("#idGuidanceLink").click(asChangeGuidanceDisplay);
	// ガイダンス用のイベント発動
	$("#divKensaku input").click(asActionFormForGuidance);
	$("#divKensaku textarea").click(asActionFormForGuidance);
	$("#divKensaku select").change(asActionFormForGuidance);
	
	asChangeGuidanceDisplay(-1);

	// 明細単位クリック(変更)時
	$("input[name=rdoMeisaiTani]").click(function(){
		asChangeSetteiTani($("input:radio[name='rdoMeisaiTani']:checked").val() -0);
	})
	// レシピ設定単位クリック(変更)時
	$("input[name=rdoRecipeTani]").click(function(){
		asChangeSetteiTani($("input:radio[name='rdoRecipeTani']:checked").val() -0);
	})
	// メニューコード・指定方法
	$("input[name=rdoMenuCode]").click(function(){
		asRdoChangeSearch(0);
	})
	// 食材コード・指定方法
	$("input[name=rdoSyokuzaiCode]").click(function(){
		asRdoChangeSearch(1);
	})
	// 食材指定画像押下時(虫眼鏡)
	$("#idSyokuzaiShitei").live("click", function(){
		asSyokuzaiSearchLayer(<%=P_CON_SYOKUZAI_POP_HYOJIKBN_SYOKUZAISITEI%>);
	})
	
	//食材変更の食材設定レイヤの背景押下時処理
	$(".PopupBackgroundWrapper_SyokuzaiChange").live("click", function(){
		asChangeLayerSyokuzaiChange();
	});
	//食材変更の食材設定レイヤの閉じる押下時処理
	$(".ChangeLayer_SyokuzaiChange").live("click", function(){
		asChangeLayerSyokuzaiChange();
	});
	
	afGetYoubi();
	
	asCmdBtnDisplayChange(1);
	
	//検索画面初期表示処理
	asReset(false);

    //自動検索処理
	if ($("#hidSeniSyokuzaiCodeMulti").val() != ""){
	    asAutoSearch();
	}
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asAutoSearch
'*	機能概要    : 自動検索処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 23.10.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'***************************************************f*********************
%>
function asAutoSearch() {
    // 一番上にScrollTopさせる
    $(window).scrollTop(0);
    $("#divGenkaUpdate").html('');
    $("#divGenkaUpdate").hide();
				
    // 検索条件（初期値）
    $("#selKensu").val("10");
    $("input[name=rdoMeisaiTani]:checked").val("1")
    $("input[name=rdoSyokuzaiCode]").val("2");
    $("input[name='rdoMenuCode']:checked").val("1")
    
    // 入力検索条件をチェック
    if (asCheckInput() == false) {return;};
    // 検索実行
    asMeisaiSearch();
    }

<%
'************************************************************************
'*	JS関数名    : asRecipeDownload_CallBack
'*	機能概要    : レシピダウンロード
'*	引数        : xCount：件数　xStatus：結果
'*	備考        : 
'*  更新履歴    : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by h.ishikawa
'***************************************************f*********************
%>
function asRecipeDownload_CallBack(xCount, xStatus) {
    
    if (Number(xCount) < 0) {
        alert("ダウンロード処理でエラーが発生しました。");
    } else if (Number(xCount) == 0) {
        alert("ダウンロードデータはありませんでした。");
    } else if (Number(xCount) > "<%= P_CON_CSVOUTPUT_MAXRECORDS %>") {
        alert("対象が多すぎます。検索条件を追加して下さい。");
    } else {
        $("#divMeisai").show();
        frmRecipeDownload.submit();
    }
    afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCmdBtnDisplayChange
'*	機能概要    : コマンド部表示・表示制御
'*	引数        : xPhase 0:全非表示 1:初期表示 2:明細表示
'*	備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'***************************************************f*********************
%>
function asCmdBtnDisplayChange(xPhase){
var xHanseihinRecipeTani

	<%if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then%>
		if($("#hidHanseihinRecipeTani").val() == undefined){
			xHanseihinRecipeTani = 0;
		}else{
			xHanseihinRecipeTani = $("#hidHanseihinRecipeTani").val();
		}
	<%end if%>
    
	switch(xPhase){
		case 0:
		//全非表示
			<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
				$("img[name=imgCmdMenuRecipe]").css("display", "none");
				$("img[name=imgCmdHanseihinRecipe]").css("display", "none");
			<%else%>
				$("img[name=imgCmdMenuRecipe]").css("display", "none");
				$("img[name=imgCmdHanseihinRecipe]").css("display", "none");
			<%end if%>
			$("img[name=imgCmdSearch]").css("display", "none");
			$("img[name=imgCmdUploadHistory]").css("display", "none");
			$("img[name=imgCmdUpload]").css("display", "none");
			$("img[name=imgCmdSyokuzaiChange]").css("display", "none");
			$("img[name=imgDownload]").css("display","none");　
			break;
		case 1:
		//初期全表示
			<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
				$("img[name=imgCmdMenuRecipe]").css("display", "none");
			    $("img[name=imgCmdHanseihinRecipe]").css("display", "block");			   
			<%else%>
				$("img[name=imgCmdMenuRecipe]").css("display", "block");
	    		$("img[name=imgCmdHanseihinRecipe]").css("display", "none");	    		
	    		<%end if%>

			$("img[name=imgCmdSearch]").css("display", "block");
			$("img[name=imgCmdUploadHistory]").css("display", "block");
			$("img[name=imgCmdUpload]").css("display", "block");
			
			$("img[name=imgCmdSyokuzaiChange]").css("display", "none");
			$("img[name=imgCmdGenkaKoushin]").css("display", "none");
			$("img[name=imgDownload]").css("display","none");    
			break;
		case 2:
		//明細全表示
			<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
				$("img[name=imgCmdMenuRecipe]").css("display", "none");
				$("img[name=imgCmdHanseihinRecipe]").css("display", "block");
				$("img[name=imgCmdGenkaKoushin]").css("display", "block");
				
			<%else%>
				$("img[name=imgCmdMenuRecipe]").css("display", "block");
			    $("img[name=imgCmdHanseihinRecipe]").css("display", "none");
			   
				if(xHanseihinRecipeTani == <%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO%>){
					$("img[name=imgCmdGenkaKoushin]").css("display", "block");
				}else{
					$("img[name=imgCmdGenkaKoushin]").css("display", "none");
				}
				<%end if%>
			$("img[name=imgCmdSearch]").css("display", "block");
			$("img[name=imgCmdUploadHistory]").css("display", "block");
			$("img[name=imgCmdUpload]").css("display", "block");
			$("img[name=imgCmdSyokuzaiChange]").css("display", "block");
			$("img[name=imgDownload]").css("display","block");　　　　

			break;
	}
	
	
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'***************************************************f*********************
%>
function asCheckInput(){
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
	<%'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■%>
		var xMeisaiTani = $("input:radio[name='rdoMeisaiTani']:checked").val() -0;

		if(xMeisaiTani == <%=P_CON_MENUTANI_GYOTAITENPO%> || xMeisaiTani == <%=P_CON_MENUTANI_GYOTAI%>){
			<%'業態名：必須チェック%>
		    xValues = $("#idGyotaiSelector").val() || [];
			if (xValues.length == 0) {
				<%'業態名を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "業態名"));
				$("#idGyotaiSelector").focus();
				return false;
			}
		}
		if(xMeisaiTani == <%=P_CON_MENUTANI_GYOTAITENPO%> || xMeisaiTani == <%=P_CON_MENUTANI_TENPO%>){
			<%'店舗名：必須チェック%>
			xValues = $("#idTenpoSelector").val() || [];
			if (xValues.length == 0) {
				<%'店舗名を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
				$("#idTenpoSelector").focus();
				return false;
			}
		}
		
		<%'メニューグループ：必須チェック%>
		xValues = $("#idMenuGroupSelector").val() || [];
		if (xValues.length == 0) {
			<%'メニューグループを選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニューグループ"));
			$("#idMenuGroupSelector").focus();
			return false;
		}
		<%'メニュー部門：必須チェック%>
		xValues = $("#idMenuBumonSelector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー部門を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー部門"));
			$("#idMenuBumonSelector").focus();
			return false;
		}
		<%'メニュー分類1：必須チェック%>
		xValues = $("#idMenuBunrui1Selector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー分類1を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー分類1"));
			$("#idMenuBunrui1Selector").focus();
			return false;
		}
		<%'メニュー分類2：必須チェック%>
		xValues = $("#idMenuBunrui2Selector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー分類2を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー分類2"));
			$("#idMenuBunrui2Selector").focus();
			return false;
		}

	<%end if%>

	
	//メニューコードチェック
	switch($("input[name='rdoMenuCode']:checked").val() - 0) {
	case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
		<%'メニューコードFrom/To：不正文字チェック・大小チェック%>
		cfValidateSQL_ById("txtMenuCodeFrom");
		cfConvertToHankaku_ById("txtMenuCodeFrom");
		if (!cfValidateHankakuLength_ById("txtMenuCodeFrom", 14)) {
			return false;
		}
		if ($("input[name='rdoMenuCode']:checked").val() - 0 == <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>) {
			cfValidateSQL_ById("txtMenuCodeTo");
			cfConvertToHankaku_ById("txtMenuCodeTo");
			if (!cfValidateHankakuLength_ById("txtMenuCodeTo", 14)) {
				return false;
			}
			if ($("#txtMenuCodeFrom").val() != "" && $("#txtMenuCodeTo").val() != "") {
				if ($("#txtMenuCodeFrom").val() > $("#txtMenuCodeTo").val()) {
					alert("コードの範囲指定が誤っています");
					$("#txtMenuCodeFrom").focus();
					return false;
				}
			}
		} else {
			$("#txtMenuCodeTo").val("");
		}
		break;
	case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
		<%'メニューコード：不正文字チェック・桁数チェック%>
		cfValidateSQL_ById("txtMenuCodeTextArea");
		cfConvertToHankaku_ById("txtMenuCodeTextArea");
		var xArray = $("#txtMenuCodeTextArea").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$("#hidMenuCodeMulti").val(jQuery.trim(xArray[xIdx]));
				if (!cfValidateHankakuLength_ById("hidMenuCodeMulti", 14)) {
					$("#txtMenuCodeTextArea").focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_MENU_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_MENU_CODE_MULTIPLE %>件まで指定可能です");
			$("#txtMenuCodeTextArea").focus();
			return false;
		}
		break;
	}
	<%'メニュー名称：不正文字ﾁｪｯｸ%>
	cfValidateSQL_ById("txtMenuName");
	if (!cfValidateZenkakuLength_ById("txtMenuName", 50)) {
		return false;
	}


	//日付妥当性チェック
	if (!cfValidateIsDate_ById("idTaisyoYear", "idTaisyoMonth", "idTaisyoDay")) {
		return false;
	}
	

	<%if apintRecipePhase = P_CON_SHORI_MODE_HANSEIHIN then%>
	<%'■■■半製品ﾚｼﾋﾟ■■■%>
		<%'大分類：必須チェック%>
		xValues = $("#idDaiBunruiSelector").val() || [];
		if (xValues.length == 0) {
			<%'大分類を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "大分類"));
			$("#idDaiBunruiSelector").focus();
			return false;
		}
		<%'中分類：必須チェック%>
		xValues = $("#idChuBunruiSelector").val() || [];
		if (xValues.length == 0) {
			<%'中分類を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "中分類"));
			$("#idChuBunruiSelector").focus();
			return false;
		}
	<%end if%>
	
	//食材コードチェック
	switch($("input[name='rdoSyokuzaiCode']:checked").val() - 0) {
	case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
	case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
		<%'食材コードFrom/To：不正文字チェック・大小チェック%>
		cfValidateSQL_ById("txtSyokuzaiCode_From");
		cfConvertToHankaku_ById("txtSyokuzaiCode_From");
		if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_From", 14)) {
			return false;
		}
		if ($("input[name='rdoSyokuzaiCode']:checked").val() - 0 == <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>) {
			cfValidateSQL_ById("txtSyokuzaiCode_To");
			cfConvertToHankaku_ById("txtSyokuzaiCode_To");
			if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_To", 14)) {
				return false;
			}
			if ($("#txtSyokuzaiCode_From").val() != "" && $("#txtSyokuzaiCode_To").val() != "") {
				if ($("#txtSyokuzaiCode_From").val() > $("#txtSyokuzaiCode_To").val()) {
					alert("食材コードの範囲指定が誤っています");
					$("#txtSyokuzaiCode_From").focus();
					return false;
				}
			}
		} else {
			$("#txtSyokuzaiCode_To").val("");
		}
		break;
	case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
		<%'食材コード：不正文字チェック・桁数チェック%>
		cfValidateSQL_ById("txtSyokuzaiCode");
		cfConvertToHankaku_ById("txtSyokuzaiCode");
		var xArray = $("#txtSyokuzaiCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$("#hidSyokuzaiCodeMulti").val(jQuery.trim(xArray[xIdx]));
				if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeMulti", 14)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_MENU_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_MENU_CODE_MULTIPLE %>件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}
		break;
	}
	<%'食材名称：不正文字ﾁｪｯｸ%>
	cfValidateSQL_ById("txtSyokuzaiName");
	if (!cfValidateZenkakuLength_ById("txtSyokuzaiName", 50)) {
		return false;
	}

}


<%
'************************************************************************
'*	JS関数名    : afChkRecipeSyokuzaiChange
'*	機能概要    : 食材変更更新前チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'***************************************************f*********************
%>
function afChkRecipeSyokuzaiChange(){
	var xBeforeSyokuzaiCd
	var xAfterSyokuzaiCd

	xBeforeSyokuzaiCd = $("#hidBeforeSyokuzaiCd").val();
	
	if(xBeforeSyokuzaiCd == ''){
		alert("変更前食材が指定されていません。");
		return false;
	}
	
	xAfterSyokuzaiCd  = $("#hidAfterSyokuzaiCd").val();
	if(xAfterSyokuzaiCd == ''){
		alert("変更後食材が指定されていません。");
		return false;
	}
	
	if(xBeforeSyokuzaiCd == xAfterSyokuzaiCd){
		alert("同一食材です。");
		return false;
	}
	return true;
}
<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	}else{
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asSetKensakuDisplay(vFlg){
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
		// ガイダンス部非表示化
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
		// ガイダンス部表示化
		$("#idGuidanceLink").css("visibility","visible");
	}
}

<%
'************************************************************************
'*	JS関数名    : asOpenSyokuzaiSearchSubWin
'*	機能概要    : 食材検索ウィンドウ起動
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
//企業食材検索ｳｨﾝﾄﾞｳオープン
function asOpenSyokuzaiSearchSubWin(){
	asWindowClose();
	
	var url	
	url = 'syokuzai_pop_vbs.asp'
	url = url + '?hidPhase=1';
	url = url + '&hidHyojiKbn=<%=P_CON_SYOKUZAI_POP_HYOJIKBN_SYOKUZAISITEI%>';

	var option

	option = 'width=830,height=650,'
	option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	subWin.focus();
}


<%
'************************************************************************
'*	JS関数名    : asSyokuzaiSearchLayer
'*	機能概要    : 食材検索例レイヤー起動
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
//企業食材検索ｳｨﾝﾄﾞｳオープン
function asSyokuzaiSearchLayer(xPhase){
	var xTaisyobi
	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	if($("#hidTaisyobi").val()===undefined){
		xTaisyobi = $("#idSelect_Common_KitenDay").val();
	}else{
    	xTaisyobi = $("#hidTaisyobi").val();
    }
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divSyokuzaiSearchLayer").load
		(  "../tmf310/syokuzai_layer_vbs.asp"
		 , {  hidPhase    			: 1
		    , hidLogName			: "<%=apstrLogName%>"
			, hidHyojiKbn 			: xPhase
			, hidTaisyobi 			: xTaisyobi
		   }
         , function(text, status) {asSyokuzaiSearchLayer_CallBack(text, status);}
        );
}
function asSyokuzaiSearchLayer_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				afShowLayer("divSyokuzaiSearchFrame");
				break;
		}
	} else {
		// ajaxエラー
		//afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divSyokuzaiSearchLayer").html(text);
		$("#divSyokuzaiSearchLayer").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	
}


<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行前処理(メニューレシピ)(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asMeisaiSearch() {
    
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	var xPhase = '';
	var xMeisaiTani = 0;
	var jIdx;
	var jSelCnt = 0;
	var xSentekunasiFlg = 0;
	
	xMeisaiTani = $("input:radio[name='rdoMeisaiTani']:checked").val() -0;
	
	switch (xMeisaiTani) {
		case 1:
			//業態/店舗明細画面へ
			xPhase = <%=P_CON_SHORI_MODE_MEISAI_GYOTAITENPO%>;
			break;
		case 2:
			//-- 選択業態チェック
			for (jIdx=0; jIdx<document.getElementById("idGyotaiSelector").options.length; jIdx++){
				if (document.getElementById("idGyotaiSelector").options[jIdx].selected){
					if(jIdx==0){
						xSentekunasiFlg = 1;
						break;
					}
					jSelCnt = jSelCnt + 1;
					if(jSelCnt >1){
						break;
					}
				}
			}
			if(jSelCnt == 1 && xSentekunasiFlg == 0){
				//業態単一選択時
				xPhase = <%=P_CON_SHORI_MODE_MEISAI_TANITU%>;
			}else{			
				//業態複数選択時
				xPhase = <%=P_CON_SHORI_MODE_MEISAI_MULTI%>;
			}
			break;
		case 3:
			//-- 選択店舗チェック
			for (jIdx=0; jIdx<document.getElementById("idTenpoSelector").options.length; jIdx++){
				if (document.getElementById("idTenpoSelector").options[jIdx].selected){
					if(jIdx==0){
						xSentekunasiFlg = 1;
						break;
					}
					jSelCnt = jSelCnt + 1;
					if(jSelCnt >1){
						break;
					}
				}
			}

			if(jSelCnt == 1 && xSentekunasiFlg == 0){
				//店舗 単一選択時
				xPhase = <%=P_CON_SHORI_MODE_MEISAI_TANITU%>;
			}else{
				//店舗 複数選択時
				xPhase = <%=P_CON_SHORI_MODE_MEISAI_MULTI%>;
			}
			break;	
	}
		
	// 明細Divをクリア
	$("#divMeisai").html('');
	// レシピ設定Divをクリア
	$("#idMeisaiTestLayer").html('');	
	// 食材変更Divをクリア
	$("#idRecipeChangeLayer").html('');
	// 食材検索Divをクリア
	$("#divSyokuzaiSearchLayer").html('');
	$("#idMeisaiSyokuzaiSetteiLayer").html('');
	// 検索後フラグをデフォルトへ
	$("#hidKensakuAfterFlg").val(0);
	
	asMeisaiSearchAjax(xPhase,0)
}
<%
'************************************************************************
'*	JS関数名    : asMeisaiSearchAjax
'*	機能概要    : 検索実行処理(メニューレシピ)(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
%>
function asMeisaiSearchAjax(xPhase,xKensakuAfterFlg){
	var xMeisaiTani
	var xGyotaiList
	var xTenpoList
	var xSelGyotaiCd
	var xSelTenpoCd
	var xMenuSiyoFlg
	
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(0);
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// 明細Divを非表示化
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	$("#hidPhase").val(xPhase);
	switch (xPhase) {
		case <%=P_CON_SHORI_MODE_MEISAI_GYOTAITENPO%>:
		case <%=P_CON_SHORI_MODE_MEISAI_TANITU%>:
			
			if($("#hidSelGyotaiCd").val()===undefined){
				xSelGyotaiCd = "";
			}else{
		    	xSelGyotaiCd = $("#hidSelGyotaiCd").val();
		    }
			if($("#hidSelTenpoCd").val()===undefined){
				xSelTenpoCd = "";
			}else{
		    	xSelTenpoCd = $("#hidSelTenpoCd").val();
		    }
			if($("#hidMenuSiyoFlg").val()===undefined){
				xMenuSiyoFlg = "";
			}else{
		    	xMenuSiyoFlg = $("#hidMenuSiyoFlg").val();
		    }
		    break;
		case <%=P_CON_SHORI_MODE_MEISAI_MULTI%>:
			xGyotaiList='';
			xSelGyotaiCd='';
			xSelTenpoCd='';
			xMenuSiyoFlg='';
			break;
	}
	
	xMeisaiTani = $("input:radio[name='rdoMeisaiTani']:checked").val() -0;
	switch (xMeisaiTani) {
		case <%=P_CON_MENUTANI_GYOTAITENPO%>:
			xGyotaiList=$("#idGyotaiSelector").val().join();
			xTenpoList=$("#idTenpoSelector").val().join();
			break;
		case <%=P_CON_MENUTANI_GYOTAI%>:
			xGyotaiList=$("#idGyotaiSelector").val().join();
			xTenpoList="";
			
			break;
		case <%=P_CON_MENUTANI_TENPO%>:
			xGyotaiList="";
			xTenpoList=$("#idTenpoSelector").val().join();
			break;
	}
	
	var xSelRdoMenuCode
	var xMenuCodeFrom
	var xMenuCodeTo
	var i
	var xTemp
	var xTempArray 
	
	xSelRdoMenuCode = $("input:radio[name='rdoMenuCode']:checked").val() -0;
	
	switch(xSelRdoMenuCode){
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			i;
			xTemp = $("#txtMenuCodeTextArea").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
				} else {
					xTempArray.splice(i, 1);
				}
			}
			$("#hidMenuCodeMulti").val( xTempArray.join(",") );
			
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidMenuCodeMulti").val()=="") {
				$("#txtMenuCodeFrom").val("");
				$("#txtMenuCodeTo").val("");
			}
			xMenuCodeFrom = "";
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = $("#txtMenuCodeTo").val();
			break;
		
	}
	
	var xSelRdoSyokiDispSyokuzaiSearchCode
	var xSyokiDispSyokuzaiSearchCodeFrom
	var xSyokiDispSyokuzaiSearchCodeTo
	var xSyokiDispSyokuzaiSearchCodeMulti = "";
	
	xSelRdoSyokiDispSyokuzaiSearchCode = $("input:radio[name='rdoSyokuzaiCode']:checked").val() -0;

	switch(xSelRdoSyokiDispSyokuzaiSearchCode){
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			i;
			xTemp = $("#txtSyokuzaiCode").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
				} else {
					xTempArray.splice(i, 1);
				}
			}
			xSyokiDispSyokuzaiSearchCodeMulti = xTempArray.join(",");
			$("#hidSyokuzaiCodeMulti").val(xSyokiDispSyokuzaiSearchCodeMulti);
			//alert(xSyokiDispSyokuzaiSearchCodeMulti);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidSyokuzaiCodeMulti").val()=="") {
				//$("#rdoMenuCode").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#txtSyokuzaiCode_From").val("");
				$("#txtSyokuzaiCode_To").val("");
			}
			xSyokiDispSyokuzaiSearchCodeFrom = "";
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = $("#txtSyokuzaiCode_To").val();
			break;
		
	}
	
	
	
	//食材変更用食材指定コード
	var xSyokuzaiShiteiCd
	if ($("#hidSyokuzaiShiteiCd").val() === undefined){
		xSyokuzaiShiteiCd = "";
	}else{
		xSyokuzaiShiteiCd = $("#hidSyokuzaiShiteiCd").val();
	}
	
	var xHoukou
	if ($("#hidPageHoukou").val() === undefined){
		xHoukou = "";
	}else{
		xHoukou = $("#hidPageHoukou").val();
	}
	var xRcdNumber
	if ($("#hidRecNum").val() === undefined){
		xRcdNumber = "";
	}else{
		xRcdNumber = $("#hidRecNum").val();
	}
	var xGyotaiTenpoTransitionFlg
	if ($("#hidGyotaiTenpoTransitionFlg").val() === undefined){
		xGyotaiTenpoTransitionFlg = 0;
	}else{
		xGyotaiTenpoTransitionFlg = $("#hidGyotaiTenpoTransitionFlg").val() -0;
	}

	var xSearchMenuNm         //メニュー名称
	var xSearchSyokuzaiNm     //食材名称

	if ($("#hidSeniSyokuzaiCodeMulti").val() != ""){
	    xSearchMenuNm = "";
	    xSearchSyokuzaiNm = "";
	    $("#hidSeniSyokuzaiCodeMulti").val("");  //自動検索時は一度きりのため空にする
    }else{
	    xSearchMenuNm = afAjaxSearch_EscapeSJIS($("#txtMenuName").val())
	    xSearchSyokuzaiNm = afAjaxSearch_EscapeSJIS($("#txtSyokuzaiName").val())
    }

	var xKitenbi
	var xGetsudo
	xKitenbi = $("#hidKitenbi").val();
	xGetsudo = $("#hidGetsudoTo").val();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap ={  hidPhase    		: xPhase
		    , hidLogName				: "<%=apstrLogName%>"
			, hidMeisaiTani 			: xMeisaiTani
			, hidStrSyoriTime			: $("#hidStrSyoriTime").val()
			, hidKitenbi				: xKitenbi
			, hidGetsudoTo				: xGetsudo
			, hidKensakuAfterFlg		: xKensakuAfterFlg
		    , selKensu					: $("#selKensu").val()
		    , hidSelGyotaiList			: xGyotaiList
		    , hidSelTenpoList			: xTenpoList
		    , hidSelGyotaiCd			: xSelGyotaiCd
		    , hidSelTenpoCd				: xSelTenpoCd
		    , hidMenuSiyoFlg			: xMenuSiyoFlg
		    , hidMenuGroupList			: $("#idMenuGroupSelector").val().join()
		    , hidMenuBumonList			: $("#idMenuBumonSelector").val().join()
		    , hidMenuBunrui1List		: $("#idMenuBunrui1Selector").val().join()
		    , hidMenuBunrui2List		: $("#idMenuBunrui2Selector").val().join()
		    , hidMenuCodeSearchKbn		: xSelRdoMenuCode
		    , txtMenuCodeFrom			: xMenuCodeFrom
		    , txtMenuCodeTo				: xMenuCodeTo
		    , hidMenuCodeMulti			: $("#hidMenuCodeMulti").val()
		    , hidSearchMenuNm			: xSearchMenuNm
		    , Taisyo_Year 				: $("#idTaisyoYear").val()
		    , Taisyo_Month 				: $("#idTaisyoMonth").val()
		    , Taisyo_Day 				: $("#idTaisyoDay").val()
		    , hidSyokuzaiCodeSearchKbn	: xSelRdoSyokiDispSyokuzaiSearchCode
		    , txtSyokuzaiCodeFrom		: xSyokiDispSyokuzaiSearchCodeFrom
		    , txtSyokuzaiCodeTo			: xSyokiDispSyokuzaiSearchCodeTo
		    , hidSyokuzaiCodeMulti		: xSyokiDispSyokuzaiSearchCodeMulti
		    , hidSearchSyokuzaiNm		: xSearchSyokuzaiNm
		    , hidPageHoukou 			: xHoukou
		    , hidRecNum 				: xRcdNumber
		    , hidSyokuzaiShiteiCd  		: xSyokuzaiShiteiCd
		    , hidGyotaiTenpoTransitionFlg : xGyotaiTenpoTransitionFlg
		    , hidWkDeleteThroughFlg		  : $("#hidWkDeleteThroughFlg").val()
	}
	//asDebugShowMap(xDataMap);
	$("#divMeisai").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , xDataMap
         , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
	
	if (status == "success") {
	    switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(1);
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(1);
				break;
			default:	// 正常終了
			    // 明細Divを表示化
                $("#divMeisai").show();

				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(2);
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		// コマンドボタンの表示制御	
		asCmdBtnDisplayChange(1);
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);


	// ajaxWait画面非表示化
	afAjaxWaitHide();
	
}


<%
'************************************************************************
'*	JS関数名    : asMeisaiRecipeSearch
'*	機能概要    : レシピ設定画面表示処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function asMeisaiRecipeSearch(xMenuCd,xRecipeSetteiTani,xMenuSiyoFlg) {
	
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
    $("#hidMenuSiyoFlg").val(xMenuSiyoFlg);
	// 食材変更Divをクリア
	$("#idRecipeChangeLayer").html('');
	$("#idRecipeSetteiLayer").html('');
	$("#divSyokuzaiSearchLayer").html('');
	$("#idMeisaiTestLayer").html('');
    
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	$("#idMeisaiTestLayer").load
		(  "../tmf310/recipe_ajax_search.asp"
		 , {  hidPhase    				: <%=P_CON_SHORI_MODE_RECIPE_SETTEI%>
		    , hidLogName				: "<%=apstrLogName%>"
		    , hidStrSyoriTime			: $("#hidStrSyoriTime").val()
		    , hidSelGyotaiCd 			: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd 			: $("#hidSelTenpoCd").val()
    		, hidMenuSiyoFlg			: $("#hidMenuSiyoFlg").val()
    		, hidMenuPhase				: $("#hidMenuPhase").val()
    		, hidSelMenuCd				: xMenuCd
    		, hidDefRecipeTani			: xRecipeSetteiTani
    		, hidHanseihinRecipeTani	: $("#hidHanseihinRecipeTani").val()
			, hidKitenbi				: $("#hidKitenbi").val()
			, hidGetsudoTo				: $("#hidGetsudoTo").val()
			, hidTaisyobi				: $("#hidTaisyobi").val()
		    , hidGyotaiTenpoTransitionFlg : $("#hidGyotaiTenpoTransitionFlg").val()
		   }
         , function(text, status) {asMeisaiRecipeSearch_CallBack(text, status);}
        );
}
function asMeisaiRecipeSearch_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
   
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				$("#divMeisai").hide();
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 他ユーザ削除
				$("#divMeisai").hide();
				afShowMessage("<%= MSG_ERR002%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				afShowLayer("divRecipeSetteiFrame");
				
				//曜日設定
				afGetYoubiRecipeSetteiDisp();
				//各金額計算
				asMathTotalKingaku(0,1);
				asMathTotalKingaku(0,2);
				asMathTotalKingaku(2,1);
				asMathTotalKingaku(2,2);
				
				//レシピ画面参照設定
				if($("#hidMenuSiyoFlg").val()==<%=P_CON_GYOTAIMENU%>){
				//業態ﾒﾆｭｰ
					$(".referenceClass").removeClass("nodisp");
				}else{
				//店舗ﾒﾆｭｰ
					if($("#hidActiveRecipeTani").val()==<%=P_CON_RECIPEKBN_TENPO%>){
					//店舗設定の場合
						$(".referenceClass").removeClass("nodisp");
					}else{
					//業態/店舗設定の場合
						$(".referenceClass").addClass("nodisp");
					}
				}
				break;
		}
	} else {
		// ajaxエラー
		<%If apblnConst_DebugMode Then%>
		afShowMessage("<%= MSG_ERR001%>");
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(2);
}

<%
'************************************************************************
'*	JS関数名    : asAttacheULDL
'*	機能概要    : 添付資料画面表示(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asAttacheULDL(xSonzaiFlg,xMenuCd,xRecipeSetteiTani,xMenuSiyoFlg,xOldNewKbn) {

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idAttacheLayer").load
		(  "../tmf310/attache_ajax_search.asp"
		 , {  hidPhase    				: <%=P_CON_SHORI_MODE_ATTACHE%>
		    , hidLogName				: "<%=apstrLogName%>"
			, hidAttacheSonzaiFlg 		: xSonzaiFlg
		    , hidSelGyotaiCd 			: $("#hidSelGyotaiCd").val()
		    , hidSelTenpoCd 			: $("#hidSelTenpoCd").val()
    		, hidMenuSiyoFlg			: xMenuSiyoFlg
    		, hidMenuPhase				: $("#hidMenuPhase").val()
    		, hidSelMenuCd				: xMenuCd
    		, hidDefRecipeTani			: xRecipeSetteiTani
    		, hidTaisyobi				: $("#hidTaisyobi").val()
    		, hidOldNewKbn				: xOldNewKbn    		
		    , hidGyotaiTenpoTransitionFlg : $("#hidGyotaiTenpoTransitionFlg").val()
		   }
         , function(text, status) {asAttacheULDL_CallBack(text, status);}
        );
}
function asAttacheULDL_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認

	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				afShowLayer("idAttacheFrame");
				break;
		}
	} else {
		// ajaxエラー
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
'*	JS関数名    : afGetYoubi
'*	機能概要    : 対象日曜日名表示
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function afGetYoubi(){
	<% csGetDayname "$('#idTaisyoYear')[0]", "$('#idTaisyoMonth')[0]", "$('#idTaisyoDay')[0]","Youbi" %>
}


<%
'************************************************************************
'*	JS関数名    : asHanseihinMeisaiSearch
'*	機能概要    : 検索実行前処理(半製品レシピ)(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asHanseihinMeisaiSearch() {
	
		
	// 明細Divをクリア
	$("#divMeisai").html('');
	// レシピ設定Divをクリア
	$("#idMeisaiTestLayer").html('');	
	// 食材変更Divをクリア
	$("#idRecipeChangeLayer").html('');
	// 食材検索Divをクリア
	$("#divSyokuzaiSearchLayer").html('');
	$("#idMeisaiSyokuzaiSetteiLayer").html('');
	// 検索後フラグをデフォルトへ
	$("#hidKensakuAfterFlg").val(0);
	
	asHanseihinMeisaiSearchAjax(0)
}
<%
'************************************************************************
'*	JS関数名    : asHanseihinMeisaiSearchAjax
'*	機能概要    : 検索実行（半製品）（ajax）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asHanseihinMeisaiSearchAjax(xKensakuAfterFlg){
	var xSetteiRecipeTani
	var xRecipeTani
	var xTenpoCd
	var xSelTenpoCd
	
	// コマンドボタンの表示制御	
	asCmdBtnDisplayChange(0);
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// 明細Divを非表示化
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	//xSetteiRecipeTani = $("#hidRecipeTani").val() -0;
	if($("#hidRecipeTani").val() == undefined){
		xRecipeTani = 0;
	}else{
		if($("#hidHanseihinRecipeTani").val() == undefined){
			xRecipeTani = $("input:radio[name='rdoRecipeTani']:checked").val() -0
		}else{
			xRecipeTani = $("#hidHanseihinRecipeTani").val()
		}
	}
	switch (xRecipeTani) {
		case <%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO%>:
			xTenpoCd = 0;
			break;
		case <%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO%>:
			xTenpoCd = $("#idTenpoSelector").val();
			break;
	}
	var xSelRdoMenuCode
	var xMenuCodeFrom
	var xMenuCodeTo
	
	xSelRdoMenuCode = $("input:radio[name='rdoMenuCode']:checked").val() -0;
	//alert("xSelRdoMenuCode=" + xSelRdoMenuCode);
	switch(xSelRdoMenuCode){
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			var i;
			var xTemp = $("#txtMenuCodeTextArea").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			var xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
				} else {
					xTempArray.splice(i, 1);
				}
			}
			$("#hidMenuCodeMulti").val( xTempArray.join(",") );
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidMenuCodeMulti").val()=="") {
				//$("#rdoMenuCode").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#txtMenuCodeFrom").val("");
				$("#txtMenuCodeTo").val("");
			}
			xMenuCodeFrom = "";
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			xMenuCodeFrom = $("#txtMenuCodeFrom").val();
			xMenuCodeTo = $("#txtMenuCodeTo").val();
			break;
		
	}
	//食材変更用食材指定コード
	var xSyokuzaiShiteiCd
	if ($("#hidSyokuzaiShiteiCd").val() === undefined){
		xSyokuzaiShiteiCd = "";
	}else{
		xSyokuzaiShiteiCd = $("#hidSyokuzaiShiteiCd").val();
	}
	
	var xHoukou
	if ($("#hidPageHoukou").val() === undefined){
		xHoukou = "";
	}else{
		xHoukou = $("#hidPageHoukou").val();
	}
	var xRcdNumber
	if ($("#hidRecNum").val() === undefined){
		xRcdNumber = "";
	}else{
		xRcdNumber = $("#hidRecNum").val();
	}

	var xSelRdoSyokiDispSyokuzaiSearchCode
	var xSyokiDispSyokuzaiSearchCodeFrom
	var xSyokiDispSyokuzaiSearchCodeTo
	var xSyokiDispSyokuzaiSearchCodeMulti = "";
	
	xSelRdoSyokiDispSyokuzaiSearchCode = $("input:radio[name='rdoSyokuzaiCode']:checked").val() -0;

	switch(xSelRdoSyokiDispSyokuzaiSearchCode){
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			// 改行ごとに配列化して各要素に対してチェックを行う
			i;
			xTemp = $("#txtSyokuzaiCode").val()
			xTemp = xTemp.replace(/\r\n/g, ",");
			xTemp = xTemp.replace(/\r/g, ",");
			xTemp = xTemp.replace(/\n/g, ",");
			xTempArray = xTemp.split(",");
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
				} else {
					xTempArray.splice(i, 1);
				}
			}
			xSyokiDispSyokuzaiSearchCodeMulti = xTempArray.join(",");
			$("#hidSyokuzaiCodeMulti").val(xSyokiDispSyokuzaiSearchCodeMulti);
			// コード指定がない場合、値指定の指定コードなしに変換
			if ($("#hidSyokuzaiCodeMulti").val()=="") {
				//$("#rdoMenuCode").val(<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>);
				$("#txtSyokuzaiCode_From").val("");
				$("#txtSyokuzaiCode_To").val("");
			}
			xSyokiDispSyokuzaiSearchCodeFrom = "";
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = "";
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
			xSyokiDispSyokuzaiSearchCodeFrom = $("#txtSyokuzaiCode_From").val();
			xSyokiDispSyokuzaiSearchCodeTo = $("#txtSyokuzaiCode_To").val();
			break;
		
	}
	
	$("#hidPhase").val(<%=P_CON_SHORI_MODE_MEISAI_TANITU%>);
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xDataMap =
			{ hidPhase    				: <%=P_CON_SHORI_MODE_MEISAI_TANITU%>
		    , hidLogName				: "<%=apstrLogName%>"
		 	, hidMenuPhase 				: <%=apintRecipePhase%>
			, hidHanseihinRecipeTani	: xRecipeTani
			, hidKensakuAfterFlg		: xKensakuAfterFlg
		    , selKensu					: $("#selKensu").val()
		    , hidSelTenpoList			: xTenpoCd
		    , hidSelDaiBunruiList		: $("#idDaiBunruiSelector").val().join()
		    , hidSelChuBunruiList		: $("#idChuBunruiSelector").val().join()
		    , Taisyo_Year 				: $("#idTaisyoYear").val()
		    , Taisyo_Month 				: $("#idTaisyoMonth").val()
		    , Taisyo_Day 				: $("#idTaisyoDay").val()
		    , txtMenuCodeFrom 			: $("#txtMenuCodeFrom").val()
		    , txtMenuCodeTo 			: $("#txtMenuCodeTo").val()
		    , hidMenuCodeMulti 			: $("#hidMenuCodeMulti").val()
		    , hidHaisoBumonKbn 			: $("input:radio[name='rdoHaisobumonTani']:checked").val() -0
		    , hidMenuCodeSearchKbn		: $("input:radio[name='rdoMenuCode']:checked").val() -0
		    , hidSearchMenuNm			: afAjaxSearch_EscapeSJIS($("#txtMenuName").val())
		    , hidSyokuzaiCodeSearchKbn	: xSelRdoSyokiDispSyokuzaiSearchCode
		    , txtSyokuzaiCodeFrom		: xSyokiDispSyokuzaiSearchCodeFrom
		    , txtSyokuzaiCodeTo			: xSyokiDispSyokuzaiSearchCodeTo
		    , hidSyokuzaiCodeMulti		: xSyokiDispSyokuzaiSearchCodeMulti
		    , hidSearchSyokuzaiNm		: afAjaxSearch_EscapeSJIS($("#txtSyokuzaiName").val())
		    , hidSyokuzaiShiteiCd  		: xSyokuzaiShiteiCd
			, hidKitenbi				: $("#hidKitenbi").val()
			, hidGetsudoTo				: $("#hidGetsudoTo").val()
		    , hidSelTenpoCd				: $("#hidSelTenpoCd").val()
		    , hidPageHoukou 			: xHoukou
		    , hidRecNum 				: xRcdNumber
		    
		   }
	//asDebugShowMap(xDataMap);
	$("#divMeisai").load
		(  "../tmf310/meisai_ajax_search.asp"
		 , xDataMap
         , function(text, status) {asHanseihinMeisaiSearchAjax_CallBack(text, status);}
        );
}
function asHanseihinMeisaiSearchAjax_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(1);
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(1);
				break;
			default:	// 正常終了
			    // 明細Divを表示化
			    $("#divMeisai").show();
                
				// コマンドボタンの表示制御	
				asCmdBtnDisplayChange(2);
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		// コマンドボタンの表示制御	
		asCmdBtnDisplayChange(1);
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
	
}

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by ishikawa
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
		// selectの中身もクリアする
	    frmKensaku.reset();
	    afGetYoubi();
		//select 選択無し セット
		<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
			$("#idTenpoSelector").val(0);
			$("#idGyotaiSelector").val(0);
			$("#idMenuGroupSelector").val(0);
			$("#idMenuBumonSelector").val(0);
			$("#idMenuBunrui1Selector").val(0);
			$("#idMenuBunrui2Selector").val(0);
		<%else%>
			$("#idDaiBunruiSelector").val(0);
			$("#idChuBunruiSelector").val(0);
		<%end if%>
	}
	// Cookie値で初期化
	var xValue;
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		xValue = asGetCookieWithDefault("rdoMeisaiTani", "<%=P_CON_MENUTANI_GYOTAITENPO%>");
		$("input[name=rdoMeisaiTani]").val([xValue]);
	<%else%>
		xValue = asGetCookieWithDefault("rdoRecipeTani", "<%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO%>");
		$("input[name=rdoRecipeTani]").val([xValue]);
	<%end if%>
	asChangeSetteiTani(xValue);
	xValue = asGetCookieWithDefault("rdoMenuCode", "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoMenuCode]").val([xValue]);
	xValue = asGetCookieWithDefault("rdoSyokuzaiCode", "<%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>");
	$("input[name=rdoSyokuzaiCode]").val([xValue]);
	xValue = asGetCookieWithDefault("selKensu", "<% = P_CON_MAX_COUNT_DEFAULT %>");

	$("#selKensu").val([xValue]);

	$("#spanSyokuzaiShitei").html(' ');
	$("#hidSyokuzaiShiteiCd").val('');
				
	asRdoChangeSearch(0);
	asRdoChangeSearch(1);
	asChangeGuidanceDisplay(-1);

}

function asChangeSetteiTani(xVal){

	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		//明細単位変更時処理(メニュー)
			switch (xVal -0) {
				case <%=P_CON_MENUTANI_GYOTAI%>:
					$("select[name='selTenpoList']").attr("disabled","disabled")
					$("select[name='selGyotaiList']").removeAttr("disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI %>").removeAttr("disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_TENPO %>").attr("disabled","disabled");
					break;
				case <%=P_CON_MENUTANI_TENPO%>:
					$("select[name='selGyotaiList']").attr("disabled","disabled")
					$("select[name='selTenpoList']").removeAttr("disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI %>").attr("disabled","disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_TENPO %>").removeAttr("disabled");
					break;
				default:
					$("select[name='selGyotaiList']").removeAttr("disabled");
					$("select[name='selTenpoList']").removeAttr("disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI %>").removeAttr("disabled");
					$("#thSearch_<% = P_CON_GUIDANCE_TENPO %>").removeAttr("disabled");
					break;
			}
	<%else%>
		//レシピ単位変更時処理(半製品)
			<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
				switch (xVal -0) {
					case <%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO%>:
						$("select[name='selTenpoList']").attr("disabled","disabled")
						$("#thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>").attr("disabled","disabled");
						break;
					case <%=P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO%>:
						$("select[name='selTenpoList']").removeAttr("disabled");
						$("#thSearch_<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>").removeAttr("disabled");
						break;
				}
			<%end if%>
	<%end if%>
}
// -->
</script>
<%
End Sub


%>
