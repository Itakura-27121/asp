<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"



Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5  新規作成 by 森川
'*              : Rev 14.2.24 総売/純売空入力可能対応 by tamura
'*              : Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
	
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrwkComType <> CON_TENPO Then
		
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		
	End If
	
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	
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
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行

				asMeisaiSearch();
				break;
			
			case "imgUpdate":	// 『更新』（コマンド）
				// 入力検索条件をチェック
			    if (asCheckKoushinData() == false) {
			        $(".CanmaFormat").each(function(){
			            if($(this).val() != "" || ($(this).hasClass("SouUriage") == false)){
			                afCanmaFormat(this);
			            }
			        });
			        break;
                };
				
				//更新ボタン非表示
				$("#imgUpdate").toggle(false);
							
				//「更新してよろしいですか？」
				if (!confirm(MSG_COMF003)) {
					$(".CanmaFormat").each(function(){
						if($(this).val() != "" || ($(this).hasClass("SouUriage") == false)){
							afCanmaFormat(this);
						}
					});
					
					//更新ボタン表示
					$("#imgUpdate").toggle(true);
					
					break;
					};
								    
				//hidden項目の設定
				document.frmMeisai.hidShoriMode.value = 2;
	
				//submit処理
				document.frmMeisai.submit();
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御

	$("img[name=imgCmdSearch]").css("display", "block");
	
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	<% if apintDefault_ShoriMode = P_CON_SHORI_MODE_KOUSHIN then%>
		
		//検索条件入力部を非表示
		asSetKensakuDisplay(0);
		
		//検索条件を非表示
		$(".divKensakuJyoken").hide();
	
		// 初期表示メッセージを表示
		afShowMessage("<%=MSG_INF003%>");
	<% End If%>
	
	// --総売上入力時の処理
	$(".SouUriage").live("change", function(){
		var J_CON_BUNSEKI_SOUURI_ZEIKOMI = 0    //分析金額・総売上（税込）
		var J_CON_BUNSEKI_JUNURI_ZEIKOMI = 2    //分析金額・純売上（税込）
		var J_CON_TEXT_IDX  = 11 //テキストボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_TEXT_IDX);	//インデックスを切り出し
		var tax;		//消費税
		var taxrate = $("#idTaxRate"+index).val()	//消費税率の読み取り
		var uriage = $(this).val().replace(/,/g,'')- 0;    //総売上からカンマを外したもの
		
		if(uriage == ""){
			$("#idJunUriage"+index).text('');						//純売上にセット
			$("#idHidJunUriage"+index).val('');						//純売上(hidden)にセット
		}else{
		    if(isNaN(uriage)){
		        $("#idJunUriage"+index).text(0);			//純売上にセット
		        $("#idHidJunUriage"+index).val(0);			//純売上(hidden)にセット
		    } else {
		        $("#idJunUriage"+index).text(cfNumericToCommaString(uriage));			//純売上にセット
		        $("#idHidJunUriage"+index).val(cfNumericToCommaString(uriage));			//純売上(hidden)にセット
		        $("#idSouUriage"+index).val(cfNumericToCommaString(uriage));	
		    }
		}

        // 軽減税率開始日前の処理
		if($("#idReducedTaxRateFlg"+index).val() == 0){
		    if($(this).val() == "" || isNaN(uriage)){
		        $("#idSyouhizei"+index).val(0);							//消費税にセット
		        $("#idHidSyouhizei"+index).val(0);						//消費税(hidden)にセット
		    }else{
		        if ($("#idBunseki" ).val() ==J_CON_BUNSEKI_SOUURI_ZEIKOMI || $("#idBunseki" ).val() ==J_CON_BUNSEKI_JUNURI_ZEIKOMI){	
		            tax = uriage-uriage/(1+taxrate/100);} else {		//税込時消費税
		            tax = uriage*(taxrate/100);							//税抜き時消費税
		        }
		        tax = Math.floor(tax)	//小数点以下切り捨て 
		        $("#idHidSyouhizei"+index).val(tax);						//消費税(hidden)にセット
		        $("#idSyouhizei"+index).val(cfNumericToCommaString(tax));	//カンマ編集をして消費税にセット
		    }
		}

		$("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})
    
    // --消費税(合計)入力時の処理
	$(".Syouhizei").live("change", function(){
	    var J_CON_TEXT_IDX  = 11 //テキストボックスのidのインデックス部分
	    var index = $(this).attr("id").substring(J_CON_TEXT_IDX);	//インデックスを切り出し
		
	    $("#idHidSyouhizei"+index).val($("#idSyouhizei"+index).val());	//消費税(hidden)にセット

	    $("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})

    // --標準税率分・軽減税率分入力時の処理
	$(".ReducedTaxRate").live("change", function(){
	    var id = $(this).attr("id").split("_"); //id名を分割
	    var index = id[1];                      //インデックスを切り出し
        
	    var standardTaxRate = $("#idStandardTaxRate_"+index).val().replace(/,/g,'') - 0;    //消費税計算用に標準税率分からカンマを外す
	    var reducedTaxRate  = $("#idReducedTaxRate_"+index).val().replace(/,/g,'') - 0;     //消費税計算用に軽減税率分からカンマを外す
	    var tax = standardTaxRate + reducedTaxRate;
	   
	    $("#idHidStandardTaxRate"+index).val(standardTaxRate);						//標準税率分(hidden)にセット
	    $("#idHidReducedTaxRate"+index).val(reducedTaxRate);						//軽減税率分(hidden)にセット
	    $("#idStandardTaxRate_"+index).val(cfNumericToCommaString(standardTaxRate));
	    $("#idReducedTaxRate_"+index).val(cfNumericToCommaString(reducedTaxRate));

	    if (isNaN(tax)) {
	        $("#idHidSyouhizei"+index).val(0);						//消費税(hidden)にセット
	        $("#idSyouhizei"+index).text(0);	//カンマ編集をして消費税にセット
	    } else {
	        tax = Math.floor(tax);                                      //小数点以下切り捨て 
	        $("#idHidSyouhizei"+index).val(tax);						//消費税(hidden)にセット
	        $("#idSyouhizei"+index).text(cfNumericToCommaString(tax));	//カンマ編集をして消費税にセット
	        
	    }
	    
	    $("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})

	$(".GroupNumb").live("change", function(){
	    var J_CON_TEXT_IDX  = 11 //テキストボックスのidのインデックス部分
	    var index = $(this).attr("id").substring(J_CON_TEXT_IDX);	//インデックスを切り出し

	    var groupNumb = $("#idGroupNumb"+index).val().replace(/,/g,'')- 0;
	    $("#idGroupNumb"+index).val(cfNumericToCommaString(groupNumb));
	   
	    $("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})

	$(".KyakuNumb").live("change", function(){
	    var J_CON_TEXT_IDX  = 11 //テキストボックスのidのインデックス部分
	    var index = $(this).attr("id").substring(J_CON_TEXT_IDX);	//インデックスを切り出し

	    var kyakuNumb = $("#idKyakuNumb"+index).val().replace(/,/g,'')- 0;
	    $("#idKyakuNumb"+index).val(cfNumericToCommaString(kyakuNumb));

	    $("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})
	
	// --その他の項目入力時の処理
	
	$(".InputColum").live("change", function(){
		var J_CON_TEXT_IDX  = 11 //テキストボックスのidのインデックス部分
		var index = $(this).attr("id").substring(J_CON_TEXT_IDX);	//インデックスを切り出し

		$("#idChgFlg"+index).val(1);	//変更フラグを1:Trueにする
	})

	//------------------------------------------------
    // カンマ編集
	//------------------------------------------------
		
        $(".CanmaFormat").live("change",function () {
			if($(this).val() != "" || ($(this).hasClass("SouUriage") == false)){
			    afCanmaFormat(this);
			    
            }
        }); 

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
// -->

</script>
<%
End Sub
%>
