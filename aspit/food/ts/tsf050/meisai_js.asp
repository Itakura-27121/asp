<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 18.3.15 【保守対応】科目セレクトボックスの読込失敗時、確定できないよう制御を追加（help-2212） by 末永
'*              : Rev 18.4.12 【保守対応】ソフメリ利用かつ新規登録伝票時に端数処理区分を取っていない不具合を修正（help-2397） by 末永
'*              : Rev 18.6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.9.11 【保守対応】部門セレクトボックスの読込失敗時、確定できないよう制御を追加（help-3091） by tamura
'************************************************************************

	'共通JavaScript文をロード
	Call cfTextFormatNumber
	Call cfTextChgNumToStr
	Call cfFmtPoint
	Call csRoundNumber
	
   '▼*伝票登録************************************************************
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
		'------本部ログイン時------------------------
		If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
			'店舗検索レイヤーを利用
			Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
		End If
		
		'店舗セレクトボックスを利用（店舗ログイン時も、仕入先ｾﾚｸﾄﾎﾞｯｸｽ・部門ｾﾚｸﾄﾎﾞｯｸｽと連動しているため）
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'仕入先セレクトボックスを利用
		Call asIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
		'仕入先検索レイヤーを利用
		Call asIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)	
		'科目セレクトボックスを利用
		Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
		'部門セレクトボックスを利用
		Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	
   '▼*伝票訂正************************************************************
	ElseIf apintDefault_DisplayFlag = CON_MODE_TEISEI Then
		'科目セレクトボックスを利用
		Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	End If
	
	'------ザーログイン時------------------------
	If apintFcMode = G_CON_FC_MODE_SER Then
	    '企業セレクトボックスを利用
	    Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	'---------------------------------------------
	
	'PC端末以外のログイン時
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'大分類セレクトボックスを利用
		Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
		'中分類セレクトボックスを利用
		Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
		
		Call asCreateJavascriptHtml_Layer2()	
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
		
		//---------------------------------------------------
		// コマンドボタン
		//---------------------------------------------------
			case "imgCmdSabunTouroku":	// 『差分伝票登録』（コマンド）
					//画面遷移前検索部チェック
	   				if (!asCheckInput_ScreenTransition()){break;}
				
					$("input[name=hidPhase]").val(<% = CON_PHASE_SABUN %>);                    //画面フェーズ
					$("input[name=hidDenpyoNo]").val($("input[name=hidKigyoDenpyoNo]").val()); //伝票番号
					$("input[name=hidDataPhase]").val(<% = apintDefault_DataMode %>);          //現データフェーズを渡す
					$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val());    //コマンドボタン戻る/閉じる制御
					if($("#idSelect_Common_Mode").val() != <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf052/default.asp");}
					frmReload.submit();
					break;
					
			case "imgCmdShiireItiran":	// 『仕入伝票一覧』（コマンド）
					//画面遷移前検索部チェック
	   				if (!asCheckInput_ScreenTransition()){break;}
			
					if($("#idSelect_Common_Mode").val() == <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf040/default.asp");
					}else{
						$("#formsubmit").attr("action","../../ts/tsf042/default.asp");
					}
					formsubmit.submit();
					
			case "imgReturnItiran":		// 『一覧に戻る』  （更新後ボタン）			
					if($("#idSelect_Common_Mode").val() == <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf040/default.asp");
					}else{
						$("#formsubmit").attr("action","../../ts/tsf042/default.asp");
					}
					formsubmit.submit();
					break;
					
			case "imgCmdHenpinTouroku":	// 『返品伝票登録』（コマンド）
					//画面遷移前検索部チェック
   					if (!asCheckInput_ScreenTransition()){break;}
   				
					<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
					'▼伝票登録%>
						$("input[name=hidPhase]").val(<% = CON_PHASE_NEWHEN %>);               //画面フェーズ
						$("input[name=hidDenpyoKbn]").val("1")                                 //伝票区分
						asSubmitInfo();                                                        //Submit情報
					<%Else
					'▼伝票訂正、差分・返品伝票登録%>
						$("input[name=hidPhase]").val(<% = CON_PHASE_HENPIN %>);                    //画面フェーズ
						$("input[name=hidDenpyoNo]").val($("input[name=hidKigyoDenpyoNo]").val());	//伝票番号
						$("input[name=hidDataPhase]").val(<% = apintDefault_DataMode %>);			//現データフェーズを渡す
						$("input[name=hidKigyoCd]").val($("input[name=hidKigyoCd]").val())          //企業CD
						$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val());		//戻る/閉じる制御
					<%End If%>

					if($("#idSelect_Common_Mode").val() != <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf052/default.asp");}
					frmReload.submit();
					break;
			
			case "imgCmdShiireTouroku":	// 『仕入伝票登録』（コマンド）
					//画面遷移前検索部チェック
   					if (!asCheckInput_ScreenTransition()){break;}
		
					$("input[name=hidPhase]").val(<% =  CON_PHASE_NEW_MENU%>);                      //画面フェーズ
					$("input[name=hidDenpyoKbn]").val("0")                                          //伝票区分
					asSubmitInfo();                                                                 //Submit情報
					
					if($("#idSelect_Common_Mode").val() != <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf052/default.asp");}
					frmReload.submit();
					break;
					
			case "imgNewTouroku":		// 『続けて新規伝票登録を行う』（コマンド）
					if ($("input[name=hidDenpyoKbn]").val() == "1"){ 
						$("input[name=hidPhase]").val(<% =  CON_PHASE_NEWHEN%>);                          //画面フェーズ
					}else{
						$("input[name=hidPhase]").val(<% =  CON_PHASE_NEW_MENU%>);                        //画面フェーズ
					}
					$("input[name=hidDenpyoKbn]").val($("input[name=hidDenpyoKbn]").val())                //伝票区分
					asSubmitInfo();                                                                       //Submit情報

					if($("#idSelect_Common_Mode").val() != <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf052/default.asp");}
					frmReload.submit();
					break;
					
			case "imgCmdKakutei":	// 『確定』（コマンド）
					// 一番上にScrollTopさせる
					$(window).scrollTop(0);
					
					if($("#SumGoldIn").text() == ""){
						afAllKingakuKeisan();	//伝票全ての金額を再計算
					}
                    //更新のための使用日保持
                    //【使用日がNULL時に更新用の値が未設定となるケースがあるためここで取得】
					afGetUsingDay();

					// 入力検索条件をチェック
					if (asCheckInput() == false) {break;};
					
					//確認メッセージ
					if (!confirm("更新してよろしいですか？")){break;}
					if($("input[name=hidShiireDay]").val() != $("input[name=hidSeisanShiireDate]").val()){
						if (!confirm("精算仕入日と仕入日が異なります。よろしいですか？")){break;}}
					if($("input[name=hidSyouhizeiRate]").val() != $("input[name=hidGenSyouhizeiRate]").val()){
						if (!confirm("消費税率が" + $("input[name=hidSyouhizeiRate]").val() + "%に設定されていますがよろしいですか？")){break;}	}
					
					// 確定実行
					asDenpyoKakutei();
					break;
					
			case "imgNouhinmeisaiOut":	// 『返品明細書を出力する』
			        asPreview();
					break;
					
			case "imgSyuusei":	// 『修正を行う』
					$("input[name=hidPhase]").val(<% = CON_PHASE_TEISEI %>);                 //画面フェーズ
					$("input[name=hidDenpyoNo]").val($("#hidcurDenpyoNo").val());            //伝票番号
					$("input[name=hidKigyoCd]").val($("input[name=hidKigyoCd]").val())                     //企業CD
					$("input[name=hidYear]").val($("#idShiireYear").val());                  //仕入年/月/日
					$("input[name=hidMonth]").val($("#idShiireMonth").val());
					$("input[name=hidDay]").val($("#idShiireDay").val());
					<%If apintDefault_DataMode = CON_DATA_SHIIRE_SABUNHENPI Then
					   apintDefault_DataMode = CON_DATA_SHIIRE 
					End If%>
					$("input[name=hidDataPhase]").val(<% = apintDefault_DataMode %>);        //現データフェーズを渡す
					$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val());  //コマンドボタン戻る/閉じる制御
					if($("#idSelect_Common_Mode").val() != <%=G_CON_FC_MODE_NORMAL%>){
						$("#formsubmit").attr("action","../../ts/tsf052/default.asp");}
					 frmReload.submit();
					break;
		//---------------------------------------------------
		// ボタン
		//---------------------------------------------------
			case "imgDenpyoTorikeshi":   //『伝票取消』ボタン
					//確認メッセージ
					if (!confirm("仕入数量に0が設定されますが、よろしいですか？")){break;}
					
					//伝票取消処理
					asDenpyoTorikeshi();
					break;
				
			case "imgIsanKesikomi":   //『違算消込』ボタン（PC）
					//確認メッセージ
					if($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1") {
						if (!confirm("精算仕入日、仕入数量、仕入単価、店舗単価に\n出荷情報が設定されますが、よろしいですか？")){break;}
					}else{
						if (!confirm("精算仕入日、仕入数量、仕入単価に\n出荷情報が設定されますが、よろしいですか？")){break;}
					}
					
					//違算消込処理
					$("input[name=hidIsanHandanFlg]").val("1");
					asIsanKeshikomi();
					break;
					
			case "imgIsanKesikomi_tab":   //『違算消込』ボタン（ﾀﾌﾞﾚｯﾄ、スマートフォン）
			
					//確認メッセージ
					if($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1"){
						if (!confirm("精算仕入日、仕入数量、仕入単価、店舗単価に\n出荷情報が設定されますが、よろしいですか？")){break;}
					}else{
						if (!confirm("精算仕入日、仕入数量、仕入単価に\n出荷情報が設定されますが、よろしいですか？")){break;}
					}
					
					$("input[name=hidDispPhase]").val(<% = apintDefault_DispMode %>);            //画面フェーズ
					$("input[name=hidDenpyoNo]").val($("input[name=hidKigyoDenpyoNo]").val());   //伝票番号
					<%If apintDefault_DataMode = CON_DATA_SHIIRE_SABUNHENPI Then
					   apintDefault_DataMode = CON_DATA_SHIIRE 
					End If%>
					$("input[name=hidPhase]").val(<% = apintDefault_DataMode %>);                 //現データフェーズを渡す
					$("input[name=hidIsanHandanFlg]").val("1");
					frmReload.submit();
					break;
					
			case "imgIsanInfomation":   // 『違算情報表示』ボタン
					//違算情報表示/非表示判断処理
					asIsanInfomationDisplay(1);
					break;
			
			case "imgIsanInfomation_DispNon":   // 『違算情報非表示』ボタン
					//違算情報表示/非表示判断処理
					asIsanInfomationDisplay(0);
					break;
			
			case "imgSakujo":   //『削除』ボタン
					var xIdx //インデックス(押下された行)
					<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
					   '*PC端末-----------------------------------%>
						xIdx = $("img[name=imgSakujo]").index(this);   //インデックスをセット
					<%Else
					   '*PC端末以外-------------------------------%>
						xIdx = $("table[name=imgSakujo]").index(this); //インデックスをセット
					<%End if%>
					
					if($("input[name=hidKoushin]").eq(xIdx).val() != "9"){
						if (!confirm("明細行を削除します。よろしいですか？")){break;}
						//最終行に行追加処理
						asMeisaiSakujo(xIdx);
					}
					break;
			
			case "imgDenpyoSyokuzaiTuika":   //『追加食材選択』（ボタン）
					// 入力検索条件をチェック
					if (!asCheckInput_LayerOpen()) {break;}
					
					//検索レイヤー表示
					asOpenPopupKensakuLayer();
					break;
            case "imgCmdConfirm":  //『設定状況確認』（ボタン）
                    asPopupFunction("TMFK20");
                    break;
		}
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	}).css("cursor","pointer");
	
	
	//---------------------------------------------------
	// コマンドボタン表示制御
    //---------------------------------------------------
	<% If apintDefault_DispMode <> CON_PHASE_NEW_MENU And apintDefault_DispMode <> CON_PHASE_NEWHEN And apintDefault_DispMode <> CON_PHASE_NEW_LIST Then %>
    	$("img[name=imgCmdConfirm]").css("display", "block");
	<% End If %>

	<%'▼【差分伝票登録】【返品伝票登録】ボタンの表示制御ボタン判断
	If apSabunHenBtnFlg Then
	'*使用可----------------------------------
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //[PC端末]---------------------
			$("img[name=imgCmdSabunTouroku]").css("display", "block");
			$("img[name=imgCmdHenpinTouroku]").css("display", "block");
			$("#lblSabunTouroku_Setumei").css("display", "block");
			$("#lblHenpinTouroku_Setumei").css("display", "block");
			
		<%Else%>
	     //[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]------------
		 	$("table[name=imgCmdSabunTouroku]").addClass("tblSubmitBtn img_button");
			$("table[name=imgCmdHenpinTouroku]").addClass("tblSubmitBtn img_button");
	     <%End If%>
	<%Else
	'*使用不可----------------------------------
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //[PC端末]---------------------
			$("img[name=imgCmdSabunTouroku]").css("display", "none");
			$("img[name=imgCmdHenpinTouroku]").css("display", "none");
			$("#lblSabunTouroku_Setumei").css("display", "none");
			$("#lblHenpinTouroku_Setumei").css("display", "none");
		<%Else%>
	    //[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]------------
		 	$("table[name=imgCmdSabunTouroku]").addClass("tblBtnDisable");
		 	$("table[name=imgCmdHenpinTouroku]").addClass("tblBtnDisable");
	     <%End If%>
	<%End If%>
	
	<%If    (apintDefault_DispMode = CON_PHASE_NEW_MENU Or _ 
			 apintDefault_DispMode = CON_PHASE_NEW_LIST ) Then %>
		$("img[name=imgCmdHenpinTouroku]").css("display", "block");
		$("#lblHenpinTouroku_Setumei").css("display", "block");
	<%End If%>

	<%'▼【仕入伝票一覧】ボタンの表示制御ボタン
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		if ($("input[name=hidStartMode]").val() != "2"){
			$("img[name=imgCmdShiireItiran]").css("display", "block");
		}
	<%End If%>
	
	<%'▼【仕入伝票登録】ボタンの表示制御ボタン判断
	If apintDefault_DispMode = CON_PHASE_NEWHEN Then %>
		$("img[name=imgCmdShiireTouroku]").css("display", "block");
	<%End If%>
		
	<%'▼【確定】ボタンの表示制御ボタン判断
	If apintKakuteiShiyouFlg Then%>
		<%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then			
		'▼【ｽﾏｰﾄﾌｫﾝ端末】%>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
				$("#divReturnBtn1").css("display", "block");
			<%Else%>
				$("table[name=imgCmdKakutei]").css("display", "block");
			<%End If%>
		
		<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
		'▼【ﾀﾌﾞﾚｯﾄ端末】%>
			 <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
				$("#divReturnBtn1").css("display", "block");
			<%Else%>
				$("table[name=imgCmdKakutei]").css("display", "block");
			<%End If%>
		<%Else
		'▼【PC】%>
			$("img[name=imgCmdKakutei]").css("display", "block");
		<%End If%>
	<%Else%>
		afShowComment("<%=apstrComment%>");
		$("table[name=imgCmdKakutei]").css("display", "none");	//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
		$("#divReturnBtn1").css("display", "none");				//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
	<%End If%>

	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//===================================================
	// ボタン表示制御
	//===================================================
	
	$(".lblsetumei").css("display","none");  //ﾎﾞﾀﾝ説明
<%	'▼【違算消込】ボタン制御
	If apintIsanDataFlg And apAllHensyuFlg Then
	'*使用可----------------------------------
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	     //-[PC端末]
	     	$(".isan_display").css("display", "block");
	     	$(".lblsetumei").css("display","block");
	     
	     <%Else%>
	     //-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		 	$("table[name=imgIsanKesikomi_tab]").addClass("tblSubmitBtn img_button");
	     <%End If%>
	
	 <%Else
	'*使用不可----------------------------------
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //-[PC端末]-
	     	$(".isan_display").css("display", "none");
	     
	     <%Else%>
	     //-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		 	$("table[name=imgIsanKesikomi_tab]").addClass("tblBtnDisable");
	     <%End If%>
	<%End If%>

	<%'▼【伝票取消】ボタン制御
	If Not(apDenpyoTorikeshiFlg) Or Not(apShiireSuHensyuFlg) Or Not(apAllHensyuFlg) Then 
	'*使用不可----------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //-[PC端末]
		 	$("#imgDenpyoTorikeshi").css("display", "none");
		 	$("#lblDenpyoTorikeshi_Setumei").css("display", "none");
		 	$("#tdDenpyoTorikeshi").css("display", "none");
	 	<%Else%>
	 	//-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		 	$("table[name=imgDenpyoTorikeshi]").addClass("tblBtnDisable");
	 	<%End If%>
	<%Else
	'*使用可----------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	 	//-[PC端末]
		     $("#imgDenpyoTorikeshi").css("display", "block");
		     $("#lblDenpyoTorikeshi_Setumei").css("display", "block");
		     $(".lblsetumei").css("display","block");
		     $("#tdDenpyoTorikeshi").css("display", "block");
	     <%Else%>
	    //-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		     $("table[name=imgDenpyoTorikeshi]").addClass("tblSubmitBtn img_button");
		<%End If%>
	<%End If%>
	
	//===================================================
	// 初期処理
	//===================================================

	//仕入日・生産仕入日曜日取得
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Or apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		// 仕入日の曜日取得
		cfSetWeekdayName_ById("idShiireYear","idShiireMonth","idShiireDay","idShiirebiYoubi");
	<%End If%>
	cfSetWeekdayName_ById("idSeisanYear","idSeisanMonth","idSeisanDay","idSeisanShiirebiYoubi");
	cfSetWeekdayName_ById("idUsingYear","idUsingMonth","idUsingDay","idUsingYoubi");

	//消費税ラベル表示判断
	afChangeSyouhizeiLabel()
	
	<%If apKoteiComment <> "" Then%>
	afShowKoteiComment("<%=apKoteiComment%>");
	<%End If%>
	
	<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
		'If apCheckTbl(CON_HEDDER_HATYU_USESTARTDAY,0) <= apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0) Then%>
			afAllKingakuKeisan(); 		//伝票すべての金額を再計算
			afAllIsanKingakuKeisan();	//違算伝票の金額を再計算
	<%	'End If
	End If%>

	//===================================================
	// ヘッダー部変更処理
	//===================================================
	
	//▼【店舗】変更
	$("#idTenpoSelector").change(function() {
		//隠し項目に値をセット
		$("input[name=hidTenpoCD]").val(0);
		$("input[name=hidTenpoIdx]").val($("#idTenpoSelector option:selected").val())
		afTenpoChange();
		
		//=明細削除キャンセル---------------------------------------------------
		if($("#hidTenpoChangeFlg").val() != "0" ){
			//▼仕入先
			ag_idShiiresakiSelector_SetValue = $("input[name=hidShiiresakiCD]").val()
			ag_idShiiresakiSelector_InitFlag = true;
			afLoadSelect_idShiiresakiSelector();

			//▼部門
			ag_idBumonSelector_SetValue = $("input[name=hidBumonCD]").val()
			ag_idBumonSelector_InitFlag = true;
			cfLoadSelect_idBumonSelector();
		}
		//---------------------------------------------------------------------
	})
	
	<%'新規登録時以外は最初に店舗変更時処理を走らせる
	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then%>
		afTenpoChange();
	<%End If%>

	//▼【仕入先】変更
	$("#idShiiresakiSelector").change(function() {
	
		//=明細削除判断---------------------------------------------------------
		
		if($("input[name=hidKoushin]").eq(0).val() != "9" && $("#hidTenpoChangeFlg").val() 	== "0"){
			if (!confirm("明細行を削除します。よろしいですか？")){
				if($("input[name=hidKeepTenpoIdx]").val() != $("#idTenpoSelector option:selected").val()){
					//▼店舗セレクト変更時
					ag_idTenpoSelector_SetValue = $("input[name=hidKeepTenpoIdx]").val()
					ag_idTenpoSelector_InitFlag = true;
					cfLoadSelect_idTenpoSelector();
				}else{
					//▼仕入先セレクト変更時
					ag_idShiiresakiSelector_SetValue = $("input[name=hidShiiresakiCD]").val()
					ag_idShiiresakiSelector_InitFlag = true;
					afLoadSelect_idShiiresakiSelector();
				}
				$("#hidTenpoChangeFlg").val("1");
				return;
			}
			
			//削除処理
			for(var i = 0 ; i < 6 ; i++){
			if($("input[name=hidKoushin]").eq(0).val() == "9"){break;}
				//最終行に行追加処理
				asMeisaiSakujo(0);
			}
			cfLoadSelect_idBumonSelector();
			
		}else if($("#hidTenpoChangeFlg").val() != "0"){
			$("#hidTenpoChangeFlg").val("0");
		}
		//----------------------------------------------------------------------
		
		//隠し項目に値をセット
		$("input[name=hidShiiresakiCD]").val($("#idShiiresakiSelector option:selected").val());
		$("input[name=hidKeepTenpoIdx]").val($("#idTenpoSelector option:selected").val());			//保持店舗Index
		
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		    if ($("#idShiiresakiSelector").val()==0){		  //「選択なし」選択時
		        if( $("#hidSoftoMeritUseFlg").val() == "<% cwStr(P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST) %>" ){
		            //備考・備考(仕入先)項目表示
		            $(".desiplay_biko").css("display", "block");
		            $(".desiplay_biko_shiire").css("display", "block");
		            $("#txtBikou").val("");
		            $("#selBikou").val("").trigger("selected");
		        } else {
		            //備考・備考(仕入先)項目非表示
		            $(".desiplay_biko").css("display", "none");
		            $(".desiplay_biko_shiire").css("display", "none");
		            $("#txtBikou").val("");
		            $("#selBikou").val("").trigger("selected");
		        }		
		    }else{											  //「選択なし」以外
	            //備考、備考(仕入先)項目表示/非表示判断・企業仕入先マスタ情報取得
			    afMeisaiChange_BikouJudg()
	        }
        <% Else %>
		    if ($("#idShiiresakiSelector").val()==0){		  //「選択なし」選択時
	            //備考・備考(仕入先)項目非表示
		        $(".desiplay_biko").css("display", "none");
	            $(".desiplay_biko_shiire").css("display", "none");
	            $("#txtBikou").val("");
	            $("#selBikou").val("").trigger("selected");
			
	        }else{											  //「選択なし」以外
	            //備考、備考(仕入先)項目表示/非表示判断・企業仕入先マスタ情報取得
	            afMeisaiChange_BikouJudg()
	        }
	        <%End If%>
            
		//確定ボタン・コメント表示制御
		afKakutei_Comment();
		
	})
	afMeisaiChange_BikouJudg()
	
	//▼【消費税率】変更
	$("input[name=rdoSyouhiRate]").change(function() {
		        
	    	var xSyouhizeiRate = $("input[name=rdoSyouhiRate]:checked").val()
	    
	    $("input[name=hidSyouhizeiRate]").val(xSyouhizeiRate);		//消費税率隠し項目にセット
	 	$(".HedderSumGoldZei1").text("(" + xSyouhizeiRate + "%)");	//外税消費税(○%)表示

		 //伝票合計金額計算
		afDenpyoKingaku_Saikeisan();
		
		//店舗合計金額計算
		afTenpoDenpyoKingaku_Saikeisan();
	
	})
	
	//▼【備考】変更
	$("#selBikou").change(function() {
		if( $("#txtBikou").val() != ""){
			if (!confirm("備考欄が上書きされますが、よろしいですか？")){
			$("#selBikou").val($("#idBikouLastTime").val()).trigger("selected");
			return false;}
		}
		
		$("#txtBikou").val($("#selBikou option:selected").val());
		$("#idBikouLastTime").val($("#selBikou option:selected").val());
	})
	
	//▼【部門】変更
	$("#idBumonSelector").change(function() {
		if($("input[name=hidKeepTenpoIdx]").val() == $("#idTenpoSelector option:selected").val()){
			$("input[name=hidBumonCD]").val($("#idBumonSelector option:selected").val())
		}
	})
	
	//▼【科目】変更
	$("#idKamokuSelector").change(function() {
		$("input[name=hidKamokuCD]").val($("#idKamokuSelector").val()) 	
	})
	
	//===================================================
	// 明細部変更処理
	//===================================================
	
	//▼【仕入数量】変更時
	$("input[name=txtShiireQuantity]").live("change",function(){		//blur:フォーカスが外れたとき
	
		var xIdx //インデックス(押下された行)
       xIdx = $("input[name=txtShiireQuantity]").index(this); //インデックスをセット
		
		//format
		if(afShiireQuantityBlur(xIdx)){
			if(afShiireTankaBlur(xIdx)){
				var ShiireQuantity	= $("input[name=hidShiire]").eq(xIdx).val();       //仕入数量
				var ShiireTanka 	= $("input[name=hidTanka]").eq(xIdx).val();        //仕入単価
				//【金額】計算
				afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,xIdx);
				
				if(afTenpoTankaBlur(xIdx)){
					var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(xIdx).val();   //店舗単価
					//【店舗金額】計算
					afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,xIdx);
		}}}
	})
	
	//▼【仕入単価】変更時
	$("input[name=txtShiireTanka]").live("blur",function(){
	
		var xIdx //インデックス(押下された行)
        xIdx = $("input[name=txtShiireTanka]").index(this); //インデックスをセット
		
		if(afShiireTankaBlur(xIdx)){
			afTenpoTankaHandan(xIdx);	//店舗単価判断
		
			if(afTenpoTankaBlur(xIdx)){
				var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(xIdx).val()		//店舗単価
			}else{
			
			}
			if(afShiireQuantityBlur(xIdx)){
				var ShiireQuantity	= $("input[name=hidShiire]").eq(xIdx).val()			//仕入数量
				var ShiireTanka 	= $("input[name=hidTanka]").eq(xIdx).val()			//仕入単価
				
				//【金額】計算
				afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,xIdx);
				if( $("input[name=hidTenpoTanka]").eq(xIdx).val()!=""){
				//【店舗金額】計算
				afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,xIdx);
				}
		}}

	})
	
	//▼【店舗単価】変更時
	$("input[name=txtTenpoTanka]").live("change",function(){
		var xIdx //インデックス(押下された行)
       xIdx = $("input[name=txtTenpoTanka]").index(this); //インデックスをセット
		
		//店舗単価format
		if($("input[name=hidTenpoFlg]").val() == "1"){
			if(afShiireTankaBlur(xIdx)){
				if(afTenpoTankaBlur(xIdx)){
					if(afShiireQuantityBlur(xIdx)){
						var ShiireQuantity	= $("input[name=hidShiire]").eq(xIdx).val()			//仕入数量
						var ShiireTanka 	= $("input[name=hidTanka]").eq(xIdx).val()			//仕入単価
						var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(xIdx).val()		//店舗単価
						
						//【店舗金額】計算
						afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,xIdx);
			}}}
		}else{
				if(afTenpoTankaBlur(xIdx)){
					if(afShiireQuantityBlur(xIdx)){
						var ShiireQuantity	= $("input[name=hidShiire]").eq(xIdx).val()			//仕入数量
						var ShiireTanka 	= $("input[name=hidTanka]").eq(xIdx).val()			//仕入単価
						var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(xIdx).val()		//店舗単価
						
						//【金額】計算
						afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,xIdx);
						//【店舗金額】計算
						afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,xIdx);
			}}
		}
	})
	
	//▼【単価表示しない/単価表示する】変更時
	$("input[name=rdoTankaSyusei]").change(function() {
	
		//【単価】ラベル/テキストボックス判断
		afTankaSyuuseiJudge()

	})
	
    //▼【実施日】カレンダー押下時
    $("img[name=imgJisshiDateCalender]").click(function(){
        var xIdx //インデックス(押下された行)
        xIdx = $("img[name=imgJisshiDateCalender]").index(this); //インデックスをセット
		
        csSetCalender($("input[name=hidJisshiDateY]").eq(xIdx).attr("id")
                     ,$("input[name=hidJisshiDateM]").eq(xIdx).attr("id")
                     ,$("input[name=hidJisshiDateD]").eq(xIdx).attr("id")
                     ,'実施日'
                     ,''
                     ,function(){afJisshiDateLabelSet(xIdx);}
                     ,'<%= CLng(left(apstrStartUpDateTime,4)) - 1 %>'
                     ,'<%= CLng(left(apstrStartUpDateTime,4))%>',350 + (xIdx*10),500);

    })

	<%'▽▽▽▽▽ ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ処理 ▽▽▽▽
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		
		//▼ 明細の「▼」ボタン押下時の処理
		$("button[name=switchDisp]").live("click", function(){
			var xIdx //インデックス(押下された行)
			xIdx = $("button[name=switchDisp]").index(this); //インデックスをセット

				if ($("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display") == "none")
				{
					$("[name=disabledSwitchFont]").eq(xIdx).css("-webkit-transform", "rotate(0deg)");
					$("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display", "block"); 
				}
				else
				{
					$("[name=disabledSwitchFont]").eq(xIdx).css("-webkit-transform", "rotate(-90deg)");
					$("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display", "none"); 
				}
		}).css("cursor","pointer");
		
		//▼【伝票区分】変更
		$("#selDenKubun").change(function() {
			if($("#selDenKubun option:selected").val() == "1"){ //返品伝票
				$("input[name=hidDenpyoKbn]").val("1");
			
			}else{	//仕入伝票
				$("input[name=hidDenpyoKbn]").val("0");
			}
		}).css("cursor","pointer");
		
		//▼ 明細の食材名押下時の処理
		$("font[name=switchDisp]").live("click", function(){
			var xIdx //インデックス(押下された行)
			xIdx = $("font[name=switchDisp]").index(this); //インデックスをセット

				if ($("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display") == "none")
				{
					$("[name=disabledSwitchFont]").eq(xIdx).css("-webkit-transform", "rotate(0deg)");
					$("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display", "block"); 
				}
				else
				{
					$("[name=disabledSwitchFont]").eq(xIdx).css("-webkit-transform", "rotate(-90deg)");
					$("div[name=divFoodMeisai_Detail]").eq(xIdx).css("display", "none"); 
				}
		}).css("cursor","pointer");
	
	    //▼店舗検索ボタン押下時処理
	    $(".TenpoSearchAreaOpener").click(function(){
			asSetLayerScroll("idTenpoSearchArea");
	    })
	    
	    //初期画面判断
	    <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
	    	$(".tablet_command").css("width", "500px");
	    <%Else%>
	    	$(".tablet_command").css("width", "98%");
	    	$("#divReturnBtn1").css("display", "none");				//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
	    	afGetShiirebiYoubi2();
	    	afGetSeisanShiirebiYoubi2();
	    	afGetUsingDayYoubi2();
	    <%End If%>
	    
    <%End If%>
    
    <%'△△△△△ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ処理 △△△△△%>

	
})
<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : afRounding
'*	機能概要    : 数値の丸め処理(マイナス考慮)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by安田
'************************************************************************
%>
function afRounding(xcurNumber,xintPtn,xintKeta){
	var xFugo   //符号
	var xResult
	
	if (xcurNumber>=0){
		xFugo=1;
	}else{
		xFugo=-1;
		xcurNumber=xcurNumber*(-1);
	}
	//丸め処理
	xResult = csRoundNumber(xcurNumber,xintPtn,xintKeta);
	if (xFugo!=1){xResult=xResult*(-1);}
	
	return(xResult)
}

<%
'************************************************************************
'*	JS関数名    : afJisshiDateLabelSet
'*	機能概要    : 実施日カレンダー決定後のラベル反映処理
'*	引数        : vIdx : カレンダ押下時のインデックス
'*	備考        : 
'*  更新履歴    : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function afJisshiDateLabelSet(vIdx) {
    $("span[name=lblJisshiDate]").eq(vIdx).html($("input[name=hidJisshiDateM]").eq(vIdx).val() + "/" + $("input[name=hidJisshiDateD]").eq(vIdx).val());
}

<%
'************************************************************************
'*	JS関数名    : asSubmitInfo
'*	機能概要    : 更新後新規登録、仕入伝票登録、返品伝票登録Submit情報
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asSubmitInfo() {
	$("input[name=hidKoushinSyokiFlg]").val("1");                                          //新規伝票追加判断(1;更新処理後)
	$("input[name=hidKigyoCd]").val($("input[name=hidKigyoCd]").val())                     //企業CD
	$("input[name=hidTenpoCd]").val($("input[name=hidTenpoCD]").val())                     //店舗CD
	$("input[name=hidYear]").val($("input[name=hidShiireDay]").val().slice(0,4))           //仕入日(年)
	$("input[name=hidMonth]").val($("input[name=hidShiireDay]").val().slice(5,7))          //仕入日(月)
	$("input[name=hidDay]").val($("input[name=hidShiireDay]").val().slice(8,10))           //仕入日(日)
	$("input[name=hidSYear]").val($("input[name=hidSeisanShiireDate]").val().slice(0,4))   //精算仕入日(年)
	$("input[name=hidSMonth]").val($("input[name=hidSeisanShiireDate]").val().slice(5,7))  //精算仕入日(月)
	$("input[name=hidSDay]").val($("input[name=hidSeisanShiireDate]").val().slice(8,10))   //精算仕入日(日)
	$("input[name=hidShiharaiKbn]").val($("input[name=hidShiharaiKbn]").val())             //支払区分
	$("input[name=selShiiresaki]").val($("input[name=hidShiiresakiCD]").val())             //仕入先CD
	$("input[name=hidBumonCd]").val($("input[name=hidBumonCD]").val())                     //部門CD
	$("input[name=hidKamokuCd]").val($("input[name=hidKamokuCD]").val())                   //科目CD
	$("input[name=hidTenpoIdx]").val($("input[name=hidTenpoIdx]").val())                   //店舗SelectIndex
	$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val());			 	   //コマンドボタン戻る/閉じる制御
}

<%
'************************************************************************
'*	JS関数名    : asDenpyoTorikeshi
'*	機能概要    : 伝票取消処理
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asDenpyoTorikeshi() {
	//仕入数量のテキストボックスの数分、以下の処理を行う
	for (jIdx=0;jIdx <6;jIdx++){
		if($("input[name=hidKoushin]").eq(jIdx).val() == "9"){break;}
		//仕入数量に0セット
		$("input[name=txtShiireQuantity]").eq(jIdx).val("0")
		
		//仕入数量変換
		afShiireQuantityBlur(jIdx);
		
		var ShiireQuantity	= $("input[name=hidShiire]").eq(jIdx).val()
		var ShiireTanka 	= $("input[name=hidTanka]").eq(jIdx).val()
		var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(jIdx).val()
		
		//【金額】計算
		afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,jIdx)
		
		//【店舗金額】計算
		afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,jIdx)
	}
}

<%
'************************************************************************
'*	JS関数名    : asIsanKeshikomi
'*	機能概要    : 違算消込処理（PC）
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asIsanKeshikomi() {
	//【精算仕入日】に売上日を表示
	$("#idSeisanYear").val($("input[name=hidUriageDay]").val().slice(0,4)).trigger("selected");
	$("#idSeisanMonth").val($("input[name=hidUriageDay]").val().slice(5,7)).trigger("selected");
	$("#idSeisanDay").val($("input[name=hidUriageDay]").val().slice(8,10)).trigger("selected");
	
	//【精算仕入日】隠し項目に売上日セット
	$("input[name=hidSeisanShiireDate]").val($("input[name=hidUriageDay]").val());
	
	//【仕入日】に納品日を表示
	$("#idShiireYear").val($("input[name=hidNouhinDay]").val().slice(0,4));
	$("#idShiireMonth").val($("input[name=hidNouhinDay]").val().slice(5,7));
	$("#idShiireDay").val($("input[name=hidNouhinDay]").val().slice(8,10));
	$("#idShiireYear").text(Number($("input[name=hidNouhinDay]").val().slice(0,4)));
	$("#idShiireMonth").text(Number($("input[name=hidNouhinDay]").val().slice(5,7)));
	$("#idShiireDay").text(Number($("input[name=hidNouhinDay]").val().slice(8,10)));
	
	//【仕入日】隠し項目に納品日セット
	$("input[name=hidShiireDay]").val($("input[name=hidNouhinDay]").val());

	//【消費税率】出荷情報消費税率に変更		※ｻﾌﾞが存在しない場合は、精算仕入日から消費税率を判断
	if ($("input[name=hidSyouhizeiRate_Syukka]").val() == 0 || $("input[name=hidSyouhizeiRate_Syukka]").val() == "" ){
		afGetSyouhizeiRate();
	}else{
		
		$("input[name=hidSyouhizeiRate]").val($("input[name=hidSyouhizeiRate_Syukka]").val());
		if($("input[name=hidSyouhizeiRate]").val() == $("#rdoSyouhiRate_0").val()){
			$("#rdoSyouhiRate_0").attr("checked","checked");
		}else{
			$("#rdoSyouhiRate_1").attr("checked","checked");
		}
		
		//現消費税率をセット
		 if($("#hidNewSyouhizei_Start").val() <=  $("input[name=hidSeisanShiireDate]").val()){
	 		$("input[name=hidGenSyouhizeiRate]").val($("#hidNewSyouhizei").val());
		}else{
			$("input[name=hidGenSyouhizeiRate]").val($("#hidOldSyouhizei").val());
		}
	}
	afChangeSyouhizeiLabel();
	
	 //明細部の企業情報(青色)の数量、単価、店舗単価を出荷情報(赤色)の値で上書き
	 //赤色(出荷情報)行分Loop
	for(var i = 0 ; i <  $(".shiiresaki_infomation").length ; i++){
		//【仕入数量】
		//隠し項目にセット
		$("input[name=hidShiire]").eq(i).val($("input[name=hidIsanUriageSu]").eq(i).val());
		
		//テキストボックス、ラベルに表示
		<%If Not(apShiireSuHensyuFlg) Then%>
			$("font[name=fontShiireQuantity]").eq(i).text($("font[name=fontShiireQuantity_Isan]").eq(i).text());
		<%Else%>
			$("input[name=txtShiireQuantity]").eq(i).val($("font[name=fontShiireQuantity_Isan]").eq(i).text());
		<%End If%>
		
		//【仕入単価】
		//隠し項目にセット
		$("input[name=hidTanka]").eq(i).val($("input[name=hidTanka_M]").eq(i).val());
		
		//テキストボックス、ラベルに表示
		$("font[name=fontShiireTanka]").eq(i).text($("font[name=fontShiireTanka_Isan]").eq(i).text());
		$("input[name=txtShiireTanka]").eq(i).val($("font[name=fontShiireTanka_Isan]").eq(i).text());
		
		//【金額】
		//隠し項目にセット
		//$("input[name=hidKingaku]").eq(i).val($("input[name=hidIsanUriageMoney]").eq(i).val());
		//ラベルに表示
		//$("font[name=fontKingaku]").eq(i).text($("font[name=fontKingaku_Isan]").eq(i).text());
		
		//【店舗単価】
		//隠し項目にセット
		$("input[name=hidTenpoTanka]").eq(i).val($("input[name=hidTenpoTanka_M]").eq(i).val());
		
		//テキストボックス、ラベルに表示
		$("font[name=fontTenpoTanka]").eq(i).text($("font[name=fontTenpoTanka_Isan]").eq(i).text());
		$("input[name=txtTenpoTanka]").eq(i).val($("font[name=fontTenpoTanka_Isan]").eq(i).text());
		
		//【店舗金額】
		//隠し項目にセット
		$("input[name=hidTenpoKingaku]").eq(i).val($("input[name=hidIsanUriageTenKingaku]").eq(i).val());
		
		//ラベルに表示
		//$("font[name=fontTenpoKingaku]").eq(i).text($("font[name=fontTenpoKingaku_Isan]").eq(i).text());
		
	}
	
	afAllKingakuKeisan();		//伝票全ての金額を再計算
	
	//確定ボタン・コメント表示制御
	afKakutei_Comment()
}

<%
'************************************************************************
'*	JS関数名    : asIsanInfomationDisplay
'*	機能概要    : 違算情報表示/非表示判断処理
'*	引数        : vIsanFlag(0:違算表示しない、1:違算表示する)
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asIsanInfomationDisplay(vIsanFlag) {
	switch (vIsanFlag) {
		case 0 ://違算情報非表示ボタン押下
			
			$("#idKingakuLine2").css("display","none");			//【伝票合計金額】出荷先情報：非表示
			$("#idKingakuLine4").css("display","none");			//【店舗伝票合計金額】出荷先仕入先情報：非表示
			$(".shiiresaki_infomation").css("display","none");	// 明細部の出荷先情報：非表示
	
			$("#imgIsanInfomation").css("display","block");			//「違算情報表示」
			$("#imgIsanInfomation_DispNon").css("display","none");	//「違算情報非表示」
			
			break;
		
		case 1 ://違算情報表示ボタン押下
			if($("input[name=hidTenpoFlg]").val() == "1"){
				$("#idKingakuLine2").css("display","block");			//【伝票合計金額】：出荷先情報を表示
				$(".shiiresaki_infomation").css("display","block");		// 明細部の出荷先情報：表示
			}
			
			if(($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1") || $("input[name=hidTenpoFlg]").val() != "1"){
				//【店舗伝票合計金額】出荷先仕入先情報：表示
				$("#idKingakuLine4").css("display","block");
			}else{
				$(".syukka_tenpo_tanka").css("display", "none");
			}
			
			$("#imgIsanInfomation").css("display","none");			//「違算情報表示」
			$("#imgIsanInfomation_DispNon").css("display","block");	//「違算情報非表示」
			
			break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupKensakuLayer
'*	機能概要    : 追加食材検索(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asOpenPopupKensakuLayer() {
	// 明細Divをクリア
	$("#idKensakuLayerMeisai").html("");
	$("#idKensakuLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, intKoushinFlg     : "<%=agintUpdPhase%>"
		, lngSentakuKigyoCD	: "<% = aplngKigyoCd %>"
	}
	asDebugShowMap(xDataMap, "asOpenPopupKensakuLayer")
	csAspitLoad({
	    selector   : "#idKensakuLayerMeisai"
        ,name       : "asOpenPopupKensakuLayer"
        ,url        : "../tsf050/kensaku_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // レイヤーを表示
            afShowLayer("idKensakuLayer");
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });
    
}


<%
'************************************************************************
'*	JS関数名    : asDenpyoKakutei
'*	機能概要    : 伝票確定処理実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.9.25   No.17_040 サーバに受け渡すデータに intDefault_DispMode 追加  by 松尾
'*              : Rev.18.6.13   No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応  by 石川
'************************************************************************
%>
function asDenpyoKakutei() {
    // 明細Divをクリア
    //	$("#divDummyMeisai").html("");
    $("#divDummyMeisai").hide();
	
    var xMeisaiSyokuzaiList 		= new Array();		//企業食材CD
    var xMeisaiGyousyaSyokuzaiList 	= new Array();		//業者食材CD
    var xMeisaiHatyuNumList 		= new Array();		//発注数量
    var xMeisaiSyukkaNumList 		= new Array();		//出荷数量
    var xMeisaiTankaList 			= new Array();		//単価
    var xMeisaiTenpoTankaList	 	= new Array();		//店舗単価
    var xMeisaiTuikaFlgList	 		= new Array();		//追加ﾌﾗｸﾞ
    var xMeisaiGyoNumList 			= new Array();		//行番号
    var xMeisaiShiiireNumList 		= new Array();		//仕入数量
    var xMeisaiMoneyList 			= new Array();		//金額
    var xMeisaiTenpoMoneyList 		= new Array();		//店舗金額
    var xMeisaiTekiyouCDList 		= new Array();		//摘要CD
    var xMeisaiTekiyouMongonList 	= new Array();		//摘要文言
    var xMeisaiJisshiDate 	        = new Array();		//実施日
    var xMeisaiTeikyoTimeCode 	    = new Array();		//提供時間CD
    var xMeisaiShokusyuName 	    = new Array();		//食種名
    var xMeisaiRyoriName 	        = new Array();		//料理名
    var xMeisaiSyokuzaiNameList 	= new Array();		//企業食材名称(エラーメッセージ用)
    var xMeisaiSyokuchiList			= new Array();		//諸口区分
    var xMeisaiSoubahinList			= new Array();		//相場品区分
    var xMeisaiSyokuIDList			= new Array();		//食材ID
    var xMeisaiKowakeRecNumList 	= new Array();		//小分け行番号
    
    // ajaxWait画像を表示
    afAjaxWaitShow()
	
    //明細データを文字列としてセット
    for(var i = 0 ; i < 6 ; i++){
        if($("input[name=hidKoushin]").eq(i).val() != "9"){
			
            xMeisaiSyokuzaiList.push($("input[name=hidKigyoSyokuzaiCd]").eq(i).val()); 		//企業食材CD
            xMeisaiHatyuNumList.push($("input[name=hidHattyuSu]").eq(i).val()); 			//発注数量
            xMeisaiSyukkaNumList.push($("input[name=hidSyukkaSu]").eq(i).val()); 			//出荷数量
            xMeisaiShiiireNumList.push($("input[name=hidShiire]").eq(i).val()); 			//仕入数量
            if($("input[name=hidKoushin]").eq(i).val()=="3"){
                var xKoushin = "2"
            }else{
                var xKoushin = $("input[name=hidKoushin]").eq(i).val()
            }
            xMeisaiTuikaFlgList.push(xKoushin); 				//追加ﾌﾗｸﾞ
            if($("input[name=hidTenpoFlg]").val() != "1" && $("input[name=hidFCKbn]").val() != "1"){
                xMeisaiTankaList.push($("input[name=hidTenpoTanka]").eq(i).val()); 			//単価←店舗単価
                xMeisaiMoneyList.push($("input[name=hidTenpoKingaku]").eq(i).val());		//金額←店舗金額
            }else{
                xMeisaiTankaList.push($("input[name=hidTanka]").eq(i).val()); 				//単価
                xMeisaiMoneyList.push($("input[name=hidKingaku]").eq(i).val());				//金額
            }
			
            if(($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1") || $("input[name=hidTenpoFlg]").val() != "1"){
                xMeisaiTenpoTankaList.push($("input[name=hidTenpoTanka]").eq(i).val()); 	//店舗単価
                xMeisaiTenpoMoneyList.push($("input[name=hidTenpoKingaku]").eq(i).val()); 	//店舗金額
            }else{
                xMeisaiTenpoTankaList.push($("input[name=hidTanka]").eq(i).val()); 			//店舗単価←単価
                xMeisaiTenpoMoneyList.push($("input[name=hidKingaku]").eq(i).val()); 		//店舗金額←金額
            }
			
            xMeisaiSyokuzaiNameList.push($("input[name=hidSyokuzaiNm]").eq(i).val()); 		//企業食材名称(エラーメッセージ用)
        }else{
			
            xMeisaiSyokuzaiList.push(0); 		//企業食材CD
            xMeisaiHatyuNumList.push(0); 		//発注数量
            xMeisaiSyukkaNumList.push(0); 		//出荷数量
            xMeisaiTankaList.push(0); 			//単価
            xMeisaiTenpoTankaList.push(0); 		//店舗単価
            xMeisaiTuikaFlgList.push(9); 		//追加ﾌﾗｸﾞ
            xMeisaiShiiireNumList.push(0); 		//仕入数量
            xMeisaiMoneyList.push(0); 			//金額
            xMeisaiTenpoMoneyList.push(0);		//店舗金額
            xMeisaiSyokuzaiNameList.push(""); 	//企業食材名称(エラーメッセージ用)
        }
        
        <% 'ソフメリ項目についてはPCのみ対応 %>
		<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		    <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		        //ｿﾌﾒﾘの場合    
                <%If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then%> 
                    if($("input[name=hidJisshiDateY]").eq(i).val() != "" && $("input[name=hidJisshiDateM]").eq(i).val() != "" && $("input[name=hidJisshiDateD]").eq(i).val() != "" ){		            
                        xMeisaiJisshiDate.push($("input[name=hidJisshiDateY]").eq(i).val()
                                              + "/" + $("input[name=hidJisshiDateM]").eq(i).val()
                                              + "/" + $("input[name=hidJisshiDateD]").eq(i).val());    　//実施日
                    }else{
                        xMeisaiJisshiDate.push("");                                                     //実施日(未設定時)
                    }
                <%Else%>
                    //使用日利用の場合、実施日はヘッダの値とする
                    if($("#hidUsingDateFlg").val() != "0"){                           
                        xMeisaiJisshiDate.push($("input[name=hidUsingDay]").val());                 
                    }else{
                        xMeisaiJisshiDate.push("");                                                 
                    }		                                                                     
                <%End If%>
                xMeisaiTeikyoTimeCode.push($("select[name=selTeikyoTime]").eq(i).val());         	//提供時間CD
                xMeisaiShokusyuName.push($("input[name=txtShokusyu]").eq(i).val());         		//食種名
                xMeisaiRyoriName.push($("input[name=txtRyoriName]").eq(i).val());         			//料理名
            <%Else%>
                <%'訂正の場合は編集ができない項目のためhidden値から値を取得する%>
                //使用日利用の場合、実施日はヘッダの値とする
                if($("#hidUsingDateFlg").val() != "0"){                            
                    xMeisaiJisshiDate.push($("input[name=hidUsingDay]").val());                 
                }else{
                    xMeisaiJisshiDate.push($("input[name=hidJisshiDateYMD]").eq(i).val());             
                }
                xMeisaiTeikyoTimeCode.push($("input[name=hidTeikyoTime]").eq(i).val());         	//提供時間CD
                xMeisaiShokusyuName.push($("input[name=hidShokusyu]").eq(i).val());         		//食種名
                xMeisaiRyoriName.push($("input[name=hidRyoriName]").eq(i).val());         			//料理名
            <%End If%>
        <% Else %>
        <% 'タブレット・スマホに関するセット '%>
            //使用日利用の場合、実施日はヘッダの値とする
            if($("#hidUsingDateFlg").val() != "0"){                    
                xMeisaiJisshiDate.push($("input[name=hidUsingDay]").val());                 
            }else{
                xMeisaiJisshiDate.push("");                 //実施日
            }
            xMeisaiTeikyoTimeCode.push("");         	//提供時間CD
            xMeisaiShokusyuName.push("");         		//食種名
            xMeisaiRyoriName.push("");         			//料理名
        <% End If %>
		xMeisaiGyoNumList.push($("input[name=hidRowCnt]").eq(i).val());						//行番号
		xMeisaiGyousyaSyokuzaiList.push($("input[name=hidGyosyaSyokuzaiCd]").eq(i).val());  //業者食材CD
		xMeisaiTekiyouCDList.push($("input[name=hidTekiyoCd]").eq(i).val()); 				//摘要CD
		xMeisaiTekiyouMongonList.push($("input[name=hidTekiyoMongon]").eq(i).val()); 		//摘要文言
		xMeisaiSyokuchiList.push($("input[name=hidSyokuti]").eq(i).val()); 					//諸口区分
		xMeisaiSoubahinList.push($("input[name=hidSoubaKbn]").eq(i).val()); 				//相場品区分
		xMeisaiSyokuIDList.push($("input[name=hidSyokuzaiID]").eq(i).val()); 				//食材ID
		xMeisaiKowakeRecNumList.push($("input[name=hidKowakeRecNum]").eq(i).val());         //小分け行番号
	}
   
	//店舗伝票合計金額
	if(($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1") || $("input[name=hidTenpoFlg]").val() != "1"){

		var xSumGoldIn_Tenpo = $("input[name=hidSumGoldIn_Tenpo]").val();			//店舗伝票合計金額(税込)
		var xSumGoldZei_Tenpo = $("input[name=hidSumGoldZei1_Tenpo]").val()			//店舗外税消費税
		var xSumSotozei_Tenpo = $("input[name=hidTenpoSotozeiTaisyoKingaku]").val()	//店舗外税対象金額
		var xSumUtiZei_Tenpo  = $("input[name=hidTenpoUtizeiSyouhizei]").val()		//店舗内税消費税金額
		if ($("input[name=hidSumGoldIn_Tenpo]").val() == ""){
			var xDenSumMoney_Tenpo = $("input[name=hidDenTenSumKingaku]").val()
		}else{
			var xDenSumMoney_Tenpo = parseFloat(xSumGoldIn_Tenpo) - parseFloat(xSumGoldZei_Tenpo)
		}
	}else{
	
		var xSumGoldIn_Tenpo = $("input[name=hidSumGoldIn]").val()					//伝票合計金額(税込)
		var xSumGoldZei_Tenpo = $("input[name=hidSumGoldZei1]").val()				//外税消費税
		var xSumSotozei_Tenpo = $("input[name=hidSotozaiTaisyoKingaku]").val()		//外税対象金額
		var xSumUtiZei_Tenpo  = $("input[name=hidUtizeiSyouhizei]").val()			//内税消費税金額
		if ($("input[name=hidSumGoldIn]").val() == ""){
			var xDenSumMoney_Tenpo = $("input[name=hidDenSumKingaku]").val()
		}else{
			var xDenSumMoney_Tenpo = parseFloat(xSumGoldIn_Tenpo) - parseFloat(xSumGoldZei_Tenpo)
		}
	}
	
	//伝票合計金額
	if($("input[name=hidTenpoFlg]").val() != "1" && $("input[name=hidFCKbn]").val() != "1"){
		var xSumGoldIn 		= $("input[name=hidSumGoldIn_Tenpo]").val();			//店舗伝票合計金額(税込)
		var xSumGoldZei 	= $("input[name=hidSumGoldZei1_Tenpo]").val()			//店舗外税消費税
		var xSumSotozei 	= $("input[name=hidTenpoSotozeiTaisyoKingaku]").val()	//店舗外税対象金額
		var xSumUtiZei  	= $("input[name=hidTenpoUtizeiSyouhizei]").val()		//店舗内税消費税金額
		if ($("input[name=hidSumGoldIn_Tenpo]").val() == ""){
			var xDenSumMoney = $("input[name=hidDenTenSumKingaku]").val()
		}else{
			var xDenSumMoney = parseFloat(xSumGoldIn) - parseFloat(xSumGoldZei)
		}
	}else{
		var xSumGoldIn 		= $("input[name=hidSumGoldIn]").val()					//伝票合計金額(税込)
		var xSumGoldZei 	= $("input[name=hidSumGoldZei1]").val()					//外税消費税
		var xSumSotozei 	= $("input[name=hidSotozaiTaisyoKingaku]").val()		//外税対象金額
		var xSumUtiZei  	= $("input[name=hidUtizeiSyouhizei]").val()				//内税消費税金額
		if ($("input[name=hidSumGoldIn]").val() == ""){
			var xDenSumMoney = $("input[name=hidDenSumKingaku]").val()
		}else{
			var xDenSumMoney = parseFloat(xSumGoldIn) - parseFloat(xSumGoldZei)
		}
	}
		
	// Ajax実行
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      		 	: "<% = apstrLogName %>"
		, intTenpo        		 	: $("input[name=hidTenpoCD]").val()
		, intSelectTenpoIdx		 	: $("input[name=hidTenpoIdx]").val()
		, lngShiiresakiCD   		: $("input[name=hidShiiresakiCD]").val()
		, strSeisanShiireDay     	: $("input[name=hidSeisanShiireDate]").val()
        , intDefault_DispMode       : $("input[name=hidDispPhase]").val()
		, strMeisaiSyokuzaiList		: xMeisaiSyokuzaiList.join(",")	
		, strMeisaiSyokuzaiNameList	: afAjaxSearch_EscapeSJIS(xMeisaiSyokuzaiNameList.join(","))
		, lngDenpyoNum	  			: $("input[name=hidKigyoDenpyoNo]").val()
		, lngSumDenpyoMoneyIn		: xSumGoldIn
		, lngTenpoSumDenpyoMoneyIn	: xSumGoldIn_Tenpo	
		, lngDenSumMoney			: xDenSumMoney
		, lngTenDenSumMoney			: xDenSumMoney_Tenpo	
		, lngMotoDenpyoNum			: $("input[name=hidMotoDenpyoNo_H]").val()
		, intBumonCD				: $("input[name=hidBumonCD]").val()	
		, lngKamokuCD				: $("input[name=hidKamokuCD]").val()	
		, strShiireDay     			: $("input[name=hidShiireDay]").val()	
		, intDenpyoKubun			: $("input[name=hidDenpyoKbn]").val()	
		, intShiharaiKubun			: $("input[name=hidShiharaiKbn]").val()	
		, intEigyousyoCD			: $("input[name=hidEigyousyoCD]").val()	
		, intTuikaFlg				: $("#hidUpdate_DataMode").val()	
		, lngSotozeiSyouhizei		: xSumGoldZei
		, lngTenpoSotozeiSyouhizei	: xSumGoldZei_Tenpo	
		, intBikoKubun				: $("input[name=hidBikoKbn]").val()	
		, strKigyoBiko				: afAjaxSearch_EscapeSJIS($("input[name=hidKigyoBiko]").val())
		, arrGyosyaSyokuzaiCD		: xMeisaiGyousyaSyokuzaiList.join(",")
		, arrHatyuNum				: xMeisaiHatyuNumList.join(",")	
		, arrSyukkaNum				: xMeisaiSyukkaNumList.join(",")
		, arrTanka					: xMeisaiTankaList.join(",")
		, arrTenpoTanka				: xMeisaiTenpoTankaList.join(",")	
		, arrTuikaFlg				: xMeisaiTuikaFlgList.join(",")
		, arrGyoNum					: xMeisaiGyoNumList.join(",")	
		, arrShiireNum				: xMeisaiShiiireNumList.join(",")
		, arrKingaku				: xMeisaiMoneyList.join(",")
		, arrTenpoKingaku			: xMeisaiTenpoMoneyList.join(",")
        , intSoftoMerit_UseFlg      : $("#hidSoftoMeritUseFlg").val()
        , intUsingDateFlg           : $("#hidUsingDateFlg").val()
        , intKowakeNyuryokuRiyouFlg : $("#hidKowakeNyuryokuRiyouFlg").val()
		, intTekiyoCD				: xMeisaiTekiyouCDList.join(",")
		, arrJisshiDate				: xMeisaiJisshiDate.join(",")
		, arrTeikyoTimeCode			: xMeisaiTeikyoTimeCode.join(",")
		, arrShokusyuName			: afAjaxSearch_EscapeSJIS(xMeisaiShokusyuName.join(","))
		, arrRyoriName				: afAjaxSearch_EscapeSJIS(xMeisaiRyoriName.join(","))
		, strTekiyoMongon			: afAjaxSearch_EscapeSJIS(xMeisaiTekiyouMongonList.join(","))
		, strHacchuDay				: $("input[name=hidHacchuDay]").val()
		, lngShiiresakiDenpyoNum	: $("input[name=hidShiiresakiDenpyoNum]").val()	
		, intKenpinKubun			: $("input[name=hidKenpinKubun]").val()	
		, intTekiyouSettei			: $("input[name=hidTekiyouSettei]").val()
		, lngHaisouPatternCD		: $("input[name=hidHaisouPattern]").val()
		, intSyouhizeiritu			: $("input[name=hidSyouhizeiRate]").val()
		, intDataPhase				: $("#hidDataPhase").val()
		, strKitenDay	 		 	: $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 	: $("#idSelect_Common_Mode").val()
		, lngTenpoSumSotozei		: xSumSotozei_Tenpo	
		, lngSumSotozei				: xSumSotozei
		, intDefault_DispFlg	 	: <% = apintDefault_DisplayFlag%>
		, intGenSyouhizeiritu		: $("input[name=hidGenSyouhizeiRate]").val()
		, strKoushinDate			: $("input[name=hidKoushinDate]").val()	
		, lngSentakuKigyoCD			: "<% = aplngKigyoCd %>"
		, lngUtizeiSyouhizeiMoney   : xSumUtiZei
		, lngTenpoUtizeiSyouhizeiMoney : xSumUtiZei_Tenpo
		, strSyokuchiList			: xMeisaiSyokuchiList.join(",")
		, strSoubahinList			: xMeisaiSoubahinList.join(",")
		, strSyokuzaiIDList			: xMeisaiSyokuIDList.join(",")
		, intIsanKesiFlg			: $("input[name=hidIsanHandanFlg]").val()
        , intKowakeRecNumList	    : xMeisaiKowakeRecNumList.join(",")					  
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divDummyMeisai"
        ,name       : "asDenpyoKakutei"
        ,url        : "../tsf050/meisai_ajax_update.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
			
                    //画面非表示
                    afDeleteDisp()
			
                    break;
                case 'timeout':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
			
                    //画面非表示
                    afDeleteDisp()
			
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("企業仕入先マスタが登録されていません。")
			
                    //画面非表示
                    afDeleteDisp()
			
                    break;
                default:

                    if($("#hidErrPointFlg").val()==0){
                        //エラーメッセージ表示(伝票表示)
                        afShowComment($("#hidstrComment").val());
                    }else{
                        //メッセージ表示(伝票非表示)：エラーメッセージOr登録・更新メッセージ
                        afShowMessage($("#hidstrMessage").val());
								
                        //ボタン制御
                        if ($("#hidintErrCheck").val()=="0"){
                            //確定正常終了時
                            if ($("input[name=hidStartMode]").val() == "2"){
                                $("#imgSyuusei").css("display","block");				//修正を行う
                                $("#imgNewTouroku").css("display", "block");			//続けて新規登録を行う
                            }else{
                                $("#imgSyuusei").css("display","block");				//修正を行う
                                $("#imgNewTouroku").css("display", "block");			//続けて新規登録を行う
                                <%'仕入伝票一覧(新規登録)から遷移
                                If apintDefault_DispMode = CON_PHASE_NEW_LIST Then%>
                                    $("#imgReturnItiran").css("display","block");		//一覧に戻る
                                <%End If%>
                            }
                            <%If apintDefault_DisplayFlag <> CON_MODE_TEISEI And apintFcMode <> G_CON_FC_MODE_SER Then%>
                                <%If cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
                                    if( $("input[name=hidDenpyoKbn]").val() == 1 ){
                                        $("#imgNouhinmeisaiOut").val("返品明細を出力する");
                                    }
                                <%End If%>
                                $("#imgNouhinmeisaiOut").css("display","block");	//納品明細書を出力する
                            <%End If%>
					
                            <%If apintDefault_DispMode = CON_PHASE_MIKENPIN Then
                            '未検品一覧行削除処理%>
                            parent.opener.asSubmit();
                            <%End If%>
                        }
				
                        //画面非表示
                        afDeleteDisp()
                    }
                    break;
                }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}

<%
'************************************************************************
'*	JS関数名    : afDeleteDisp
'*	機能概要    : 画面非表示
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afDeleteDisp() {
	//コメント部、検索部、明細部を非表示
	$("#divHeader").hide();
	$("#divMeisai").hide();
	$("#idCommonCommentBlock").hide();
	$("#idCommonKoteiCommentBlock").hide();
	$("#divDenpyoInfoDisplay").hide();
	$("#divSetumei").hide();
	$("#idIsanInfo").hide();

	//コマンドボタン非活性非表示
	$("img[name=imgCmdKakutei]").css("display","none");			//『確定』
	$("img[name=imgCmdSabunTouroku]").css("display","none");	//『差分登録』
	$("img[name=imgCmdShiireItiran]").css("display","none");	//『仕入一覧』
	$("img[name=imgCmdShiireTouroku]").css("display","none");	//『仕入登録』
	$("img[name=imgCmdHenpinTouroku]").css("display","none");	//『返品登録』

	$("table[name=imgCmdKakutei]").css("display","none");       //『確定』
	$("table[name=imgCmdSabunTouroku]").css("display","none");	//『差分登録』
	$("table[name=imgIsanKesikomi_tab]").css("display","none");	//『違算消込』
	$("table[name=imgDenpyoTorikeshi]").css("display","none");	//『伝票取消』
	$("table[name=imgCmdHenpinTouroku]").css("display","none");	//『返品登録』

	//消費税率ラジオボタン(ラベル)非表示
	$(".syouhizei_display").css("display","none");
   	$(".syouhizei_display_none").css("display","none");
}


<%
'************************************************************************
'*	JS関数名    : afTenpoChange
'*	機能概要    : 店舗変更時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afTenpoChange() {
	if ($("#idTenpoSelector").val()==0){
		//【店舗伝票合計金額(税込)】、【店舗伝票合計金額(税抜)】、【店舗外税消費税項目非表示】
		$(".idTenpoKingakuLine1").css("display","none")

		//【備考】・【備考(仕入先)】項目非表示
		$(".desiplay_biko").css("display", "none");
		$(".desiplay_biko_shiire").css("display", "none");
		$("#txtBikou").val("");
		$("#selBikou").val("").trigger("selected");

		//【店舗単価】・【店舗金額】項目非表示
		$(".tenpo_tanka").css("display","none")
		$(".tenpo_kingaku").css("display","none")			
	}else{
		//FC区分判断
		afMeisaiChange_FCKubunJudg();
	}
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiChange_BikouJudg
'*	機能概要    : 備考表示判断(ajax)[仕入先変更時]
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function afMeisaiChange_BikouJudg() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	if ($("SELECT[name=selShiiresaki]").css("display") == "block"){
		var xShiiresakiCD = $("#idShiiresakiSelector option:selected").val()

	}else{
		var xShiiresakiCD = $("#idShiiresakiSelector").val()
	}

	// Ajax実行
	
	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
	    , lngShiiresakiCD 		: xShiiresakiCD
		, intModeFlag	  		: 1  		
		, lngSentakuKigyoCD		: "<% = aplngKigyoCd %>"
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divDummyMeisai"
        ,name       : "afMeisaiChange_BikouJudg"
        ,url        : "../tsf050/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout': // タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                default:	// 正常終了
                    $("input[name=hidSyouhizeiKubun]").val($("input[name=hidSyouhizeiKubun_Ajax]").val());	//消費税端数処理区分
                    $("input[name=hidSyouhizeiKeta]").val($("input[name=hidSyouhizeiKeta_Ajax]").val());	//消費税端数桁数
                    $("input[name=hidGoukeiKubun]").val($("input[name=hidGoukeiKubun_Ajax]").val());		//合計端数処理区分
                    $("input[name=hidGoukeiKeta]").val($("input[name=hidGoukeiKeta_Ajax]").val());			//合計端数桁
			
                    if($("#idBikoHyojiFlg_Ajax").val() == "1"
                        <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>|| $("#hidSoftoMeritUseFlg").val() == "<% cwStr(P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST) %>"<% End If %>){
                        //▼備考・備考(仕入先)表示
                        $(".desiplay_biko").css("display", "block");
                        $(".desiplay_biko_shiire").css("display", "block");
                        $("#tdInputTableKamokuHeader").css("-webkit-border-bottom-left-radius","0px")
                        $("#tdInputTableKamokuField").css("-webkit-border-bottom-right-radius","0px")
				
                        //備考区分セット
                        $("input[name=hidBikoKbn]").val($("#idBikoKbn_Ajax").val());
				
                        <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
                        '-[新規登録時]-----------------------------%>
                        //伝票合計金額計算
                        afDenpyoKingaku_Saikeisan();
						
                        //店舗合計金額計算
                        afTenpoDenpyoKingaku_Saikeisan();
                        <%End If%>
                        }else{
                        //▼備考・備考(仕入先)非表示
                        $(".desiplay_biko").css("display", "none");
                        $(".desiplay_biko_shiire").css("display", "none");
                        $("#txtBikou").val("");
                        $("#selBikou").val("").trigger("selected");
                        $("#tdInputTableKamokuHeader").css("-webkit-border-bottom-left-radius","8px")
                        $("#tdInputTableKamokuField").css("-webkit-border-bottom-right-radius","8px")
				
                        //備考区分セット
                        $("input[name=hidBikoKbn]").val("0");
				
                        <%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
                        '-[新規登録時]-----------------------------%>
                        //伝票合計金額計算
                        afDenpyoKingaku_Saikeisan();
						
                        //店舗合計金額計算
                        afTenpoDenpyoKingaku_Saikeisan();
                        <%End If%>
                        }

                        //使用日の表示制御
                        $("#hidUsingDateDefaultNum_Ajax").val(<% = apintUsingDateDefaultNum %> );   
                        $("#hidUsingDateFlg").val(<% = apintUsingDateFlg %> );   
                        $("#hidKowakeNyuryokuRiyouFlg").val(<% = apintKowakeNyuryokuRiyouFlg %> );   

                        <%If apintUsingDateFlg = "0" Then %>                           
                            $(".clsUsingDate").css("display", "none");     
                            $(".clsUsingDateBlank").css("display", "block");                                 
                        <%Else%>
                            $(".clsUsingDate").css("display", "block");    
                            $(".clsUsingDateBlank").css("display", "none");   
                            //使用日初期値の制御                            
                            //発注ｺﾝﾄﾛｰﾙの初期値が未設定の場合
                            if($("#hidUsingDateDefaultNum_Ajax").val().length == 0){break;}          
                            //訂正モードの場合の使用日制御
                            <%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then%>
                                //ｻﾌﾞMF有で実施日空白
                                if($("input[name=hidUsingDay]").val().length == 0){break;} 
                                //実施日が設定されている場合(ｻﾌﾞMF無は除く)
                                if($("input[name=hidUsingDay]").val().length != 0 && 
                                  $("input[name=hidUsingDay]").val() != "0000/00/00"
                                ){break;}                    	
                            <%End If%>

                            var strUsingDate = 
                                cfDateAdd("d", $("#hidUsingDateDefaultNum_Ajax").val(), 
                                                $("input[name=hidShiireDay]").val()).substr(0,10);
                            $("input[name=hidUsingDay]").val(strUsingDate);
                            $("#htxtUsingDate").text(strUsingDate); 	
                            if(strUsingDate.length != 0){
                                $("#idUsingYear").val(strUsingDate.substr(0,4));                            
                                $("#idUsingMonth").val(strUsingDate.substr(5,2));
                                $("#idUsingDay").val(strUsingDate.substr(8,2));
                            }
                        <%End If%>
                        afGetUsingDayYoubi();
                        afGetUsingDayYoubi2();
                        break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}

<%
'************************************************************************
'*	JS関数名    : afMeisaiChange_FCKubunJudg
'*	機能概要    : FC区分判断(ajax)[店舗変更時]
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function afMeisaiChange_FCKubunJudg() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行

	var xDataMap = {
		  strLogName      		 : "<% = apstrLogName %>"
		, intTenpo        		 : $("input[name=hidTenpoCD]").val()
		, intModeFlag	  		 : 2
		, intSelectTenpoIdx		 : $("input[name=hidTenpoIdx]").val()
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngSentakuKigyoCD		 : "<% = aplngKigyoCd %>"
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divDummyMeisai"
        ,name       : "afMeisaiChange_FCKubunJudg"
        ,url        : "../tsf050/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'fckubun_1':	//FC区分=1
                    if($("input[name=hidTenpoFlg]").val() == "1"){  
                        //店舗伝票合計金額(税込)、店舗伝票合計金額(税抜)、店舗外税消費税項目：表示
                        $(".idTenpoKingakuLine1").css("display","block")
                        $(".idKingakuLine_left").css("-webkit-border-bottom-left-radius","0px")
                        $(".idKingakuLine_right").css("-webkit-border-bottom-right-radius","0px")
				
                        //【店舗単価】・【店舗金額】項目表示
                        $(".tenpo_tanka").css("display","block")
                        $(".tenpo_kingaku").css("display","block")
                    }
			
                    //FC区分を隠し項目にセット
                    $("input[name=hidFCKbn]").val("1");

                    break;
			
                default:			//FC区分<>1
                    if($("input[name=hidTenpoFlg]").val() == "1"){  
                        //店舗伝票合計金額(税込)、店舗伝票合計金額(税抜)、店舗外税消費税項目：非表示
                        $(".idTenpoKingakuLine1").css("display","none")
                        $(".idKingakuLine_left").css("-webkit-border-bottom-left-radius"," 8px")
                        $(".idKingakuLine_right").css("-webkit-border-bottom-right-radius"," 8px")

                        $("#idKingakuLine4").css("display","none")
				
                        //【店舗単価】・【店舗金額】項目：非表示
                        $(".tenpo_tanka").css("display","none")
                        $(".tenpo_kingaku").css("display","none")
                    }
                    //FC区分を隠し項目にセット
                    $("input[name=hidFCKbn]").val("0");
                    break;
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}

<%
'************************************************************************
'*	JS関数名    : afGetShiirebiYoubi
'*	機能概要    : 仕入日の曜日取得
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afGetShiirebiYoubi() {
	// 仕入日の曜日取得
	cfSetWeekdayName_ById("idShiireYear","idShiireMonth","idShiireDay","idShiirebiYoubi");
	//隠し項目のセット
	//【仕入日】
	$("input[name=hidShiireDay]").val($("#idShiireYear").val() + "/" + $("#idShiireMonth").val() + "/" + $("#idShiireDay").val());
	
	//消費税率表示判断
	afGetSyouhizeiRate()
	//消費税ラベル判断
	afChangeSyouhizeiLabel()
	
	 //伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
					
	//店舗合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();
	
	return true;
}
<%
'************************************************************************
'*	JS関数名    : afGetShiirebiYoubi2
'*	機能概要    : 仕入日の曜日取得(ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ用)
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afGetShiirebiYoubi2() {
	cfSetWeekdayName_ById("idShiireYear","idShiireMonth","idShiireDay","idShiirebiYoubi2");
}

<%
'************************************************************************
'*	JS関数名    : afGetSeisanShiirebiYoubi
'*	機能概要    : 精算仕入日の曜日取得
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
// 精算仕入日の曜日取得
function afGetSeisanShiirebiYoubi() {
	cfSetWeekdayName_ById("idSeisanYear","idSeisanMonth","idSeisanDay","idSeisanShiirebiYoubi");
	//隠し項目のセット
	//【精算仕入日】
	$("input[name=hidSeisanShiireDate]").val($("#idSeisanYear").val() + "/" + $("#idSeisanMonth").val() + "/" + $("#idSeisanDay").val());
	
	//確定ボタン・コメント表示制御
	afKakutei_Comment();
	
	//消費税率表示判断
	afGetSyouhizeiRate()
	//消費税ラベル判断
	afChangeSyouhizeiLabel()
	
	 //伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
					
	//店舗合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();

	return true;
}
<%
'************************************************************************
'*	JS関数名    : afGetSeisanShiirebiYoubi2
'*	機能概要    : 精算仕入日の曜日取得(ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ用)
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afGetSeisanShiirebiYoubi2() {
	cfSetWeekdayName_ById("idSeisanYear","idSeisanMonth","idSeisanDay","idSeisanShiirebiYoubi2");
	return true;
}


<%
'************************************************************************
'*	JS関数名    : afChangeSyouhizeiLabel
'*	機能概要    : 消費税ラベル判断
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afChangeSyouhizeiLabel() {

	 if($("input[name=hidShiireDay]").val() < $("#hidNewSyouhizei_Start").val() && 
	    $("#hidNewSyouhizei_Start").val() <= $("input[name=hidSeisanShiireDate]").val()){
	    
	     //【消費税率】ラジオボタン：表示
		 <%'PC端末のログイン時
		 If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			   <%If apAllHensyuFlg Then%>
			   		$(".syouhizei_display").css("display","block");
			   		$(".syouhizei_display_none").css("display","none");
			   <%Else%>
			   		$(".syouhizei_display").css("display","none");
			   		$(".syouhizei_display_none").css("display","block");
			   		$("#idSyouhizeiritu_Now").text($("input[name=hidSyouhizeiRate]").val() + "%")
			   <%End If%>
			   //外税消費税(○%)表示
	 		  $(".HedderSumGoldZei1").text("(" + $("input[name=hidSyouhizeiRate]").val() + "%)");
		  <%'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末のログイン時
		  Else %>
		  	   	$(".syouhizei_display").css("display","block");
			   	$(".syouhizei_display_none").css("display","none");
			   	$(".syouhizei_display_hanei").css("display", "block");
				$("#idSyouhizeiritu_Now_hanei").text($("input[name=hidSyouhizeiRate]").val() + "%")
		  <%End If %>
	 }else{
		//【消費税率】ラジオボタン：非表示
		 $(".syouhizei_display").css("display","none");
		 $(".syouhizei_display_none").css("display","none");
		 $(".syouhizei_display_hanei").css("display", "none");
		 //外税消費税(○%)非表示
	 	 $(".HedderSumGoldZei1").text("");
	 }
}

<%
'************************************************************************
'*	JS関数名    : afKakutei_Comment
'*	機能概要    : 確定ボタン・コメント表示制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function afKakutei_Comment() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//精算仕入日日付妥当性チェック
	var xYear=$("#idSeisanYear").val()
	var xMonth=$("#idSeisanMonth").val()
	var xDay=$("#idSeisanDay").val()
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		afShowComment("精算仕入日の設定が誤っています。");
		return;
	}

	// Ajax実行
	
	var xDataMap = {
		  strLogName      		 : "<% = apstrLogName %>"
	    , lngShiiresakiCD 		 : $("input[name=hidShiiresakiCD]").val()
	    , strSeisanShiireDay     : $("#idSeisanYear").val()+"/"+ $("#idSeisanMonth").val()+"/"+$("#idSeisanDay").val()
		, intDefault_DispMode	 : $("input[name=hidDispPhase]").val()
		, intModeFlag	  		 : 3  		
		, intGatsudoFlg			 : $("#hidGatsudoFlg").val()
		, intKessanDay			 : $("#hidKessanDay").val()
		, lngSentakuKigyoCD		 : "<% = aplngKigyoCd %>"
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divDummyMeisai"
        ,name       : "afKakutei_Comment"
        ,url        : "../tsf050/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                case 'comment_none': // 正常終了
                    //▼確定表示
                    $("img[name=imgCmdKakutei]").css("display", "block");	//PC
                    $("#divReturnBtn1").css("display", "block");			//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
			
                    //【消費税率】ラベル表示判断
                    afChangeSyouhizeiLabel()
	  		
                    //▼コメント非表示{
                    $("#idCommonCommentBlock").hide();
			
                    break;
		
                default:	// コメント表示あり
                    //▼確定非表示
                    $("img[name=imgCmdKakutei]").css("display", "none");	//PC
                    $("#divReturnBtn1").css("display", "none");				//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
						
                    //【消費税率】ラベル表示判断	 		 
                    afChangeSyouhizeiLabel()
	 		 
                    //▼コメント表示
                    afShowComment($("#hidstrComment").val());
                    break;
            }
    	}
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}


<%
'************************************************************************
'*	JS関数名    : afGetSyouhizeiRate
'*	機能概要    : 消費税率表示判断
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afGetSyouhizeiRate() {
	//設定消費税率取得
	 if($("input[name=hidShiireDay]").val() < $("#hidNewSyouhizei_Start").val() && 
	    $("#hidNewSyouhizei_Start").val() <= $("input[name=hidSeisanShiireDate]").val()){

	    if($("#hidNewSyouhizei_Start").val() <=  $("input[name=hidSeisanShiireDate]").val()){
	 		var xSyouhizeiRate = $("#hidNewSyouhizei").val();
	 		$("#rdoSyouhiRate_1").attr("checked","checked");
		 }else{
	 		var xSyouhizeiRate = $("#hidOldSyouhizei").val();
	 		$("#rdoSyouhiRate_0").attr("checked","checked");
		 }
	    
	    //消費税にセット
	    $("input[name=hidSyouhizeiRate]").val(xSyouhizeiRate);
	 }else{
	 	if($("#hidNewSyouhizei_Start").val() <=  $("input[name=hidSeisanShiireDate]").val()){
	 		var xSyouhizeiRate = $("#hidNewSyouhizei").val();
		 }else{
	 		var xSyouhizeiRate = $("#hidOldSyouhizei").val();
		 }
	   //消費税にセット
	    $("input[name=hidSyouhizeiRate]").val(xSyouhizeiRate);

	 }
	 
	 //現消費税率をセット
	 if($("#hidNewSyouhizei_Start").val() <=  $("input[name=hidSeisanShiireDate]").val()){
	 	$("input[name=hidGenSyouhizeiRate]").val($("#hidNewSyouhizei").val());
	}else{
		$("input[name=hidGenSyouhizeiRate]").val($("#hidOldSyouhizei").val());
	}

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSakujo
'*	機能概要    : 明細削除ボタン押下時処理
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asMeisaiSakujo(xIdx) {

	//▼コピーを作る
	var xClone = $("#CloneMoto").clone();
	
	//▼見た目修正
	xClone.find("font[name=fontSyokuzaiaName]").text("");                   //食材名
	xClone.find("font[name=fontKikaku]").text("");                          //規格
	xClone.find("input[name=txtShiireQuantity]").val("");                   //仕入数量
	xClone.find("input[name=txtShiireQuantity]").css("display","none");
	xClone.find("font[name=fontShiireTani]").text("");                      //仕入単位
	xClone.find("font[name=fontShiireTanka]").text("");                     //仕入単価
	xClone.find("input[name=txtShiireTanka]").val("");
	xClone.find("input[name=txtShiireTanka]").css("display","none");
	xClone.find("font[name=fontKingaku]").text("");                         //金額
	xClone.find("font[name=fontTenpoTanka]").text("");                      //店舗単価
	xClone.find("input[name=txtTenpoTanka]").val("");
	xClone.find("input[name=txtTenpoTanka]").css("display","none");
	xClone.find("font[name=fontTenpoKingaku]").text("");                    //店舗金額
	xClone.find("font[name=fontIrisuu]").text("");                          //入数
	xClone.find("font[name=fontHacchuSuu]").text("");                       //発注数
	xClone.find("font[name=fontHacchuTani]").text("");                      //発注単位
	xClone.find("font[name=fontSyokuzaiCD]").text("");                  	//食材ｺｰﾄﾞ
	xClone.find("img[name=imgJisshiDateCalender]").css("display","none"); //実施日
	xClone.find("span[name=lblJisshiDate]").text("");
	xClone.find("select[name=selTeikyoTime]").val("");                    //提供時間
	xClone.find("select[name=selTeikyoTime]").css("display","none");         
	xClone.find("input[name=txtShokusyu]").val("");                       //食種
	xClone.find("input[name=txtShokusyu]").css("display","none");         
	xClone.find("input[name=txtRyoriName]").val("");                       //料理名
	xClone.find("input[name=txtRyoriName]").css("display","none");         
	
	//▼隠し項目セット
	xClone.find("input[name=hidRowCnt]").val("6")			<%'行番号%>
	xClone.find("input[name=hidZeiKbn]").val("0")			<%'消費税区分%>		
	xClone.find("input[name=hidKoushin]").val("9") 			<%'データ（更新区分）フェーズ%>
	xClone.find("input[name=hidKigyoSyokuzaiCd]").val("0")	<%'企業食材CD%>
	xClone.find("input[name=hidGyosyaSyokuzaiCd]").val("0") <%'業者食材CD%>
	xClone.find("input[name=hidSyokuzaiNm]").val("")		<%'食材名%>
	xClone.find("input[name=hidKikakuNm]").val("")			<%'規格%>
	xClone.find("input[name=hidIrisu]").val("0")			<%'入数%>
	xClone.find("input[name=hidHattyuSu]").val("0")			<%'発注数量%>
	xClone.find("input[name=hidSyukkaSu]").val("0")			<%'出荷数量%>
	xClone.find("input[name=hidTani]").val("")				<%'発注単位%>
	xClone.find("input[name=hidShiire]").val("0")			<%'仕入数量%>
	xClone.find("input[name=hidShiireTani]").val("")		<%'数量単位%>
	xClone.find("input[name=hidTanka]").val("0")			<%'仕入単価%>
	xClone.find("input[name=hidTanka_M]").val("0")			<%'売上単価(出荷情報用)%>
	xClone.find("input[name=hidTenpoTanka]").val("0")		<%'店舗仕入単価%>
	xClone.find("input[name=hidTankaKbn]").val("0")			<%'単価設定%>
	xClone.find("input[name=hidUpTanka]").val("0")			<%'店舗単価マスタ%>
	xClone.find("input[name=hidKingaku]").val("0") 			<%'仕入金額%>
	xClone.find("input[name=hidTenpoKingaku]").val("0")		<%'店舗仕入金額%>
	xClone.find("input[name=hidTenpoTanka_M]").val("0")		<%'店舗売上単価%>
	xClone.find("input[name=hidSoubaKbn]").val("0")			<%'相場品区分%>
	xClone.find("input[name=hidSyokuti]").val("0")	 		<%'諸口区分%>
	xClone.find("input[name=hidTekiyoCd]").val("0")			<%'摘要CD%>
	xClone.find("input[name=hidTekiyoMongon]").val("")		<%'摘要文言%>
	xClone.find("input[name=hidShokuzaiDel]").val("0")		<%'食材削除判断ﾌﾗｸﾞ%>
	xClone.find("input[name=hidVMFLG]").val("0")			<%'VM単価の使用判断ﾌﾗｸﾞ%>
	xClone.find("input[name=hidVMTanka]").val("0")			<%'VM店舗売価%>
	xClone.find("input[name=hidVMTekiFlg]").val("0")		<%'店舗単価摘要ﾌﾗｸﾞ%>
	xClone.find("input[name=hidVMUPRt]").val("0") 			<%'UP率%>
	xClone.find("input[name=hidVMUPKn]").val("0") 			<%'UP額%>
	xClone.find("input[name=hidVMHasuKbn]").val("0") 		<%'端数処理区分%>
	xClone.find("input[name=hidVMHsuketa]").val("0")		<%'端数桁数%>
	xClone.find("input[name=hidTankaHensyuFlg]").val("0")   <%'単価編集Flg%>
	xClone.find("input[name=hidSyokuzaiID]").val("0")  		<%'食材ID%>
	xClone.find("input[name=hidNomalTenpoTanka]").val("0")  <%'店舗単価(固定値用)%>
	
	//▼最後の行に追加
		$("#idMeisaiTableIn").append(xClone);
	
		
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*PC端末**********************************************************%>
		//親要素(クリックされた行)を削除する
		$("img[name=imgSakujo]").eq(xIdx).parent().parent().remove();
	<%ElseIf  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
	'*ｽﾏｰﾄﾌｫﾝ*************************************%>
		//明細ブロックの表示
		$("div[name=CloneMoto]").eq("6").toggle(false);
		//親要素(クリックされた行)を削除する
		$("div[name=CloneMoto]").eq(xIdx).remove();
	<%Else
	'*ﾀﾌﾞﾚｯﾄ**************************************%>
		//明細ブロックの表示
		$("tr[name=CloneMoto]").eq("6").toggle(false);
		//親要素(クリックされた行)を削除する
		$("table[name=imgSakujo]").eq(xIdx).parent().parent().remove();
	<%End if%>		
	
	//行番号編集
	for(var i = 0 ; i < 5 ; i++){
		$("input[name=hidRowCnt]").eq(i).val(i + 1);
	}
	
	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
	//店舗合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();

		
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*PC端末：****************************************%>
		//追加ボタン:表示
		$("#imgDenpyoSyokuzaiTuika").css("display","block");
	<%Else
	'*PC端末以外**************************************%>

		//追加ボタン:表示
		$("#tblAddMeisaiRow").css("display","block");
	<%End if%>
}

<%
'************************************************************************
'*	JS関数名    : afTankaSyuuseiJudge
'*	機能概要    : 単価項目判断(ラベル/テキストボックス)
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afTankaSyuuseiJudge() {
	//『単価修正しない』選択時
	if ($("input[name=rdoTankaSyusei]:checked").val()==0){
		for(var i = 0 ; i <  6 ; i++){
			if($("input[name=hidKoushin]").eq(i).val() == "9"){break;}
			if($("input[name=hidTankaHensyuFlg]").eq(i).val() == "1" && $("#hidDataPhase").val() == <%=CON_DATA_NONE%>){
			}else{
				if($("input[name=txtShiireTanka]").eq(i).val() != $("font[name=fontShiireTanka]").eq(i).text()){
					if (!confirm("元の単価情報に戻りますが、よろしいですか？")){
						$("#rdoTankaSyusei_1").attr("checked","checked");
						return;
					}else{break;}
				}else if (($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1" ) || $("input[name=hidTenpoFlg]").val() != "1"){
					 if($("input[name=txtTenpoTanka]").eq(i).val() != $("font[name=fontTenpoTanka]").eq(i).text()){
						if (!confirm("元の単価情報に戻りますが、よろしいですか？")){
							$("#rdoTankaSyusei_1").attr("checked","checked");
							return;
						}else{break;}
					}
				}
			}
		}
	}
	
	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidKoushin]").eq(i).val() == "9"){return;}
		
		//単価修正しない
		if ($("input[name=rdoTankaSyusei]:checked").val()==0){
			if($("input[name=hidTankaHensyuFlg]").eq(i).val() == "1" && $("#hidDataPhase").val() == <%=CON_DATA_NONE%>){
			}else{
				$("input[name=txtShiireTanka]").eq(i).val($("font[name=fontShiireTanka]").eq(i).text())
				$("input[name=txtTenpoTanka]").eq(i).val($("font[name=fontTenpoTanka]").eq(i).text())
			}
			if($("input[name=hidTankaHensyuFlg]").eq(i).val() == "1"){
				//【仕入単価】・【店舗単価】テキスト表示
				$("font[name=fontShiireTanka]").eq(i).css("display", "none");
				$("input[name=txtShiireTanka]").eq(i).css("display", "block");
				$("font[name=fontTenpoTanka]").eq(i).css("display", "none");
				$("input[name=txtTenpoTanka]").eq(i).css("display", "block");
			}else{
				//【仕入単価】・【店舗単価】ラベル表示
				$("font[name=fontShiireTanka]").eq(i).css("display", "block");
				$("input[name=txtShiireTanka]").eq(i).css("display", "none");
				$("font[name=fontTenpoTanka]").eq(i).css("display", "block");
				$("input[name=txtTenpoTanka]").eq(i).css("display", "none");
			}
			
			if(afShiireQuantityBlur(i)){
				if(afShiireTankaBlur(i)){
					if(afTenpoTankaBlur(i)){

						var ShiireQuantity	= $("input[name=hidShiire]").eq(i).val();       //仕入数量
						var ShiireTanka 	= $("input[name=hidTanka]").eq(i).val();        //仕入単価
						var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(i).val();   //店舗単価
			
						//【金額】計算
						afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,i);
						//【店舗金額】計算
						afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,i);
			}}}
		//単価修正する
		}else{
			//【仕入単価】・【店舗単価】テキスト表示
			$("font[name=fontShiireTanka]").eq(i).css("display", "none");
			$("input[name=txtShiireTanka]").eq(i).css("display", "block");
			$("font[name=fontTenpoTanka]").eq(i).css("display", "none");
			$("input[name=txtTenpoTanka]").eq(i).css("display", "block");
		}
	}
}

<%'▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼計算処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<%
'************************************************************************
'*	JS関数名    : afShiireQuantityBlur
'*	機能概要    : 仕入数量変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afShiireQuantityBlur(vIdx) {

	//テキストボックスの値取得
	var ShiireQuantity = $("input[name=txtShiireQuantity]").eq(vIdx).val()

	//「,」カンマを削除
	ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");
	
	//【仕入数量】テキストボックスにセット
	$("input[name=txtShiireQuantity]").eq(vIdx).val(ShiireQuantity)
	
	//--カンマ処理、小数3桁表示---------
	if(cfTextFormatNumber(frmMeisai.txtShiireQuantity[vIdx],7,3,1) == false || ShiireQuantity == ""){
	$("input[name=hidShiire]").eq(vIdx).val(ShiireQuantity);
	return false;}
	
	//テキストボックスの値を取得
	var ShiireQuantity = $("input[name=txtShiireQuantity]").eq(vIdx).val()

	//「,」カンマを削除
	ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");

	$("input[name=hidShiire]").eq(vIdx).val(parseFloat(ShiireQuantity));
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afShiireTankaBlur
'*	機能概要    : 仕入単価変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afShiireTankaBlur(vIdx) {

	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*PC端末：単体修正する/しないの条件あり*************************************%>
		 //【単価修正する】選択 or 食材が相場品
		if ($("input[name=rdoTankaSyusei]:checked").val()==1 || $("input[name=hidTankaHensyuFlg]").eq(vIdx).val() == "1"){
			
			var ShiireTanka = new String($("input[name=txtShiireTanka]").eq(vIdx).val()).replace(/,/g, "");
			$("input[name=txtShiireTanka]").eq(vIdx).val(ShiireTanka);

			//【仕入単価】ﾃｷｽﾄBOXにセット--カンマ処理、小数3桁表示---------
			if(cfTextFormatNumber(frmMeisai.txtShiireTanka[vIdx],7,2,1) == false || ShiireTanka == ""){
				$("input[name=hidTanka]").eq(vIdx).val(ShiireTanka);  //【仕入単価】隠し項目にセット
				return false;
			}
			
			var ShiireTanka = new String($("input[name=txtShiireTanka]").eq(vIdx).val()).replace(/,/g, "")	
			$("input[name=hidTanka]").eq(vIdx).val(ShiireTanka);  //【仕入単価】隠し項目にセット
		}
	 	//【単価修正しない】選択
		else{
			//ラベルの値を取得
			var ShiireTanka = $("font[name=fontShiireTanka]").eq(vIdx).text();
			//「,」カンマを削除
			ShiireTanka = new String(ShiireTanka).replace(/,/g, "");
			
			//【仕入単価】隠し項目にセット
			$("input[name=hidTanka]").eq(vIdx).val(parseFloat(ShiireTanka));
		}
	<%Else
	'*PC端末以外：テキストボックス表示時のみ************************************%>

			var ShiireTanka = new String($("input[name=txtShiireTanka]").eq(vIdx).val()).replace(/,/g, "")

			//--カンマ処理、小数2桁表示---------
			if(cfTextFormatNumber(frmMeisai.txtShiireTanka[vIdx],7,2,1) == false || ShiireTanka == "" ){
				$("input[name=hidTanka]").eq(vIdx).val(ShiireTanka);  //【仕入単価】隠し項目にセット
				return false;}
			
			var ShiireTanka = new String($("input[name=txtShiireTanka]").eq(vIdx).val()).replace(/,/g, "")	
			$("input[name=hidTanka]").eq(vIdx).val(ShiireTanka);  //【仕入単価】隠し項目にセット
	<%End If%>
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afTenpoTankaBlur
'*	機能概要    : 店舗単価変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afTenpoTankaBlur(vIdx) {

	if(($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1") || $("input[name=hidTenpoFlg]").val() != "1"){
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'*PC端末：単体修正する/しないの条件あり**********************************************************%>
		 //【単価修正する】選択 or 食材が相場品
			if ($("input[name=rdoTankaSyusei]:checked").val()==1 || $("input[name=hidTankaHensyuFlg]").eq(vIdx).val() == "1"){

				var TenpoTanka =  $("input[name=txtTenpoTanka]").eq(vIdx).val()
				    TenpoTanka = new String(TenpoTanka).replace(/,/g, "")	//「,」カンマを削除	
				$("input[name=txtTenpoTanka]").eq(vIdx).val(TenpoTanka);
				
				//--カンマ処理、小数3桁表示---------
				if(cfTextFormatNumber(frmMeisai.txtTenpoTanka[vIdx],7,2,1) == false || TenpoTanka == ""){
					//【店舗単価】隠し項目にセット
					$("input[name=hidTenpoTanka]").eq(vIdx).val(TenpoTanka);
					return false;
				}else{
					var TenpoTanka =  new String($("input[name=txtTenpoTanka]").eq(vIdx).val()).replace(/,/g, "")
					
					//【店舗単価(固定値用)】隠し項目にセット
					$("input[name=hidNomalTenpoTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
					//【店舗単価】隠し項目にセット
					$("input[name=hidTenpoTanka]").eq(vIdx).val(TenpoTanka);
					
				}
				
				if($("input[name=hidSyokuti]").eq(vIdx).val() == "1" && $("input[name=hidTenpoFlg]").val() != "1"){
					//【仕入単価】テキストボックスにセット
					$("input[name=txtShiireTanka]").eq(vIdx).val($("input[name=hidTenpoTanka]").eq(vIdx).val());
					//【仕入単価】隠し項目にセットし直し
					$("input[name=hidTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
				}
				
			}
		 //【単価修正しない】選択
			else{
				
				var TenpoTanka =  $("font[name=fontTenpoTanka]").eq(vIdx).text()
					TenpoTanka = new String(TenpoTanka).replace(/,/g, "")		//「,」カンマを削除
				
				//【店舗単価】隠し項目にセット
				$("input[name=hidTenpoTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
			
			}
		<%Else
		'*PC端末以外：テキストボックス表示時のみ**************************************%>

			var TenpoTanka = new String($("input[name=txtTenpoTanka]").eq(vIdx).val()).replace(/,/g, "")	//「,」カンマを削除

			//--カンマ処理、小数2桁表示---------
			if(cfTextFormatNumber(frmMeisai.txtTenpoTanka[vIdx],7,2,1) == false || TenpoTanka == ""){
				$("input[name=hidTenpoTanka]").eq(vIdx).val(TenpoTanka);	//【店舗単価】隠し項目にセット
				return false;
			}else{
				var TenpoTanka =  new String($("input[name=txtTenpoTanka]").eq(vIdx).val()).replace(/,/g, "")
				
				//【店舗単価(固定値用)】隠し項目にセット
				$("input[name=hidNomalTenpoTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
				//【店舗単価】隠し項目にセット
				$("input[name=hidTenpoTanka]").eq(vIdx).val(TenpoTanka);
			}

			if($("input[name=hidSyokuti]").eq(vIdx).val() == "1" && $("input[name=hidTenpoFlg]").val() != "1"){
				//【仕入単価】テキストボックスにセット
				$("input[name=txtShiireTanka]").eq(vIdx).val($("input[name=hidTenpoTanka]").eq(vIdx).val());
				//【仕入単価】隠し項目にセットし直し
				$("input[name=hidTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
			}
		<%End If%>
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiKingakuKeisan
'*	機能概要    : 明細部金額計算処理
'*	引数        : vShiireQuantity:仕入数量、vShiireTanka:仕入単価、vIdx:Index
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afMeisaiKingakuKeisan(vShiireQuantity, vShiireTanka,vIdx) {

	//【金額】
	var ShiireMoney = parseFloat(vShiireQuantity) * parseFloat(vShiireTanka);
	ShiireMoney = afRounding(ShiireMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
	//【金額】隠し項目にセット
	$("input[name=hidKingaku]").eq(vIdx).val(parseFloat(ShiireMoney));
	
	//【金額】表示
	ShiireMoney = cfChgNumToStr(ShiireMoney,1);	//３桁区切り
    $("font[name=fontKingaku]").eq(vIdx).text(ShiireMoney);

	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiTenpoKingakuKeisan
'*	機能概要    : 明細部店舗金額計算処理
'*	引数        : vShiireQuantity:仕入数量、vTenpoTanka:店舗単価、vIdx:Index
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afMeisaiTenpoKingakuKeisan(vShiireQuantity,vTenpoTanka,vIdx) {
	if (($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1" )|| $("input[name=hidTenpoFlg]").val() != "1"){

		//【店舗金額】
		var TenpoMoney = parseFloat(vShiireQuantity) * parseFloat(vTenpoTanka);
		TenpoMoney = afRounding(TenpoMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
		//【店舗金額】隠し項目にセット
		$("input[name=hidTenpoKingaku]").eq(vIdx).val(parseFloat(TenpoMoney));
		
		//【店舗金額】表示
		TenpoMoney = cfChgNumToStr(TenpoMoney,1);	//３桁区切り
	   	$("font[name=fontTenpoKingaku]").eq(vIdx).text(TenpoMoney);	

		//店舗伝票合計金額計算
		afTenpoDenpyoKingaku_Saikeisan();
	}
}

<%
'************************************************************************
'*	JS関数名    : afDenpyoKingaku_Saikeisan	
'*	機能概要    : 伝票合計金額再計算
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afDenpyoKingaku_Saikeisan(){
	var xSotozeiSyokuzaiSum	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum	= 0	//非課税食材合計

	//伝票合計金額(税抜)
	var xDenpyoGoukeiIn = 0
	for(var i = 0; i < 6 ; i++){
		if ($("input[name=hidZeiKbn]").eq(i).val() == 0){
			//【外税食材合計(消費税区分=0 )】
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat($("input[name=hidKingaku]").eq(i).val())
		}else if(	$("input[name=hidZeiKbn]").eq(i).val() == "1"){
			//【内税食材合計(消費税区分 =1 )】→合計桁数処理にて明細単位で丸める
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding($("input[name=hidKingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計(消費税区分 =2)】
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat($("input[name=hidKingaku]").eq(i).val())
		}
	}
	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//--------------------------------------------------------------------------------------------------------------------------------------------------
	
	//【外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//隠し項目にセット
	$("input[name=hidSumGoldZei1]").val(xGaizeiSyouhizei);
	//表示
	$("#SumGoldZei1").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSyouhizeiRate]").val()))
	xUtizeiSyouhizei = afRounding(xUtizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//隠し項目にセット
	$("input[name=hidUtizeiSyouhizei]").val(xUtizeiSyouhizei);
	
	
	//【伝票合計金額(税込)】⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xGaizeiSyouhizei) +  parseFloat(xUtizeiSYokuzaiSum) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldIn]").val(xDenpyoGoukeiIn);
	//表示
	$("#SumGoldIn").text(cfChgNumToStr(xDenpyoGoukeiIn,1));
	
	
	//【伝票合計金額(税抜)】⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xUtizeiSYokuzaiSum) -  parseFloat(xUtizeiSyouhizei) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldOut]").val(xDenpyoGoukeiOut);
	//表示
	$("#SumGoldOut").text(cfChgNumToStr(xDenpyoGoukeiOut,1));
	
	//【外税対象金額】
	$("input[name=hidSotozaiTaisyoKingaku]").val(xSotozeiSyokuzaiSum);
}

<%
'************************************************************************
'*	JS関数名    : afTenpoDenpyoKingaku_Saikeisan
'*	機能概要    : 店舗伝票合計金額再計算
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afTenpoDenpyoKingaku_Saikeisan(){
	var xSotozeiSyokuzaiSum	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum	= 0	//非課税食材合計

	if ($("input[name=hidTenpoFlg]").val() == "1"){
		if (!($("input[name=hidFCKbn]").val() == "1")) {return;}
	}
	
	//伝票合計金額(税抜)
	var xDenpyoGoukeiIn = 0
	for(var i = 0; i < 6 ; i++){
		if ($("input[name=hidZeiKbn]").eq(i).val() == 0){
			//【外税食材合計】 
			//消費税区分=0 
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat($("input[name=hidTenpoKingaku]").eq(i).val())
		}else if(	$("input[name=hidZeiKbn]").eq(i).val() == "1"){
			//【内税食材合計】→合計桁数処理にて明細単位で丸める
			//消費税区分 =1 
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding($("input[name=hidTenpoKingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計】
			//消費税区分 =2
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat($("input[name=hidTenpoKingaku]").eq(i).val())
		}
	}
	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
		
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//--------------------------------------------------------------------------------------------------------------------------------------------------
	
	//【外税消費税】
	//⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//隠し項目にセット
	$("input[name=hidSumGoldZei1_Tenpo]").val(xGaizeiSyouhizei);
	//表示
	$("#SumGoldZei1_Tenpo").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【内税消費税】
	//⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSyouhizeiRate]").val()))
	xUtizeiSyouhizei = afRounding(xUtizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//隠し項目にセット
	$("input[name=hidTenpoUtizeiSyouhizei]").val(xUtizeiSyouhizei);
	
	
	//【伝票合計金額(税込)】
	//⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xGaizeiSyouhizei) +  parseFloat(xUtizeiSYokuzaiSum) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldIn_Tenpo]").val(xDenpyoGoukeiIn);
	//表示
	$("#SumGoldIn_Tenpo").text(cfChgNumToStr(xDenpyoGoukeiIn,1));
	
	//【伝票合計金額(税抜)】
	//⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xUtizeiSYokuzaiSum) -  parseFloat(xUtizeiSyouhizei) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldOut_Tenpo]").val(xDenpyoGoukeiOut);
	//表示
	$("#SumGoldOut_Tenpo").text(cfChgNumToStr(xDenpyoGoukeiOut,1));
	
	//【店舗外税対象金額】
	$("input[name=hidTenpoSotozeiTaisyoKingaku]").val(xSotozeiSyokuzaiSum);
}
<%'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲計算処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asCheckInput_LayerOpen
'*	機能概要    : 検索条件入力部の入力チェック(ﾚｲﾔｰ表示前)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function asCheckInput_LayerOpen(){
	//▼【店舗】「選択なし」項目選択
	if(	$("input[name=hidTenpoCD]").val() == "0" && $("input[name=hidTenpoIdx]").val()=="0"){
		alert("店舗を選択して下さい。")
		$("#idTenpoSelector").focus();
		return false;
	}
	
	//▼【仕入先】「選択なし」項目選択
	if($("SELECT[name=selShiiresaki]").css("display") == "block" && $("#idShiiresakiSelector").val() == "0"){
		alert("仕入先を選択して下さい。")
		$("#idShiiresakiSelector").focus();
		return false;
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_ScreenTransition
'*	機能概要    : 画面遷移前の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13. 2. 1 新規作成 by安田
'************************************************************************
%>
function asCheckInput_ScreenTransition(){
	<%If Not(apShiireSuHensyuFlg) Then%>
		return true;
	<%End If%>
	
	if( $("input[name=hidTenpoFlg]").val() == "1"){
	//本部ログイン
		//▼【店舗名】「選択なし」以外を選択
		if($("#idTenpoSelector").val() != "0"){
			//入力内容が破棄されますが、よろしいですか？";
		    if (!confirm("<% = MSG_COMF008%>")){return false;}
		}
	}else{
		//▼【仕入先名】「選択なし」以外を選択
		if($("#idShiiresakiSelector").val() != "0"){
			//入力内容が破棄されますが、よろしいですか？";
		    if (!confirm("<% = MSG_COMF008%>")){return false;}
		}
	}
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック(確定ボタン押下時)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 18.3.15 【保守対応】科目セレクトボックスの読込失敗時、確定できないよう制御を追加（help-2212） by 末永
'*              : Rev 18. 6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.9.11 【保守対応】部門セレクトボックスの読込失敗時、確定できないよう制御を追加（help-3091） by tamura
'************************************************************************
%>
function asCheckInput(){
	var xSumShiiresu
	xSumShiiresu = 0
	
	//---------------------------------------------------
	//隠し項目に値をセット
	//---------------------------------------------------
	<%'新規登録時
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		//【元伝票番号】
		$("input[name=hidMotoDenpyoNo_H]").val($("#selDenpyomoto").val());
		//【支払区分】
		$("input[name=hidShiharaiKbn]").val($("#selKubun option:selected").val())	
	<%End If%>
	
	//【企業側備考】
		$("input[name=hidKigyoBiko]").val($("#txtBikou").val());
		
	<%	'PC端末のログイン時
	If  cfEqDeviceType(G_CON_DEVICE_PC) Then %>

		//---------------------------------------------------
		// ヘッダー部
		//---------------------------------------------------
		
		/* 共通 **********************************************/
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			//-【店舗名】-----------------------------------------
			if(	$("input[name=hidTenpoCD]").val() == "0" && $("input[name=hidTenpoIdx]").val()=="0"){
				alert('<%=Replace(MSG_ERR004, "{0}", "店舗")%>');
				$("#idTenpoSelector").focus();
				return false;
			}
			
            //-【部門コード】-----------------------------------------
			if($("#idBumonSelector").val() == null){
			    alert("部門リストが読み込まれていないため、確定できません。");
			    $("#idBumonSelector").focus();
			    return false;
			}
			if($("#idBumonSelector").children().length != 1 && $("#idBumonSelector option:selected" ).val() == "0"){
				alert('<%=Replace(MSG_ERR004, "{0}", "部門")%>');
				$("#idBumonSelector").focus();
				return false;
			}
			
			//-【仕入先コード】-----------------------------------------
			if($("#idShiiresakiSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "仕入先")%>');
			$("#idShiiresakiSelector").focus();
			return false;
			}
		
		<%End If%>

        //-【科目コード】-----------------------------------------
        if($("#idKamokuSelector").val() == null){
            alert("科目リストが読み込まれていないため、確定できません。");
            $("#idKamokuSelector").focus();
            return false;
		}

		if($("#idKamokuSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "科目")%>');
			$("#idKamokuSelector").focus();
			return false;
		}
		
		//-【備考】-----------------------------------------
		if($(".desiplay_biko").css("display") == "block"){
			//名称SQLチェック
			cfValidateSQL_ById("txtBikou");
		
			//桁数チェック
			if (cfValidateLength_ById("txtBikou",100)==false){return false;}
		}
	<%End If%>
	//-【伝票合計金額(税込)】-----------------------------------------
	if ($("input[name=hidSumGoldIn]").val() > 99999999 || $("input[name=hidSumGoldIn]").val() < -99999999 ){
		if($("input[name=hidTenpoFlg]").val() == "1"){ //本部ログイン
			alert("明細金額の制限を越えています。")
		}else{
			alert("明細金額の制限を越えています。\n食材の単価設定を確認してください。")
		}
		return false;
	}
	
	//-【店舗伝票合計金額(税込)】-----------------------------------------
	if ($("input[name=hidSumGoldIn_Tenpo]").val() > 99999999 || $("input[name=hidSumGoldIn_Tenpo]").val() < -99999999 ){
		alert("明細金額の制限を越えています。");
		return false;
	}

	<%	'PC端末ログイン時
	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
		/*伝票登録、返品登録(新規)時***************************/
		<%
		If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
			//-【元伝票番号】-----------------------------------------
				//数値チェック
				if (cfValidateIsCode_ById("selDenpyomoto",1)==false){return false;}
			//-【仕入日】-----------------------------------------
				//日付の妥当性チェック
				if (!cfValidateIsDate_ById("idShiireYear","idShiireMonth","idShiireDay")) {return false;}
				
			//-【精算仕入日】-----------------------------------------
				//日付の妥当性チェック
				if (!cfValidateIsDate_ById("idSeisanYear","idSeisanMonth","idSeisanDay")) {return false;}
			
		<%End If %>
		/*伝票訂正、返品伝票登録、差分伝票登録時****************/
		<%
		If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then %>
		//-【科目コード】-----------------------------------------
		if($("#idKamokuSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "科目")%>');
			$("#idKamokuSelector").focus();
			return false;
		}
		
		//-【精算仕入日】-----------------------------------------
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idSeisanYear","idSeisanMonth","idSeisanDay")) {return false;}
		<%End If%>


        //-【使用日】-----------------------------------------	            
		    if($("#hidUsingDateFlg").val() == 2){			    
		        //必須チェック
		        if($("#idUsingYear").val() == "" || $("#idUsingMonth").val() == ""  || $("#idUsingDay").val() == "" ){
		            alert("使用日を入力してください。");
		            $("#idUsingYear").focus();
		            return false;
		        }
		    }               
        if($("#hidUsingDateFlg").val() != 0){			    			    
            if( $("#idUsingYear").val() != "" || $("#idUsingMonth").val() != ""  || $("#idUsingDay").val() != "" ){
                //日付の妥当性チェック
                if (!cfValidateIsDate_ById("idUsingYear","idUsingMonth","idUsingDay")) {return false;}
                //仕入日以降の設定かチェック
                if(!cfValidateDateCompare_ByVal($("#idShiireYear").val(),$("#idShiireMonth").val(),$("#idShiireDay").val(),
                                                $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                    ){
                    alert("使用日には仕入日以降を設定してください。");
                    $("#idUsingYear").focus();
                    return false;
                }
            }
        }


	<%End If%>

	//---------------------------------------------------
	// 明細部
	//---------------------------------------------------
	
	/* 共通 **********************************************/
	
	if($("input[name=hidKoushin]").eq(0).val() == "9"){
		alert("明細を入力してください。");
		return false;
	}
	
	//明細に入力されている分、Loop
	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidKoushin]").eq(i).val() != "9"){
			//-【仕入数量】-----------------------------------------
		    //空の時は"0"をセット→金額再計算
		    if($("input[name=hidShiire]").eq(i).val() == "" || $("input[name=hidShiire]").eq(i).val() == "0"){
		        $("input[name=txtShiireQuantity]").eq(i).val("0");
		        //仕入数量変換
		        afShiireQuantityBlur(i);
		        var ShiireQuantity	= $("input[name=hidShiire]").eq(i).val();
		        var ShiireTanka 	= $("input[name=hidTanka]").eq(i).val();
		        var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(i).val();

		        //【金額】計算
		        afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,i);
		        //【店舗金額】計算
		        afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,i);
				
		    }
			
			//桁数チェック(整数部7桁、小数部3桁)+数値チェック
			if (!cfValidateIsNumeric2(frmMeisai.hidShiire[i],7,3)){
			$("input[name=txtShiireQuantity]").eq(i).focus();
			return false;}
			
			//返品伝票時
			if($("input[name=hidDenpyoKbn]").val() == "1"){
				//マイナスチェック
				if ($("input[name=hidShiire]").eq(i).val().charAt(0)=="-") {
					alert("<% = P_CON_MEG_HENPIN_MINUS%>");
					$("input[name=txtShiireQuantity]").eq(i).focus();
					return false;
				}
			}

		  //▼本部ログイン
			if ($("input[name=hidTenpoFlg]").val() == "1"){
			//-【仕入単価】-----------------------------------------
				//ブランクチェック(必須チェック)
				if (cfValidateIsBlank(frmMeisai.txtShiireTanka[i],"仕入単価")==false){
				$("input[name=txtShiireTanka]").eq(i).focus();
				return false;}
							
				//桁数チェック(整数部7桁、小数部2桁)
				if ( cfValidateIsNumeric2(frmMeisai.hidTanka[i],7,2) ==false){
				$("input[name=txtShiireTanka]").eq(i).focus();
				return false;}
				
				//マイナスチェック
				if (!cfValidateMinus(frmMeisai.hidTanka[i])){
				$("input[name=txtShiireTanka]").eq(i).focus();
				return false;}
			}
			//-【仕入金額】-----------------------------------------
				//桁数チェック
				if(($("input[name=hidKingaku]").eq(i).val() < -99999999) || (99999999 < $("input[name=hidKingaku]").eq(i).val())){
					if($("input[name=hidTenpoFlg]").val() == "1"){ //本部ログイン
						alert("明細金額の制限を越えています。");
					}else{
						alert("明細金額の制限を越えています。\n食材の単価設定を確認してください。");
					}
					return false;
				}
			
		if(!($("input[name=hidFCKbn]").val() == "0" && $("input[name=hidTenpoFlg]").val() == "1")){
			//-【店舗単価】-----------------------------------------
			  //▼本部ログイン
				if( $("input[name=hidTenpoFlg]").val() == "1" ){
					//ブランクチェック(必須チェック)
					if (cfValidateIsBlank(frmMeisai.txtTenpoTanka[i],"店舗単価")==false){
					$("input[name=txtTenpoTanka]").eq(i).focus();
					return false;}
			  //▼店舗ログイン
				}else{
					//ブランクチェック(必須チェック)
					if (cfValidateIsBlank(frmMeisai.txtTenpoTanka[i],"仕入単価")==false){
					$("input[name=txtTenpoTanka]").eq(i).focus();
					return false;}
				}
				
				//桁数チェック(整数部7桁、小数部2桁)
				if ( cfValidateIsNumeric2(frmMeisai.hidTenpoTanka[i],7,2) ==false){
				$("input[name=txtTenpoTanka]").eq(i).focus();
				return false;}
				
				//マイナスチェック
				if (!cfValidateMinus(frmMeisai.hidTenpoTanka[i])){
				$("input[name=txtTenpoTanka]").eq(i).focus();
				return false;}
				
				//-【店舗金額】-----------------------------------------
				//桁数チェック
				if(($("input[name=hidTenpoKingaku]").eq(i).val() < -99999999) || (99999999 < $("input[name=hidTenpoKingaku]").eq(i).val())){
					alert("明細金額の制限を越えています。");
					return false;
				}
			}
			
			/*伝票訂正、返品伝票登録、差分伝票登録時****************/
			<%
			If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then %>
				//-【食材ｺｰﾄﾞ】-----------------------------------------
				//マスタ情報存在チェック。明細データ取得時の食材削除判断ﾌﾗｸﾞが1の場合警告を表示
				if($("input[name=hidShokuzaiDel]").eq(i).val() == 1){
				alert("食材が削除されています。");
				return false;
				}
			<%End If%>

			<%If cfEqDeviceType(G_CON_DEVICE_PC) And apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			if( $("#hidSoftoMeritUseFlg").val() == "1" ){
			    //-【食種】-----------------------------------------
			    //名称SQLチェック
			    cfValidateSQL(frmMeisai.txtShokusyu[i]);

			    //桁数チェック(整数部7桁、小数部2桁)
			    if ( cfValidateZenkakuLength(frmMeisai.txtShokusyu[i],30) ==false){
			        $("input[name=txtShokusyu]").eq(i).focus();
			        return false;
			    }

			    //-【料理名】-----------------------------------------
			    //名称SQLチェック
			    cfValidateSQL(frmMeisai.txtRyoriName[i]);

			    //桁数チェック(整数部7桁、小数部2桁)
			    if ( cfValidateZenkakuLength(frmMeisai.txtRyoriName[i],60) ==false){
			        $("input[name=txtRyoriName]").eq(i).focus();
			        return false;
			    }
			}
            <% End If %>
		}
	}
	<%If apintDefault_DisplayFlag <> CON_MODE_TEISEI Then %>
	//明細に入力されている分、Loop
		for(var i = 0 ; i <  6 ; i++){
			if($("input[name=hidMeisaiKoushin]").eq(i).val() == "9"){break;}
				xSumShiiresu = parseFloat($("input[name=hidShiire]").eq(i).val())
				if(xSumShiiresu != "0"){break;}
		}
		if (xSumShiiresu == "0"){
			alert("仕入数量が0以外の明細を入力してください。");
			$("input[name=txtShiireQuantity]").eq(0).focus();
			return false;
		}
	
	<%End If%>
}

<%
'************************************************************************
'*	JS関数名    : afTenpoTankaHandan
'*	機能概要    : 店舗単価判断
'*	引数        : xIdx 明細行Index
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afTenpoTankaHandan(xIdx){
	var apcurTanka = $("input[name=hidTanka]").eq(xIdx).val()
	
	if ($("input[name=hidVMFLG]").eq(xIdx).val()=="1") {
		//仕入単価, 店舗単価, VM店舗単価適用ﾌﾗｸﾞ,UP率, UP額, 端数処理区分. 端数桁数
		apcurTanka = GetVMTenpoShiireTanka($("input[name=hidTanka]").eq(xIdx).val(), $("input[name=hidTenpoTanka]").eq(xIdx).val(), $("input[name=hidVMTekiFlg]").eq(xIdx).val(), $("input[name=hidVMUPRt]").eq(xIdx).val(), $("input[name=hidVMUPKn]").eq(xIdx).val(), $("input[name=hidVMHasuKbn]").eq(xIdx).val(), $("input[name=hidVMHsuketa]").eq(xIdx).val());
		$("input[name=txtTenpoTanka]").eq(xIdx).val(apcurTanka)
	} else {
		switch (Number($("input[name=hidTankaKbn]").eq(xIdx).val())) {
		case 0:
			apcurTanka = afRounding(parseFloat(apcurTanka)*(1+Number($("input[name=hidUpTanka]").eq(xIdx).val()/100))*100,1,0)/100;
			$("input[name=txtTenpoTanka]").eq(xIdx).val(apcurTanka)
			break;
		case 1:
			apcurTanka = parseFloat(apcurTanka)+Number($("input[name=hidUpTanka]").eq(xIdx).val());
			$("input[name=txtTenpoTanka]").eq(xIdx).val(apcurTanka)
			break;
		default:
			//【店舗単価】テキストボックスにセット
			$("input[name=txtTenpoTanka]").eq(xIdx).val($("input[name=hidNomalTenpoTanka]").eq(xIdx).val());
			break;
		}
	}
}

<%
'************************************************************************
'*	JS関数名    : afTenpoDenpyoKingaku_Saikeisan
'*	機能概要    : 新単価値セット
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function GetVMTenpoShiireTanka(monHonbuTannka,monTenpoTannka,numTankaFlag,upRate,upMoney,numShoriKubun,numKetasu) {

	var monHonbuTannka = monHonbuTannka;
	var monTenpoTannka = monTenpoTannka;
	var numTankaFlag = Number(numTankaFlag);
	var upRate = Number(upRate);
	var upMoney = Number(upMoney);
	var numShoriKubun = Number(numShoriKubun);
	var numKetasu = Number(numKetasu);
	
	var apvResult;

	if (numTankaFlag==0 ) {
		return monHonbuTannka;
	}

	
	if (upRate==0){
		monTannka = monTenpoTannka;
	} else {
		monTannka = monHonbuTannka * upRate + upMoney;
	}
	switch (Number(numKetasu)) {
		case 1:
			apvResult=1;
			break;
		case 2:
			apvResult=10;
			break;
		case 3:
			apvResult=100;
			break;
	}
	if (isNaN(Number(monTannka)) == true) {
		monTannka = Math.round(cfChgStrToNum(monTannka)*10000000);
	} else {
		monTannka = Math.round(Number(monTannka)*10000000);
	}
	monTannka=Number(monTannka*Number(apvResult)/(10000000));
	switch (Number(numShoriKubun)) {
		case 1:
			monTannka=(Math.floor(Number(monTannka))/Number(apvResult));
			return monTannka;
			break;
		case 2:
			monTannka=(Math.round(Number(monTannka))/Number(apvResult));
			return monTannka;
			break;
		case 3:
			monTannka=(Math.ceil(Number(monTannka))/Number(apvResult));
			return monTannka;
			break;
		default:
			monTannka=(Math.ceil(Number(monTannka))/Number(apvResult));
			return monTannka;
	}	
}


<%
'************************************************************************
'*	JS関数名    : afAllKingakuKeisan
'*	機能概要    : 伝票全ての金額を再計算する
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afAllKingakuKeisan() {
	for(var xIdx = 0 ; xIdx < 6 ; xIdx++){
		if($("input[name=hidKoushin]").eq(xIdx).val() == "9"){break;}
			var ShiireQuantity	= $("input[name=hidShiire]").eq(xIdx).val();       //仕入数量
			var ShiireTanka 	= $("input[name=hidTanka]").eq(xIdx).val();        //仕入単価
			var TenpoTanka		= $("input[name=hidTenpoTanka]").eq(xIdx).val();   //店舗単価
			//【金額】計算
			afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,xIdx);
			//【店舗金額】計算
			afMeisaiTenpoKingakuKeisan(ShiireQuantity,TenpoTanka,xIdx);
	}
}

<%
'************************************************************************
'*	JS関数名    : afAllIsanKingakuKeisan
'*	機能概要    : 伝票全ての違算金額を再計算する
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
%>
function afAllIsanKingakuKeisan() {
	var xSotozeiSyokuzaiSum	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum	= 0	//非課税食材合計
	var xDenpyoGoukeiIn = 0		//伝票合計金額(税込)
	var xSotozeiSyokuzaiSum_T	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum_T	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum_T	= 0	//非課税食材合計
	var xDenpyoGoukeiIn_T = 0		//伝票合計金額(税込)
	
	for(var xIdx = 0 ; xIdx < 6 ; xIdx++){
		if($("input[name=hidKoushin]").eq(xIdx).val() == "9"){break;}
		
		//仕入数量「,」カンマを削除
		var ShiireQuantity = $("font[name=fontShiireQuantity_Isan]").eq(xIdx).text()
		ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");
		//仕入単価「,」カンマを削除
		var ShiireTanka = $("font[name=fontShiireTanka_Isan]").eq(xIdx).text()
		ShiireTanka = new String(ShiireTanka).replace(/,/g, "");
		//店舗単価「,」カンマを削除
		var TenpoTanka = $("font[name=fontTenpoTanka_Isan]").eq(xIdx).text()
		TenpoTanka = new String(TenpoTanka).replace(/,/g, "");
		
		var xIsanKingaku = ShiireQuantity * ShiireTanka
		var xTenpoIsanKingaku = ShiireQuantity * TenpoTanka
		
		xIsanKingaku = afRounding(xIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		xTenpoIsanKingaku = afRounding(xTenpoIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
		//▼【金額】隠し項目
		 $("input[name=hidIsanUriageMoney]").eq(xIdx).val(xIsanKingaku)
		 $("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val(xTenpoIsanKingaku)
		
		//▼【金額】表示
		xIsanKingaku = cfChgNumToStr(xIsanKingaku,1);	//３桁区切り
	    $("font[name=fontKingaku_Isan]").eq(xIdx).text(xIsanKingaku);
	    
	    xTenpoIsanKingaku = cfChgNumToStr(xTenpoIsanKingaku,1);	//３桁区切り
	    $("font[name=fontTenpoKingaku_Isan]").eq(xIdx).text(xTenpoIsanKingaku);
	    
	    //▼【金額】差異判断
	    if($("input[name=hidIsanUriageMoney]").eq(xIdx).val() != $("input[name=hidKingaku]").eq(xIdx).val()){
	    	 $("font[name=fontKingaku_Isan]").eq(xIdx).css("color", "red");
	    }else{
	    	$("font[name=fontKingaku_Isan]").eq(xIdx).css("color", "");
	    }
	    
	    if($("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val() != $("input[name=hidTenpoKingaku]").eq(xIdx).val()){
	    	$("font[name=fontTenpoKingaku_Isan]").eq(xIdx).css("color", "red");
	    }else{
	    	$("font[name=fontTenpoKingaku_Isan]").eq(xIdx).css("color", "");
	    }
	    
	    //▼【売上金額】税区分振り分け
	    if ($("input[name=hidZeiKbn]").eq(xIdx).val() == 0){
			//【外税食材合計(消費税区分=0 )】
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat($("input[name=hidIsanUriageMoney]").eq(xIdx).val())
		}else if(	$("input[name=hidZeiKbn]").eq(xIdx).val() == "1"){
			//【内税食材合計(消費税区分 =1 )】→合計桁数処理にて明細単位で丸める
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding($("input[name=hidIsanUriageMoney]").eq(xIdx).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計(消費税区分 =2)】
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat($("input[name=hidIsanUriageMoney]").eq(xIdx).val())
		}
		
		//▼【店舗売上金額】税区分振り分け
	    if ($("input[name=hidZeiKbn]").eq(xIdx).val() == 0){
			//【外税食材合計(消費税区分=0 )】
			xSotozeiSyokuzaiSum_T = parseFloat(xSotozeiSyokuzaiSum_T) +  parseFloat($("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val())
		}else if(	$("input[name=hidZeiKbn]").eq(xIdx).val() == "1"){
			//【内税食材合計(消費税区分 =1 )】→合計桁数処理にて明細単位で丸める
			xUtizeiSYokuzaiSum_T =  parseFloat(xUtizeiSYokuzaiSum_T) + afRounding($("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計(消費税区分 =2)】
			xHikazeiSyokuzaiSum_T =  parseFloat(xHikazeiSyokuzaiSum_T) +  parseFloat($("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val())
		}
	}
	
	//▼伝票合計金額(税込)(税抜)・外税消費税-------------------------------------------------------	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));	
	
	//【外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//表示
	$("#SumGoldZei1_Isan").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSyouhizeiRate]").val()))
	xUtizeiSyouhizei = afRounding(xUtizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));	
	
	//【伝票合計金額(税込)】⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xGaizeiSyouhizei) +  parseFloat(xUtizeiSYokuzaiSum) +  parseFloat(xHikazeiSyokuzaiSum)
	//表示
	$("#SumGoldIn_Isan").text(cfChgNumToStr(xDenpyoGoukeiIn,1));
	
	//【伝票合計金額(税抜)】⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xUtizeiSYokuzaiSum) -  parseFloat(xUtizeiSyouhizei) +  parseFloat(xHikazeiSyokuzaiSum)
	//表示
	$("#SumGoldOut_Isan").text(cfChgNumToStr(xDenpyoGoukeiOut,1));
	
	//▼店舗伝票合計金額(税込)(税抜)・店舗外税消費税-------------------------------------------------------	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum_T = afRounding(xSotozeiSyokuzaiSum_T,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum_T = afRounding(xHikazeiSyokuzaiSum_T,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));	
	
	//【外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei_T =  parseFloat(xSotozeiSyokuzaiSum_T) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / 100
	xGaizeiSyouhizei_T = afRounding(xGaizeiSyouhizei_T,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//表示
	$("#SumGoldZei1_Tenpo_Isan").text(cfChgNumToStr(xGaizeiSyouhizei_T,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei_T =  parseFloat(xUtizeiSYokuzaiSum_T) *  parseFloat($("input[name=hidSyouhizeiRate]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSyouhizeiRate]").val()))
	xUtizeiSyouhizei_T = afRounding(xUtizeiSyouhizei_T,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));	
	
	//【伝票合計金額(税込)】⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn_T =  parseFloat(xSotozeiSyokuzaiSum_T) +  parseFloat(xGaizeiSyouhizei_T) +  parseFloat(xUtizeiSYokuzaiSum_T) +  parseFloat(xHikazeiSyokuzaiSum_T)
	//表示
	$("#SumGoldIn_Tenpo_Isan").text(cfChgNumToStr(xDenpyoGoukeiIn_T,1));
	
	//【伝票合計金額(税抜)】⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut_T =  parseFloat(xSotozeiSyokuzaiSum_T) +  parseFloat(xUtizeiSYokuzaiSum_T) -  parseFloat(xUtizeiSyouhizei_T) +  parseFloat(xHikazeiSyokuzaiSum_T)
	//表示
	$("#SumGoldOut_Tenpo_Isan").text(cfChgNumToStr(xDenpyoGoukeiOut_T,1));
	
	//--------------------------------------------------------------------------------------------------------------
	
	 //▼【[店舗]伝票合計金額(税込)(税抜)・[店舗]外税消費税金額】差異判断
	 if($("#SumGoldIn_Isan").text() != $("#SumGoldIn").text()){
	   	 $("#SumGoldIn_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldIn_Isan").css("color", "");
	 }
	    
	 if($("#SumGoldOut_Isan").text() != $("#SumGoldOut").text()){
	   	$("#SumGoldOut_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldOut_Isan").css("color", "");
	 }
	 
	 if($("#SumGoldZei1_Isan").text() != $("#SumGoldZei1").text()){
	   	$("#SumGoldZei1_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldZei1_Isan").css("color", "");
	 }
	 
	 if($("#SumGoldIn_Tenpo_Isan").text() != $("#SumGoldIn_Tenpo").text()){
	   	$("#SumGoldIn_Tenpo_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldIn_Tenpo_Isan").css("color", "");
	 }
	 
	 if($("#SumGoldOut_Tenpo_Isan").text() != $("#SumGoldOut_Tenpo").text()){
	   	$("#SumGoldOut_Tenpo_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldOut_Tenpo_Isan").css("color", "");
	 }
	 
	 if($("#SumGoldZei1_Tenpo_Isan").text() != $("#SumGoldZei1_Tenpo").text()){
	   	$("#SumGoldZei1_Tenpo_Isan").css("color", "red");
	 }else{
	 	$("#SumGoldZei1_Tenpo_Isan").css("color", "");
	 }
}
<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
function asPreview() {
    
    var xDataMap = {};
   
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    xDataMap["strPdfType"] = "tsr140";
    xDataMap["hidDenpyoNum"] = $("#hidcurDenpyoNo").val();

asDebugShowMap(xDataMap, "asPreview")
<%' Ajax実行 '%>
csAspitAjaxJSON({
    name       : "asPreview"
    ,url        : "../tsr140/kensakuAjax_preview.asp"
    ,data       : xDataMap
    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
    ,success    : function(json, textStatus, jqXHR) { // 正常系処理
        switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tsr140/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
                break;
            default:
                <%' エラー '%>
                afShowMessage(json.strResultMessage);
                break;
        }
    }
    ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
        // ajaxエラー
        afShowMessage("<%= MSG_ERR057%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
        $("#divMeisai").html(responseText);
        $("#divMeisai").show();
        <%End If%>
    }
    ,complete   : function(jqXHR, textStatus) { // 共通後処理
        <%' ajaxWait画面非表示化 '%>
        afAjaxWaitHide();
        $("#idCommonMessageBlock").show();
        $("#imgNouhinmeisaiOut").css("display","none");
    }
});

    
}

<%
'************************************************************************
'*	JS関数名    : afGetUsingDay
'*	機能概要    : 使用日の取得
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 18. 6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function afGetUsingDay() {

    if ($("#idUsingYear").val() == ""){
        // 使用日隠し項目セット
        $("input[name=hidUsingDay]").val("");
    }else{
        // 使用日隠し項目セット
        $("input[name=hidUsingDay]").val($("#idUsingYear").val() + "/" + $("#idUsingMonth").val() + "/" + $("#idUsingDay").val());
    }
    
    return true;
}
<%
'************************************************************************
'*	JS関数名    : afGetUsingDayYoubi
'*	機能概要    : 使用日の曜日取得
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 18. 6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function afGetUsingDayYoubi() {

    // 使用日の曜日取得
    cfSetWeekdayName_ById("idUsingYear","idUsingMonth","idUsingDay","idUsingYoubi");
    
    return true;
}
<%
'************************************************************************
'*	JS関数名    : afGetUsingDayYoubi2
'*	機能概要    : 使用日の曜日取得(ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ用)
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 18. 6.15 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function afGetUsingDayYoubi2() {
    cfSetWeekdayName_ById("idUsingYear","idUsingMonth","idUsingDay","idUsingDayYoubi2");
    return true;
}


<%'▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ専用▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<%
'************************************************************************
'*	JS関数名    : asCheckInput_LayerOpen_Tablet
'*	機能概要    : 検索条件入力部の入力チェック(伝票情報反映押下時[Tablet])
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 18.9.11 【保守対応】部門セレクトボックスの読込失敗時、確定できないよう制御を追加（help-3091） by tamura
'************************************************************************
%>
function asCheckInput_LayerOpen_Tablet(){

	//---------------------------------------------------
	// ヘッダー部
	//---------------------------------------------------

	/*伝票登録、返品登録(新規)時***************************/
	<%
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>

		//-【店舗名】-----------------------------------------
		if ($("#idTenpoSelector").val()=="0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "店舗")%>');
			$("#idTenpoSelector").focus();
			return false;
		}
		
		//-【部門コード】-----------------------------------------
		if($("#idBumonSelector").val() == null){
		    alert("部門リストが読み込まれていないため、確定できません。");
		    $("#idBumonSelector").focus();
		    return false;
		}
		if($("#idBumonSelector").children().length != 1 && $("#idBumonSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "部門")%>');
			$("#idBumonSelector").focus();
			return false;
		}
		
		//-【仕入先コード】-----------------------------------------
		if($("#idShiiresakiSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "仕入先")%>');
			$("#idShiiresakiSelector").focus();
			return false;
		}
		
		//-【科目コード】-----------------------------------------
		if($("#idKamokuSelector option:selected" ).val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "科目")%>');
			$("#idKamokuSelector").focus();
			return false;
		}
		
		//-【備考】-----------------------------------------
		if($(".desiplay_biko").css("display") == "table-cell"){
			//名称SQLチェック
			cfValidateSQL_ById("txtBikou");
		
			//桁数チェック
			if (cfValidateLength_ById("txtBikou",100)==false){return false;}
		}

	//-【元伝票番号】-----------------------------------------
		//数値チェック
		if (cfValidateIsCode_ById("selDenpyomoto",1)==false){return false;}
		if (cfValidateHankakuLength_ById("selDenpyomoto",8)==false){return false;}
	//-【仕入日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idShiireYear","idShiireMonth","idShiireDay")) {return false;}
		
	//-【精算仕入日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idSeisanYear","idSeisanMonth","idSeisanDay")) {return false;}
		
	<%End If %>
	/*伝票訂正、返品伝票登録、差分伝票登録時****************/
	<%
	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then %>
	//-【精算仕入日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idSeisanYear","idSeisanMonth","idSeisanDay")) {return false;}
	<%End If %>
	
    //-【使用日】-----------------------------------------	            
	if($("#hidUsingDateFlg").val() == 2){			    
		//必須チェック
		if($("#idUsingYear").val() == "" || $("#idUsingMonth").val() == ""  || $("#idUsingDay").val() == "" ){
		    alert("使用日を入力してください。");
		    $("#idUsingYear").focus();
		    return false;
		}
	}               
    if($("#hidUsingDateFlg").val() != 0){			    			    
        if( $("#idUsingYear").val() != "" || $("#idUsingMonth").val() != ""  || $("#idUsingDay").val() != "" ){
            //日付の妥当性チェック
            if (!cfValidateIsDate_ById("idUsingYear","idUsingMonth","idUsingDay")) {return false;}
            //仕入日以降の設定かチェック
            if(!cfValidateDateCompare_ByVal($("#idShiireYear").val(),$("#idShiireMonth").val(),$("#idShiireDay").val(),
                                            $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                ){
                alert("使用日には仕入日以降を設定してください。");
                $("#idUsingYear").focus();
                return false;
            }
        }
    }

	return true;
}

<%
'************************************************************************
'*	JS関数名    : ajOnReturn
'*	機能概要    : 伝票情報反映
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'*  　　　　　　: Rev 18. 6.15     No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function ajOnReturn() {
	
	//消費税ラベル表示判断
	afChangeSyouhizeiLabel()
	afGetShiirebiYoubi2();
	afGetSeisanShiirebiYoubi2();
	afGetUsingDayYoubi2();
	
	cfSlidePage("divDenpyoInfoInput", "divDenpyoInfoDisplay", "right");
	
	<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
	  '新規登録時%> 
	
		//▼伝票反映
		$("#txtDenpyoNo").text("*");                                                   //伝票番号
		$("#htxtMotoDenpyoNo").text($("#selDenpyomoto").val());                        //元伝票番号
		$("#htxtDenpyoKbn").text($("#selDenKubun option:selected").text());            //伝票区分
		$("#htxtShiharaiKbn").text($("#selKubun option:selected").text());             //支払区分
		$("#htxtShiireDate").text($("#idShiireYear").val() + "/" + $("#idShiireMonth").val() + "/" + $("#idShiireDay").val());  	//仕入日
		$("#htxtSeisanDate").text($("#idSeisanYear").val() + "/" + $("#idSeisanMonth").val() + "/" + $("#idSeisanDay").val());      //精算仕入日
		$("#hidSeisanShiireDate").val($("#idSeisanYear").val() + "/" + $("#idSeisanMonth").val() + "/" + $("#idSeisanDay").val());
		if ($("#idUsingYear").val() != "" ) {
		    $("#htxtUsingDate").text($("#idUsingYear").val() + "/" + $("#idUsingMonth").val() + "/" + $("#idUsingDay").val());  //使用日
		} else {
            $("#htxtUsingDate").text("");
		}
		$("#htxtTenpo").text($("#idTenpoSelector option:selected").text());             //店舗名
		$("#htxtBumon").text($("#idBumonSelector option:selected").text());            	//部門名
		$("#htxtShiiresaki").text($("#idShiiresakiSelector option:selected").text());   //仕入先名
		$("#htxtKamoku").text($("#idKamokuSelector option:selected").text());           //科目名
		$("#htxtBiko").text($("#txtBikou").val());                                      //備考
		
	<%Else%>
		$("#htxtSeisanDate").text($("#idSeisanYear").val() + "/" + $("#idSeisanMonth").val() + "/" + $("#idSeisanDay").val());     //精算仕入日
	    $("#hidSeisanShiireDate").val($("#idSeisanYear").val() + "/" + $("#idSeisanMonth").val() + "/" + $("#idSeisanDay").val());
	    if ($("#idUsingYear").val() != "" ) {
	        $("#htxtUsingDate").text($("#idUsingYear").val() + "/" + $("#idUsingMonth").val() + "/" + $("#idUsingDay").val());  //使用日
	    } else {
	        $("#htxtUsingDate").text("");
	    }
		$("#htxtKamoku").text($("#idKamokuSelector option:selected").text());  //科目名
		$("#htxtBiko").text($("#txtBikou").val());                             //備考
		
	<%End If%>
	$("#divReturnBtn1").css("display", "none");	             //伝票反映ボタン
	$("table[name=imgCmdKakutei]").css("display", "block");	 //確定ボタン
	$(".tablet_command").css("width", "98%");
}

//--------------------------------------------------
// ｶﾚﾝﾀﾞｰ・店舗検索ﾚｲﾔｰ表示位置ｾｯﾄ
//--------------------------------------------------
function asSetLayerScroll(vObjectId){
	var jheight
	jheight = $(window).scrollTop();
	jwidth = $(window).scrollLeft();
	$("html,body").animate({ scrollTop: jheight }, "slow");
	$("#" + vObjectId).css("top", jheight + 30);
}

/************************************************************************
  関数名	: function asAddRow()
  機能概要	: 食材検索画面（明細行追加画面）へ遷移
  引数		: 
  備考		:
  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************/

function asAddRow() {
	cfSlidePage("divDisplayAll", "divSearchPage_Syokuzai", "left");
	return;
}

/************************************************************************
  関数名	: function asChangeConditions()
  機能概要	: 伝票情報編集画面へ遷移
  引数		: 
  備考		:
  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************/
function asChangeConditions() {
	cfSlidePage("divDenpyoInfoDisplay", "divDenpyoInfoInput", "left");
	$("table[name=imgCmdKakutei]").css("display","none");
	$(".tablet_command").css("width", "500px");
	//確定ボタン・コメント表示制御
	afKakutei_Comment();

	return;
}

/************************************************************************
  関数名	: function toggleDenInfo()
  機能概要	: 「さらに確認する」および「閉じる」押下時の処理
  引数		: 
  備考		:
  更新履歴	: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************/
function toggleDenInfo() {
	$(".cell_DenpyoInfo_Toggle").toggle();
	$("#fontDenInfoToggle1").toggle();
	$("#fontDenInfoToggle2").toggle();
	if ($("input[name=hidBikoKbn]").val() == "0") {
		$(".desiplay_biko").css("display", "none");
		$(".desiplay_biko_shiire").toggle("display", "none");
	}
}
<%'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲%>

//-->
</script>
<%
End Sub
%>

