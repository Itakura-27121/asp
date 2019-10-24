<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14. 8. 1 画面遷移前確認ﾒｯｾｰｼﾞ追加・返品伝票数量ﾏｲﾅｽ入力ﾁｪｯｸ追加 by安田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'*              : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
'*              : Rev 18.6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	Call cfTextFormatNumber
	Call cfTextChgNumToStr
	Call cfFmtPoint
	Call csRoundNumber
	
  	'--------------------------------------------------
	'* 伝票登録
	'--------------------------------------------------
	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then 

		'企業セレクトを使用
    	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
    	'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
    	'仕入先配送パターンセレクトボックスを利用
		Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelector", apblnConst_DebugMode)
		'科目セレクトボックスを利用
		Call csIncludeKamokuSelectHeader_Shiiresaki("idKamokuSelector", apblnConst_DebugMode)
    	'企業検索レイヤーを利用
    	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
    	'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
		'部門セレクトボックスを利用
		Call csIncludeBumonSelectHeader_Shiiresaki("idBumonSelector", apblnConst_DebugMode)

	'--------------------------------------------------
	'* 伝票訂正
	'--------------------------------------------------
	Else
		'企業セレクトを使用
    	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
    	'仕入先配送パターンセレクトボックスを利用
		Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelector", apblnConst_DebugMode)
		'科目セレクトボックスを利用
		Call csIncludeKamokuSelectHeader_Shiiresaki("idKamokuSelector", apblnConst_DebugMode)

	End If
	
	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
		'大分類セレクトボックスを利用
		Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)
		'中分類セレクトボックスを利用
		Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChuBunruiSelector", apblnConst_DebugMode)
		'仕入先配送パターンセレクトボックスを利用
		Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idShiiresakiHaisouPatternSelectorLayer", apblnConst_DebugMode)
		Call asCreateJavascriptHtml_Layer2()	
	End If
%>

<script type="text/javascript">
<!--
var apPublishParameter;
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	<%'ParameterObj取得 %>
	apPublishParameter = cfCreateParameterObj("frmPublish");
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			//===================================================
			// コマンドボタン
			//===================================================
			case "imgCmdKakutei":	// 『確定』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
			    //更新のための使用日保持
			    //【使用日がNULL時に更新用の値が未設定となるケースがあるためここで取得】
				afGetUsingDay();

				// 入力検索条件をチェック
				if (asCheckInput_Hedder() == false) {break;};
				if (asCheckInput_Meisai() == false) {break;};
				asDelCheck();
				//更新チェック
				if (!confirm("更新します、よろしいですか？")){break;}
				if($("input[name=hidNouhinDay]").val() != $("input[name=hidUriageDay]").val()){
						if (!confirm("<%=apUriageDayLbl%>と<%=apNouhinDayLbl%>が異なりますがよろしいですか？")){break;}}
					if($("input[name=hidGenSyouhizei]").val() != $("input[name=hidSetSyouhizei]").val()){
					    if (!confirm("消費税率が" + $("input[name=hidSetSyouhizei]").val() + "%に設定されていますがよろしいですか？")){break;}	}
				
			    //確定処理
				afKakutei();
				break;
				
			case "imgCmdHenpinTouroku":	// 『返品伝票登録』（コマンド）
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
				
				if($("input[name=hidDataPhase]").val() == <%= CON_DATA_NONE%>){
					if ($("input[name=hidDispPhase]").val() == <% = CON_PHASE_NEWLIST %>) {
						$("input[name=hidPhase]").val("<% = CON_PHASE_NEWHENLIST %>");
					}else if ($("input[name=hidDispPhase]").val() == <% = CON_PHASE_MINEWLIST %>) {
						$("input[name=hidPhase]").val("<% = CON_PHASE_MINEWHENLIST %>");
					}else{
						$("input[name=hidPhase]").val("<% = CON_PHASE_NEWHEN %>");
					}
					$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val()); //コマンドボタン戻る/閉じる制御
				}else{
					$("input[name=hidPhase]").val("<% = CON_PHASE_HENPIN %>");
					$("input[name=hidDataPhase]").val(<% = agDataPhase %>);
					$("input[name=hidKigyoCD]").val(<%= aplngSentakuKigyoCD%>);
					$("input[name=hidDenpyoNo]").val(<%= aplngDenpyouBangou%>);
					$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val()); //コマンドボタン戻る/閉じる制御
				}
				frmReload.submit();
				break;
			case "imgCmdUriageTouroku":	// 『売上伝票登録』（コマンド）
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
			
				if ($("input[name=hidDispPhase]").val() == <% = CON_PHASE_NEWHENLIST %>) {
					$("input[name=hidPhase]").val("<% = CON_PHASE_NEWLIST %>");
				}else if ($("input[name=hidDispPhase]").val() == <% = CON_PHASE_MINEWHENLIST %>) {
					$("input[name=hidPhase]").val("<% = CON_PHASE_MINEWLIST %>");
				}else{
					$("input[name=hidPhase]").val("<% = CON_PHASE_NEW %>");
				}
				frmReload.submit();
				break;
			case "imgCmdSabunTouroku":	// 『差分伝票登録』（コマンド）
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
				
				$("input[name=hidPhase]").val("<% = CON_PHASE_SABUN %>");		//画面フェーズ
				$("input[name=hidDataPhase]").val(<% = agDataPhase %>);			//データフェーズ
				$("input[name=hidKigyoCD]").val(<%= aplngSentakuKigyoCD%>);		//企業CD
				$("input[name=hidDenpyoNo]").val(<%= aplngDenpyouBangou%>);		//伝票番号
				$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val()); 						//コマンドボタン戻る/閉じる制御
				frmReload.submit();
				break;
			case "imgCmdSyukkaItiran":	// 『出荷伝票一覧』（コマンド）
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
   				
				$("#formsubmit").attr("action","../../tj_order/tjf050/default.asp");
				formsubmit.submit();
				break;
			
			case "imgCmdMisyukkaItiran":	// 『未出荷一覧』（コマンド）
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
				
				$("#formsubmit").attr("action","../../tj_order/tjf040/default.asp");
				formsubmit.submit();
				break;
			
			case "imgCmdBack":	// 『戻る』
				//画面遷移前検索部チェック
   				if (!asCheckInput_ScreenTransition()){break;}
   				
			    <%If agDispPhase = CON_PHASE_MINEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Then%>
					$("#formsubmit").attr("action","../../tj_order/tjf040/default.asp");
				<%Else%>
					$("#formsubmit").attr("action","../../tj_order/tjf050/default.asp");
				<%End If%>
				formsubmit.submit();
				break;
				
			//===================================================
			// 更新後出力ボタン
			//===================================================
			case "imgSyuusei":	// 『修正を行う』
				$("input[name=hidPhase]").val("<% = CON_PHASE_NOMAL %>");					//画面フェーズ
				$("input[name=hidKigyoCD]").val($("input[name=hidKigyoCD]").val());			//企業CD
				$("input[name=hidDenpyoNo]").val($("input[name=hidcurDenpyoNo]").val());	//企業伝票番号
				$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val()); 	//コマンドボタン戻る/閉じる制御
				frmReload.submit();
				break;
			case "imgNouhinmeisaiOut":	// 『納品明細書を出力する』
				$("#hidDenpyoNumber").val($("input[name=hidcurDenpyoNo]").val());	//企業伝票番号
				$("#hidKigyoCD").val($("input[name=hidKigyoCD]").val());			//企業CD
				$("#hidFcOwnerKigyo").val("0");										//FCオーナー企業名優先
				$("#hidOutputInfo_Gyosha").val("0");								//業者情報
				$("#hidOutput_HaisouPattern").val("0");								//配送ﾊﾟﾀｰﾝを出力する
				asTestPublish_TJR080();
				break;
				
			case "imgNewTouroku":	// 『続けて新規伝票登録を行う』
				if($("input[name=hidDenKbn]").val() == "1"){
					$("input[name=hidPhase]").val("<% = CON_PHASE_NEWHENLIST %>");
				}else{
					$("input[name=hidPhase]").val("<% = CON_PHASE_UPDNEW %>")
				}
				$("input[name=hidShiharaiKbn]").val($("input[name=hidShiharaiKbn]").val());    	    //入金区分
				$("input[name=apstrUriageDay]").val($("input[name=apstrUriageDay]").val());	        //売上日
				$("input[name=apstrNouhinDay]").val($("input[name=apstrNouhinDay]").val());         //納品日
				$("input[name=hidPikkingDay]").val($("input[name=hidPikkingDay]").val());	        //ﾋﾟｯｷﾝｸﾞ日
				$("input[name=hidUsingDay]").val($("input[name=hidUsingDay]").val());	            //使用日
				$("input[name=hidKigyoCD]").val($("input[name=hidKigyoCD]").val());	    	        //企業CD
				$("input[name=hidTenpoCD]").val($("input[name=hidTenpoCD]").val());	                //店舗CD
				$("input[name=hidKamokuCD]").val($("input[name=hidKamokuCD]").val());               //科目CD
				$("input[name=hidBumonCD]").val($("input[name=hidBumonCD]").val());			        //部門CD
				$("input[name=hidHaisouPatternCD]").val($("input[name=hidHaisouPatternCD]").val());	//配送ﾊﾟﾀｰﾝCD
				$("input[name=hidSetSyouhizei]").val($("input[name=hidSetSyouhizei]").val());		//消費税率
				$("input[name=hidDenKbn]").val($("input[name=hidDenKbn]").val());		            //伝票区分
				$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val());             //コマンドボタン戻る/閉じる制御
				$("input[name=hidKakuteiEndFlg]").val("1")								             //登録更新後Flg
				
				frmReload.submit();
				break;
			case "imgReturnItiran":	// 『一覧に戻る』
				<%If agDispPhase = CON_PHASE_MINEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Then%>
					$("#formsubmit").attr("action","../../tj_order/tjf040/default.asp");
				<%Else%>
					$("#formsubmit").attr("action","../../tj_order/tjf050/default.asp");
				<%End If%>
				formsubmit.submit();
				break;
				
			//===================================================
			// イベントボタン
			//===================================================
			case "imgDenpyoSyokuzaiTuika":	// 『追加食材選択』（ボタン）
				// 入力検索条件をチェック
				if (asCheckInput_TuikaSyokuzai() == false) {break;};
				
				// 検索実行
				asOpenPopupSyokuzaiKensakuLayer();
				break;
				
			case "imgDenpyoTorikeshi":   //『伝票取消』ボタン
				//確認メッセージ
				if (!confirm("数量に0が設定されますが、よろしいですか？")){break;}
				
				//伝票取消処理
				asDenpyoTorikeshi();
				break;
			
			case "imgIsanInfomation":	// 『違算情報表示』（ボタン）
				asIsanInfomationDisplay(1);
				break;
			
			case "imgIsanInfomation_DispNon":	// 『違算情報非表示』（ボタン）
				asIsanInfomationDisplay(0);
				break;
				
			case "imgIsanKesikomi":   //『違算消込』ボタン（PC）
					//確認メッセージ
					if($("input[name=hidTenpoInfoFlg]").val() == "1"){
						if (!confirm("売上日、出荷数量、単価、店舗単価に\n企業情報が設定されますが、よろしいですか？")){break;}
					}else{
						if (!confirm("売上日、出荷数量、単価に\n企業情報が設定されますが、よろしいですか？")){break;}
					}
					
					//違算消込処理
					asIsanKeshikomi();
					$("input[name=hidIsanKeshiFlg]").val("1");
					break;
			
			case "imgIsanKesikomi_tab":   //『違算消込』ボタン（ﾀﾌﾞﾚｯﾄ、スマートフォン）
			
					//確認メッセージ
					if($("input[name=hidTenpoInfoFlg]").val() == "1"){
						if (!confirm("売上日、出荷数量、単価、店舗単価に\n企業情報が設定されますが、よろしいですか？")){break;}
					}else{
						if (!confirm("売上日、出荷数量、単価に\n企業情報が設定されますが、よろしいですか？")){break;}
					}
					if($("input[name=hidPhase]").val() == "<% = CON_PHASE_NOMAL %>"){
						$("input[name=hidPhase]").val("<%= CON_PHASE_ISAN%>");               //画面フェーズ
					}else{
						$("input[name=hidPhase]").val("<%= CON_PHASE_ISAN_MI%>");            //画面フェーズ
					}
					$("input[name=hidDenpyoNo]").val($("input[name=hidDenpyoNo]").val());   //伝票番号
					$("input[name=hidStartMode]").val($("input[name=hidStartMode]").val()); //コマンドボタン戻る/閉じる制御
					frmReload.submit();
					break;

			case "imgMTankaHanei":   //『ﾏｽﾀ単価反映』ボタン
					//確認メッセージ
					if (!confirm("現在の明細にマスタ単価を反映します。よろしいですか？")){break;}
					
					//ﾏｽﾀ単価反映処理
					asMasutaTankaHanei();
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
					
					if($("input[name=hidMeisaiKoushin]").eq(xIdx).val() != "9"){
						if (!confirm("明細行を削除します。よろしいですか？")){break;}
						//最終行に行追加処理
						asMeisaiSakujo(xIdx);
					}
					break;
		    case "imgCmdConfirm": // 『設定状況確認』（ボタン）
					asPopupFunction("TMFK20");
					break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	}).css("cursor","pointer");
	
    //--------------------------------
	// コマンドボタンの表示制御
	//--------------------------------
	<% If agDispPhase = CON_PHASE_NOMAL Or agDispPhase = CON_PHASE_MISYUKKA Then %>
    	$("img[name=imgCmdConfirm]").css("display", "block");
	<% End If %>	

	<%'▼出荷確定一覧
	'新規登録(出荷確定一覧、ﾒﾆｭｰ)から遷移
	If  agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_NEW Or agDispPhase = CON_PHASE_NEWHEN Then%>
		if ($("input[name=hidStartMode]").val() != "2"){
			$("img[name=imgCmdSyukkaItiran]").css("display", "block");
		}
	<%End If%>
	
	<%'▼未出荷一覧
	'新規登録(未出荷一覧)から遷移
	If agDispPhase = CON_PHASE_MINEWLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>
		if ($("input[name=hidStartMode]").val() != "2"){
			$("img[name=imgCmdMisyukkaItiran]").css("display", "block");
		}
	<%End If%>
	
	<%'戻る
	'新規登録(出荷確定一覧、未出荷一覧)から遷移
	If agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>;
		$("#imgCmdBack").css("display", "block");
	<%End If%>
	
	<%'▼売上伝票登録
	If agDispPhase = CON_PHASE_NEWHEN Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>
		$("img[name=imgCmdUriageTouroku]").css("display", "block");
	<%End If%>
		
	<%'▼差分伝票登録
	'伝票訂正時(一覧の伝票番号ｸﾘｯｸ、売掛照合)
	If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
		If apSubHenFlg Then
		'*使用可----------------------------------
			If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
				//[PC端末]---------------------
				$("img[name=imgCmdSabunTouroku]").css("display", "block");
				$("img[name=imgCmdHenpinTouroku]").css("display", "block")
				$("#lblSabunTouroku_Setumei").css("display", "block");
				$("#lblHenpinTouroku_Setumei").css("display", "block");
			<%Else%>
		     	//[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]------------
			 	$("table[name=imgCmdSabunTouroku]").addClass("tblSubmitBtn img_button");
			 	$("table[name=imgCmdHenpinTouroku]").addClass("tblSubmitBtn img_button");
		     <%End If
		    Else
		    '*使用不可----------------------------------%>
		    	//[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]------------
		 		$("table[name=imgCmdSabunTouroku]").addClass("tblBtnDisable");
		 		$("table[name=imgCmdHenpinTouroku]").addClass("tblBtnDisable");
		<%End If%>
	<%Else
	'*使用不可----------------------------------
		If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then%>
	    	//[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]------------
		 	$("table[name=imgCmdSabunTouroku]").addClass("tblBtnDisable");
		 	$("table[name=imgCmdHenpinTouroku]").addClass("tblBtnDisable");
	     <%End If%>
	<%End If%>
	
	<%'▼返品伝票登録
	'伝票訂正時(一覧の伝票番号ｸﾘｯｸ、売掛照合) Or 新規伝票(売上伝票時)
	If agDispPhase = CON_PHASE_NEW Or agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_MINEWLIST Then%>
		$("img[name=imgCmdHenpinTouroku]").css("display", "block");
		$("#lblHenpinTouroku_Setumei").css("display", "block");
	<%End If%>
	
	<%'▼確定
	'伝票訂正時(確定)
	If apKakuteiFlg Then%>
		<%If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then			
		'▼【ﾀﾌﾞﾚｯﾄ端末】【ｽﾏｰﾄﾌｫﾝ端末】%>
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
				$("#divReturnBtn1").css("display", "block");
			<%Else%>
				$("table[name=imgCmdKakutei]").css("display", "block");
			<%End If%>
		<%Else
		'▼【PC】%>
			$("img[name=imgCmdKakutei]").css("display", "block");
		<%End If%>
	<%End If%>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//--------------------------------
	// ボタン表示制御
	//--------------------------------
	
<%	'▼【違算消込】ボタン制御
	If apIsanKeshikomiFlg  And apintDefault_DisplayFlag = CON_MODE_TEISEI Then
	'*使用可----------------------------------
		If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	     //-[PC端末]
	     	$(".isan_display").css("display", "block");
	     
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
	If Not(apDenTorikeshiFlg)  Or apintDefault_DisplayFlag <> CON_MODE_TEISEI Then 
	'*使用不可----------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //-[PC端末]
		 	$("#imgDenpyoTorikeshi").css("display", "none");
		 	$("#lblDenpyoTorikeshi_Setumei").css("display", "none");
	 	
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
	     <%Else%>
	    //-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		     $("table[name=imgDenpyoTorikeshi]").addClass("tblSubmitBtn img_button");
		<%End If%>
	<%End If%>
	
	<%'▼【ﾏｽﾀ単価反映】ボタン制御
	If Not(apAllTeiseiFlg) Or apintDefault_DisplayFlag <> CON_MODE_TEISEI Then 
	'*使用不可----------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //-[PC端末]
		 	$("img[name=imgMTankaHanei]").css("display", "none");
 			$("#lblMTanka_Setumei").css("display", "none");
	 	<%Else%>
	 	//-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
		 	$("table[name=imgMTankaHanei]").addClass("tblBtnDisable");
	 	<%End If%>
	<%Else
	'*使用可----------------------------------%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	 	//-[PC端末]
		     $("img[name=imgMTankaHanei]").css("display", "block");
		     $("#lblMTanka_Setumei").css("display", "block");
	     <%Else%>
	    //-[ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ]
	    	$("table[name=imgMTankaHanei]").css("display", "block");
		     $("table[name=imgMTankaHanei]").addClass("tblSubmitBtn img_button");
		<%End If%>
	<%End If%>
	
	
	/*▼【初期処理】********************************************/
	//消費税ラベル判断
	afChangeSyouhizeiLabel();
	//曜日取得
	afGetNouhinbiYoubi_Syoki("idNouhinbiYoubi");
	afGetUriagebiYoubi_Syoki("idUriagebiYoubi");
	afGetPikkingbiYoubi_Syoki("idPikkingbiYoubi");
	afGetUsingDayYoubi_Syoki("idUsingYoubi");
	
	//メッセージ表示
	<%If apstrComment <> "" Then%>
		afShowComment("<%= apstrComment%>");
	<%End If%>

	<%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
		'If aparrHedderData(CON_HEDDER_USE_STARTDAY, 0) <= aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0) Then%>
			afAllKingakuKeisan(); 		//伝票すべての金額を再計算
			afAllIsanKingakuKeisan();	//違算伝票の金額を再計算
	<%	'End If
	End If%>
	
	/*▲【初期処理】********************************************/
	/*▼【ヘッダー部イベント処理】******************************/
	
	//【企業セレクト】変更
	$("#idKigyoSelector").change(function() {
	   
		<%If Not(apAllTeiseiFlg) Then %>return;<%End If%>
			//隠し項目に値をセット
			$("input[name=hidKigyoCD]").val($("#idKigyoSelector option:selected").val());
		
	        //ソフメリ項目表示/使用日制御判定
		    afMeisaiChange_SoftoMerit(); 
			
			//確定・コメント表示判定
		    afKakutei_Comment();
			
			if($("input[name=hidChangeCancel]").val() == "1"){
				ag_idTenpoSelector_KigyoCD = $("input[name=hidKigyoCD]").val()
				ag_idTenpoSelector_SetValue = $("input[name=hidLastTenpoCD]").val()
				ag_idTenpoSelector_InitFlag = true;
				cfLoadSelect_idTenpoSelector();
				
				ag_idKamokuSelector_SetValue = $("input[name=hidLastKamokuCD]").val()
				ag_idKamokuSelector_InitFlag = true;
				cfLoadSelect_idKamokuSelector();
				
				ag_idShiiresakiHaisouPatternSelector_SetValue = $("input[name=hidLastHaisouCD]").val()
				ag_idShiiresakiHaisouPatternSelector_InitFlag = true;
				cfLoadSelect_idShiiresakiHaisouPatternSelector();
				
			}
	        //科目Disabled判定
			//afKamokuDisabledCheck();
	})
		
	//【店舗セレクト】変更
	$("#idTenpoSelector").change(function() {
		$("input[name=hidTenpoCD]").val($("#idTenpoSelector option:selected").val());
		var text = afMeisaiDeleteCheck()
	    switch (text) {
	        case 1:
	        //通常
	        
				//隠し項目に値をセット
				$("input[name=hidLastTenpoCD]").val($("#idTenpoSelector option:selected").val());
				$("input[name=hidLastKigyoCD]").val($("#idKigyoSelector option:selected").val());
				
				//店舗伝票表示判定
				afMeisaiChange_FCKubunJudg();
				break;
			case 2:
			//「明細削除confirm」キャンセル
				$("input[name=hidChangeCancel]").val("1");
										
				ag_idKigyoSelector_SetValue = $("input[name=hidLastKigyoCD]").val()
				ag_idKigyoSelector_InitFlag = true;
				
				ag_idTenpoSelector_KigyoCD = $("input[name=hidKigyoCD]").val()
				ag_idTenpoSelector_SetValue = $("input[name=hidLastTenpoCD]").val()
				ag_idTenpoSelector_InitFlag = true;
				
				cfLoadSelect_idKigyoSelector();
				break;
			case 3:
			//「明細削除confirm」キャンセル(２回目)
				$("input[name=hidTenpoCD]").val($("input[name=hidLastTenpoCD]").val());
				
				ag_idBumonSelector_SetValue = $("input[name=hidLastBumonCD]").val()
				ag_idBumonSelector_InitFlag = true;
				cfLoadSelect_idBumonSelector();
				
				//店舗伝票表示判定
				afMeisaiChange_FCKubunJudg();
				break;
			}
	})
	
	//【部門セレクト】変更
	$("#idBumonSelector").change(function() {
		//隠し項目に値をセット
		$("input[name=hidBumonCD]").val($("#idBumonSelector option:selected").val());
		if($("input[name=hidTenpoCD]").val() == $("input[name=hidLastTenpoCD]").val()){
			$("input[name=hidLastBumonCD]").val($("#idBumonSelector option:selected").val());
		}
	})
	
	//【科目セレクト】変更
	$("#idKamokuSelector").change(function() {
		//隠し項目に値をセット
		$("input[name=hidKamokuCD]").val($("#idKamokuSelector option:selected").val());
		if($("input[name=hidKigyoCD]").val() == $("input[name=hidLastKigyoCD]").val()){
			$("input[name=hidLastKamokuCD]").val($("#idKamokuSelector option:selected").val());
		}
	})
	
	//【配送ﾊﾟﾀｰﾝ】変更
	$("#idShiiresakiHaisouPatternSelector").change(function() {
		//隠し項目に値をセット
		$("input[name=hidHaisouPatternCD]").val($("#idShiiresakiHaisouPatternSelector option:selected").val());
		if($("input[name=hidKigyoCD]").val() == $("input[name=hidLastKigyoCD]").val()){
			$("input[name=hidLastHaisouCD]").val($("#idShiiresakiHaisouPatternSelector option:selected").val());
		}
	})
	
	//▼【消費税率】変更
	$("input[name=rdoSyouhiRate]").change(function() {

		if($("input[name=rdoSyouhiRate]:checked").val() == $("input[name=hidOldSyouhizei]").val()){
	 		$("input[name=hidSetSyouhizei]").val($("input[name=hidOldSyouhizei]").val());		//旧消費税
	 	}else{
	 		$("input[name=hidSetSyouhizei]").val($("input[name=hidNewSyouhizei]").val());		//新消費税
	    }
	    
	 	//外税消費税(○%)表示
	 	$(".HedderSumGoldZei1").text("(" + $("input[name=hidSetSyouhizei]").val() + "%)");

		afDenpyoKingaku_Saikeisan();		 	//伝票合計金額計算
		afTenpoDenpyoKingaku_Saikeisan();		//店舗合計金額計算
	
	})
	
	//▼【備考】変更
	$("#selBikou").change(function() {
		if( $("#txtBikou").val() != ""){
			if (!confirm("備考欄が上書きされますが、よろしいですか？")){
			$("#selBikou").val($("#idBikouLastTime").val()).trigger("selected");
			return false;}
		}
		$("input[name=hidBikoText]").val("");
		var xBikouNname = $("#selBikou option:selected").val();
		$("#txtBikou").val(xBikouNname);
		$("#idBikouLastTime").val($("#selBikou option:selected").val());
	})
	
	//▼【元企業伝票番号（ﾃｷｽﾄﾎﾞｯｸｽ）】変更
	$("#selDenpyomoto").change(function() {
		$("input[name=hidMotoKigyoDenCD]").val($("#selDenpyomoto").val());
	})
	
	//▼【支払区分】変更
	$("#selKubun").change(function() {
		$("input[name=hidShiharaiKbn]").val($("#selKubun option:selected").val());
	})
	
	//▼【単価表示しない/単価表示する】変更時
	$("input[name=rdoTankaSyusei]").change(function() {
		
		//【単価】ラベル/テキストボックス判断
		afTankaSyuuseiJudge(0);
	})
	
	/*▲【ヘッダー部イベント処理】*******************************/
	/*▼【明細部イベント処理】***********************************/
	//▼【数量】変更時
	$("input[name=txtSyukkaQuantity]").live("blur",function(){
	
		var xIdx //インデックス(押下された行)
       	xIdx = $("input[name=txtSyukkaQuantity]").index(this); //インデックスをセット
		
		//数量format
		if(afSyukkaBlur(xIdx)){
			if(afSyukkaTankaBlur(xIdx)){
				var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(xIdx).val();       //数量
				var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(xIdx).val();          //単価
				
				//【金額】計算
				afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,xIdx);

				if(afTenpoTankaBlur(xIdx)){
					var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(xIdx).val();	   //店舗単価
				}else{
					//【店舗単価】隠し項目・ﾃｷｽﾄﾎﾞｯｸｽにセット
					$("input[name=hidMeisaiTenTanka]").eq(xIdx).val($("input[name=hidNomalTenpoTanka]").eq(xIdx).val());
					$("input[name=txtTenpoTanka]").eq(xIdx).val($("input[name=hidNomalTenpoTanka]").eq(xIdx).val());
					afTenpoTankaBlur(xIdx);
					var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(xIdx).val();	   //店舗単価
				}
				
				if($("input[name=hidMeisaiTenTanka]").eq(xIdx).val()!=""){
					//【店舗金額】計算
					afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,xIdx);
				}
		}}
	})
	
	//▼【単価】変更時
	$("input[name=txtTanka]").live("blur",function(){
	
		var xIdx //インデックス(押下された行)
        xIdx = $("input[name=txtTanka]").index(this); //インデックスをセット
		
		//単価format
		if(afSyukkaTankaBlur(xIdx)){
			if($("input[name=hidSyokuchiKbn]").eq(xIdx).val() == "1"){
				 $("input[name=hidNomalTenpoTanka]").eq(xIdx).val($("input[name=hidMeisaiTanka]").eq(xIdx).val());
			}
			afTenpoTankaHandan(xIdx);
			if(afTenpoTankaBlur(xIdx)){
				//【店舗単価】隠し項目にセット
				var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(xIdx).val();	   //店舗単価
			}else{
				var TenpoTanka		=  "";
			}
			if(afSyukkaBlur(xIdx)){
				
				var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(xIdx).val();       //数量
				var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(xIdx).val();          //単価
				
				//【金額】計算
				afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,xIdx);
				if( $("input[name=hidMeisaiTenTanka]").eq(xIdx).val()!=""){
					//【店舗金額】計算
					afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,xIdx);
				}
		}}
	})
	
	//▼【店舗単価】変更時
	$("input[name=txtTenpoTanka]").live("change",function(){
		var xIdx //インデックス(押下された行)
       xIdx = $("input[name=txtTenpoTanka]").index(this); //インデックスをセット
		
		//店舗単価format
		if(afSyukkaTankaBlur(xIdx)){
			if(afTenpoTankaBlur(xIdx)){
				if(afSyukkaBlur(xIdx)){
					var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(xIdx).val();       //数量
					var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(xIdx).val();          //単価
					var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(xIdx).val();	   //店舗単価
					
					//【店舗金額】計算
					afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,xIdx);
		}}}
	})

    //▼【実施日】カレンダー押下時
    $("img[name=imgJisshiDateCalender]").live("click",function(){
        var xIdx //インデックス(押下された行)
        xIdx = $("img[name=imgJisshiDateCalender]").index(this); //インデックスをセット
		
        csSetCalender($("input[name=hidJisshiDateY]").eq(xIdx).attr("id")
                     ,$("input[name=hidJisshiDateM]").eq(xIdx).attr("id")
                     ,$("input[name=hidJisshiDateD]").eq(xIdx).attr("id")
                     ,'実施日'
                     ,''
                     ,function(){afJisshiDateLabelSet(xIdx);}
                     ,'<%= CLng(left(apstrDateTime,4)) - 1 %>'
                     ,'<%= CLng(left(apstrDateTime,4))%>',350 + (xIdx*10),500);

    })
	/*▲【明細部イベント処理】***********************************/
	/*▼【ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ処理】***********************************/
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		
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
			if($("#selDenKubun option:selected").val() == "1"){	//返品伝票
				$("input[name=hidDenKbn]").val("1");
			}else{		//売上伝票
				$("input[name=hidDenKbn]").val("0");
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
	    	afGetNouhinbiYoubi_Syoki("idNouhinbiYoubi2");
			afGetUriagebiYoubi_Syoki("idUriagebiYoubi2");
			afGetPikkingbiYoubi_Syoki("idPikkingbiYoubi2");
			afGetUsingDayYoubi_Syoki("idUsingYoubi2");
	    <%End If%>
	    
    <%End If%>
    /*▲【ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ処理】***********************************/
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : afJisshiDateLabelSet
'*	機能概要    : 実施日カレンダー決定後のラベル反映処理
'*	引数        : vIdx : カレンダ押下時のインデックス
'*	備考        : 
'*  更新履歴    : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function afJisshiDateLabelSet(vIdx) {
    $("span[name=lblJisshiDate]").eq(vIdx).html($("input[name=hidJisshiDateM]").eq(vIdx).val() + "/" + $("input[name=hidJisshiDateD]").eq(vIdx).val());
}


<%
'************************************************************************
'*	JS関数名    : afRounding
'*	機能概要    : 数値の丸め処理(マイナス考慮)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 7.30 数値丸め処理マイナス対応 by安田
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
'*	JS関数名    : asDelCheck
'*	機能概要    : 食材削除チェック
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>

function asDelCheck(){	
	var alerton = false
	var xMeisaiCount = <% = apintMeisaiCount%>
	//新規伝票(データ無し)以外の場合、食材削除のﾁｪｯｸを行う
    <%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then%>
		for (i=0;i <= xMeisaiCount;i++){
			if (xMeisaiCount==0){
				if ($("input[name=hidDelSyokuzaiFlg]").val()=="1"){alerton=true;}
			}else{
				if ($("input[name=hidDelSyokuzaiFlg]").eq(i).val()=="1"){alerton=true;}}
		}
		if (alerton==true){
			alert("マスタ情報が取得できない食材が存在します。企業様に確認して下さい。");
		}
	<%End If%>
}
<%
'************************************************************************
'*	JS関数名    : asTestPublish_TJR080
'*	機能概要    : 納品明細書表示処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>

function asTestPublish_TJR080() {
    
	<%' 明細Divをクリア・非表示 %>
	$("#divPreview").html("");
	$("#divPreview").hide();
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 %>
	var xDataMap = apPublishParameter.getDataMap();
	asDebugShowMap(xDataMap, "asTestPublish_TJR080")
	$("#divPreview").load
		(  "../tjr080/publish_UriageDenpyo.asp"
		  , xDataMap
		  , function(text, status) {asTestPublish_TJR080_CallBack(text, status);}
		);
}
function asTestPublish_TJR080_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
		switch (text) {
		case "err":
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case "data_none":
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:
			<%' 明細Divを表示 %>
			$("#divPreview").show();
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divPreview").html(text);
		$("#divPreview").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' ajaxWait画面非表示化 %>
	afAjaxWaitHide();

}
<%
'************************************************************************
'*	JS関数名    : afMeisaiDeleteCheck
'*	機能概要    : 明細データチェック
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afMeisaiDeleteCheck() {
	if($("input[name=hidChangeCancel]").val() == "1"){
		$("input[name=hidChangeCancel]").val("0")

		return 3; //キャンセル後
	}
	
	if($("input[name=hidMeisaiKoushin]").eq(0).val() != "9"){
		if(!confirm("伝票詳細情報をクリアします。よろしいですか？")){
			return 2; //明細削除キャンセル
		}else{
			//削除処理
			for(var i = 0 ; i < 6 ; i++){
			if($("input[name=hidMeisaiKoushin]").eq(0).val() == "9"){break;}
				//最終行に行追加処理
				asMeisaiSakujo(0);
			}
		}
	}
	
	return 1; //通常
}
<%
'************************************************************************
'*	JS関数名    : afKakutei
'*	機能概要    : 確定処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 14.10.20 部門が存在する店舗で部門:0登録される不具合対応 by 安田
'*              : Rev 18.6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function afKakutei() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	
	var xMeisaiKigyoSyokuzaiList 	= new Array();		//企業食材CD
	var xMeisaiGyousyaSyokuzaiList 	= new Array();		//業者食材CD
	var xMeisaiJuchuNumList 		= new Array();		//受注数
	var xMeisaiSyukkaNumList		= new Array();		//出荷数量
	var xMeisaiTankaList 			= new Array();		//単価
	var xMeisaiMoneyList 			= new Array();		//金額
	var xMeisaiTenpoTankaList	 	= new Array();		//店舗単価
	var xMeisaiTenpoMoneyList 		= new Array();		//店舗金額
	var xMasterTankaList 			= new Array();		//マスタ単価
	var xMasterMoneyList 			= new Array();		//金額(マスタ単価計算)
	var xMasterTenpoTankaList	 	= new Array();		//マスタ店舗単価
	var xMasterTenpoMoneyList 		= new Array();		//店舗金額(マスタ単価計算)
	var xMeisaiSyokuzaiNameList 	= new Array();		//企業食材名称(エラーメッセージ用)
	var xMeisaiSoubaKbnList			= new Array();		//相場品区分
	var xMeisaiTuikaFlgList	 		= new Array();		//追加ﾌﾗｸﾞ
	var xMeisaiTekiyouCDList 		= new Array();		//摘要CD
	var xMeisaiTekiyouMongonList 	= new Array();		//摘要文言
	var xMeisaiJisshiDate 	        = new Array();		//実施日
	var xMeisaiTeikyoTimeCode 	    = new Array();		//提供時間CD
	var xMeisaiShokusyuName 	    = new Array();		//食種名
	var xMeisaiRyoriName 	        = new Array();		//料理名
	var xMeisaiHattyuSha 	        = new Array();		//発注者
	var xMeisaiSekininSha 	        = new Array();		//責任者
	var xMeisaiGyoNumList 			= new Array();		//行番号
	var xMeisaiSyokuIDList 			= new Array();		//食材ID
	var xMeisaiKowakeRecNumList 	= new Array();		//小分け行番号
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//明細データを文字列としてセット
	for(var i = 0 ; i < 6 ; i++){
		xMeisaiKigyoSyokuzaiList.push($("input[name=hidKigyoSyokuCD]").eq(i).val()); 		//企業食材CD
		xMeisaiSyokuzaiNameList.push($("font[name=fntSyokuzaiaNm]").eq(i).text()); 			//企業食材名称(エラーメッセージ用)
		xMeisaiGyousyaSyokuzaiList.push($("input[name=hidGyosyaSyokuCD]").eq(i).val());  	//業者食材CD
		xMeisaiJuchuNumList.push($("input[name=hidJuchusu]").eq(i).val()); 					//受注(発注)数
		xMeisaiSyukkaNumList.push($("input[name=hidMeisaiSyukkaSu]").eq(i).val()); 			//出荷数量
		xMeisaiTankaList.push($("input[name=hidMeisaiTanka]").eq(i).val()); 				//単価
		xMeisaiMoneyList.push($("input[name=hidMeisaiKingaku]").eq(i).val());				//金額
		xMasterTankaList.push($("input[name=hidNyusyukaYotei_Tanka]").eq(i).val()); 		//マスタ単価
		xMasterMoneyList.push($("input[name=hidNyusyukaYotei_Kingaku]").eq(i).val());		//マスタ金額
		if($("input[name=hidFCKbn]").val() == "1"){
			xMeisaiTenpoTankaList.push($("input[name=hidMeisaiTenTanka]").eq(i).val()); 	//店舗単価
			xMeisaiTenpoMoneyList.push($("input[name=hidMeisaiTenKingaku]").eq(i).val()); 	//店舗金額
			xMasterTenpoTankaList.push($("input[name=hidNyusyukaYotei_TenTanka]").eq(i).val()); 	//マスタ店舗単価
			xMasterTenpoMoneyList.push($("input[name=hidNyusyukaYotei_TenKingaku]").eq(i).val()); 	//店舗金額(マスタ単価計算)
		}else{
			xMeisaiTenpoTankaList.push($("input[name=hidMeisaiTanka]").eq(i).val()); 		//店舗単価(単価)
			xMeisaiTenpoMoneyList.push($("input[name=hidMeisaiKingaku]").eq(i).val()); 		//店舗金額(金額)
			xMasterTenpoTankaList.push($("input[name=hidNyusyukaYotei_Tanka]").eq(i).val()); 	//マスタ店舗単価(マスタ単価)
			xMasterTenpoMoneyList.push($("input[name=hidNyusyukaYotei_Kingaku]").eq(i).val()); 	//マスタ店舗金額(マスタ金額)
		}
		xMeisaiSoubaKbnList.push($("input[name=hidSoubaKbn]").eq(i).val()); 				//相場品区分
		xMeisaiTuikaFlgList.push($("input[name=hidMeisaiKoushin]").eq(i).val()); 			//追加ﾌﾗｸﾞ	
		xMeisaiTekiyouCDList.push($("input[name=hidTekiyouCD]").eq(i).val()); 				//摘要CD
		xMeisaiTekiyouMongonList.push($("input[name=hidTekiyouMongon]").eq(i).val()); 		//摘要文言
        
		<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
            <%If cfEqDeviceType(G_CON_DEVICE_PC) Then 'PC%>
                if($("input[name=hidJisshiDateY]").eq(i).val() != "" && $("input[name=hidJisshiDateM]").eq(i).val() != "" && $("input[name=hidJisshiDateD]").eq(i).val() != "" ){
                    xMeisaiJisshiDate.push($("input[name=hidJisshiDateY]").eq(i).val()
                                          + "/" + $("input[name=hidJisshiDateM]").eq(i).val()
                                          + "/" + $("input[name=hidJisshiDateD]").eq(i).val());         //実施日
                }else{
                    xMeisaiJisshiDate.push("");                                                         //実施日(未設定時)
                }
                xMeisaiTeikyoTimeCode.push($("select[name=selTeikyoTime]").eq(i).val());         	    //提供時間CD
                xMeisaiShokusyuName.push($("input[name=txtShokusyu]").eq(i).val());         		    //食種名
                xMeisaiRyoriName.push($("input[name=txtRyoriName]").eq(i).val());         			    //料理名
    	    <%Else%>
                xMeisaiJisshiDate.push($("input[name=hidJisshiDateYMD]").eq(i).val());
        	    xMeisaiTeikyoTimeCode.push("0");         	
        	    xMeisaiShokusyuName.push("");         	
    	        xMeisaiRyoriName.push("");         			
            <%End If%>

		<%Else%>            
        <%'訂正の場合は編集ができない項目のためhidden値から値を取得する%>
            xMeisaiJisshiDate.push($("input[name=hidJisshiDateYMD]").eq(i).val());              //実施日
            xMeisaiTeikyoTimeCode.push($("input[name=hidTeikyoTime]").eq(i).val());         	//提供時間CD
            xMeisaiShokusyuName.push($("input[name=hidShokusyu]").eq(i).val());         		//食種名
            xMeisaiRyoriName.push($("input[name=hidRyoriName]").eq(i).val());         			//料理名
        <%End If%>
		xMeisaiGyoNumList.push(i+1);														//行番号
		xMeisaiSyokuIDList.push($("input[name=hidSyokuzaiID]").eq(i).val());		 		//食材ID
		xMeisaiKowakeRecNumList.push($("input[name=hidKowakeRecNum]").eq(i).val());         //小分け行番号
		xMeisaiHattyuSha.push($("input[name=hidHattyuSha]").eq(i).val());                   //発注者
		xMeisaiSekininSha.push($("input[name=hidSekininSha]").eq(i).val());                 //責任者
	}
	if ($("input[name=hidSumGoldIn]").text() == ""){
		afAllKingakuKeisan(); //伝票全ての金額を再計算
	}
	
	
	if($("input[name=hidFCKbn]").val() == "1"){
		var lngTenSumDenpyoMoneyIn	= $("input[name=hidSumGoldIn_Tenpo]").val()		 		//店舗伝票合計(税込)
		var StrTenSotoSyouhizei		= $("input[name=hidTenSotoSyouhiMoney]").val()	 		//店舗消費税金額
		var lngTenZeiTaisyoMoney	= $("input[name=hidTenZeiTaisyoMoney]").val()	 		//店舗外税対象金額
		var lngTenUtiSyouhizei		= $("input[name=hidTenUtiSyouhizei]").val()		 		//店舗伝票内税消費税金額
		
		var lngTenSumDenpyoMoneyIn_Nyusyuka	= $("input[name=hidSumGoldIn_Tenpo_Nyusyuka]").val()	 //店舗伝票合計(税込)     (入出荷予定伝票用)
		var StrTenSotoSyouhizei_Nyusyuka	= $("input[name=hidTenSotoSyouhiMoney_Nyusyuka]").val()	 //店舗消費税金額         (入出荷予定伝票用)
		var lngTenZeiTaisyoMoney_Nyusyuka	= $("input[name=hidTenZeiTaisyoMoney_Nyusyuka]").val()	 //店舗外税対象金額       (入出荷予定伝票用)
		var lngTenUtiSyouhizei_Nyusyuka		= $("input[name=hidTenUtiSyouhizei_Nyusyuka]").val()	 //店舗伝票内税消費税金額 (入出荷予定伝票用)
	}else{
		var lngTenSumDenpyoMoneyIn	= $("input[name=hidSumGoldIn]").val()  		 			//伝票合計(税込)
		var StrTenSotoSyouhizei		= $("input[name=hidSotoSyouhiMoney]").val()				//消費税金額
		var lngTenZeiTaisyoMoney	= $("input[name=hidZeiTaisyoMoney]").val()	 			//外税対象金額
		var lngTenUtiSyouhizei		= $("input[name=hidUtiSyouhizei]").val()  				//伝票内税消費税金額
		
		var lngTenSumDenpyoMoneyIn_Nyusyuka	= $("input[name=hidSumGoldIn_Nyusyuka]").val()  		//伝票合計(税込)     (入出荷予定伝票用)
		var StrTenSotoSyouhizei_Nyusyuka	= $("input[name=hidSotoSyouhiMoney_Nyusyuka]").val()	//消費税金額         (入出荷予定伝票用)
		var lngTenZeiTaisyoMoney_Nyusyuka	= $("input[name=hidZeiTaisyoMoney_Nyusyuka]").val()	 	//外税対象金額       (入出荷予定伝票用)
		var lngTenUtiSyouhizei_Nyusyuka		= $("input[name=hidUtiSyouhizei_Nyusyuka]").val()  		//伝票内税消費税金額 (入出荷予定伝票用)
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		, lngKigyoCD		 	 	: $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        	: $("input[name=hidShiiresakiCD]").val()
		, intTenpoCD        	 	: $("input[name=hidTenpoCD]").val()
		, strUriageDay			 	: $("input[name=hidUriageDay]").val()
		, strNouhinDate			 	: $("input[name=hidNouhinDay]").val()
		, intBumonCD			 	: $("input[name=hidBumonCD]").val() 
		, intKamokuCD			 	: $("input[name=hidKamokuCD]").val()
		, strKigyoSyokuzaiList		: xMeisaiKigyoSyokuzaiList.join(",")	
		, arrGyosyaSyokuzaiCD		: xMeisaiGyousyaSyokuzaiList.join(",")
		, strMeisaiSyokuzaiNameList	: afAjaxSearch_EscapeSJIS(xMeisaiSyokuzaiNameList.join(","))
		, arrJuchuNum				: xMeisaiJuchuNumList.join(",")	
		, arrSyukkaNum				: xMeisaiSyukkaNumList.join(",")
		, arrTanka					: xMeisaiTankaList.join(",")
		, arrKingaku				: xMeisaiMoneyList.join(",")
		, arrTenpoTanka				: xMeisaiTenpoTankaList.join(",")
		, arrTenpoKingaku			: xMeisaiTenpoMoneyList.join(",")
		, arrMasterTanka			: xMasterTankaList.join(",")
		, arrMasterKingaku			: xMasterMoneyList.join(",")
		, arrMasterTenpoTanka		: xMasterTenpoTankaList.join(",")
		, arrMasterTenpoKingaku		: xMasterTenpoMoneyList.join(",")
		, arrSoubaKbn				: xMeisaiSoubaKbnList.join(",")
		, arrTuikaFlg				: xMeisaiTuikaFlgList.join(",")
        , intSoftoMerit_UseFlg      : $("#hidSoftoMeritUseFlg").val()
        , intUsingDateFlg           : $("#hidUsingDateFlg").val()
        , lngHacchushoKenNohinshoNum : $("#hidHacchushoKenNohinshoNum").val()
        , intKowakeNyuryokuRiyouFlg : $("#hidKowakeNyuryokuRiyouFlg").val()
		, arrTekiyoCD				: xMeisaiTekiyouCDList.join(",")
		, arrJisshiDate				: afAjaxSearch_EscapeSJIS(xMeisaiJisshiDate.join(","))
		, arrTeikyoTimeCode			: afAjaxSearch_EscapeSJIS(xMeisaiTeikyoTimeCode.join(","))
		, arrShokusyuName			: afAjaxSearch_EscapeSJIS(xMeisaiShokusyuName.join(","))
		, arrRyoriName				: afAjaxSearch_EscapeSJIS(xMeisaiRyoriName.join(","))
		, arrGyoNum					: xMeisaiGyoNumList.join(",")	
		, arrTekiyoMongon			: afAjaxSearch_EscapeSJIS(xMeisaiTekiyouMongonList.join(","))
		, lngDenNum  				: $("input[name=hidDenpyoNo]").val()
		, lngMotoDenNum  			: $("input[name=hidMotoKigyoDenCD]").val()
		, strUriageDayLbl			: afAjaxSearch_EscapeSJIS("<%= apUriageDayLbl%>")
		, lngSumDenpyoMoneyIn		: $("input[name=hidSumGoldIn]").val()            	//伝票合計(税込)
		, StrSotozeiSyouhizei		: $("input[name=hidSotoSyouhiMoney]").val()		 	//消費税金額
		, lngZeiTaisyoMoney			: $("input[name=hidZeiTaisyoMoney]").val()		 	//外税対象金額
		, lngTenpoSumDenpyoMoneyIn	: lngTenSumDenpyoMoneyIn						 	//店舗伝票合計(税込)
		, StrTenpoSotozeiSyouhizei	: StrTenSotoSyouhizei							 	//店舗消費税金額
		, lngTenZeiTaisyoMoney		: lngTenZeiTaisyoMoney							 	//店舗外税対象金額
		, StrKoushinDate			: $("input[name=hidKoushinDate]").val()			 	//更新日付
		, intDispPhase				: $("input[name=hidPhase]").val()				 	//画面フェーズ
		, intDataPhase				: $("input[name=hidDataPhase]").val()			 	//データフェーズ
		, intDefault_DisplayFlag	: <% = apintDefault_DisplayFlag%>
		, lngShiireEigyouCD			: "<%= apintLogonEigyoshoCd %>"
		, intDenKbn					: $("input[name=hidDenKbn]").val()
		, intShiharaiKbn			: $("input[name=hidShiharaiKbn]").val()
		, strBiko					: afAjaxSearch_EscapeSJIS($("#txtBikou").val())
		, intHaisouPatternCD		: $("input[name=hidHaisouPatternCD]").val()			 //配送ﾊﾟﾀｰﾝCD
		, intGenSyouhizei			: $("input[name=hidGenSyouhizei]").val()			 //現消費税率
		, intSetSyouhizei			: $("input[name=hidSetSyouhizei]").val()			 //設定消費税率
		, strPikkingDay				: $("input[name=hidPikkingDay]").val()				 //ﾋﾟｯｷﾝｸﾞ日
        , strUsingDay				: $("input[name=hidUsingDay]").val()				 //使用日
		, lngUtiSyouhizei			: $("input[name=hidUtiSyouhizei]").val()			 //伝票内税消費税金額
		, lngTenUtiSyouhizei		: lngTenUtiSyouhizei								 //店舗伝票内税消費税金額
		, strSyokuzaiIDList			: xMeisaiSyokuIDList.join(",")						 //食材ID
		, intIsanKeshiFlg			: $("input[name=hidIsanKeshiFlg]").val()			 //違算消込押下ﾌﾗｸﾞ
		, intKamokuCheckFlg			: $("input[name=hidKamokuCheckFlg]").val()			 //科目チェックﾌﾗｸﾞ
		, lngSumDenpyoMoneyIn_Nyusyuka		: $("input[name=hidSumGoldIn_Nyusyuka]").val()         //伝票合計(税込)      (入出荷予定伝票用)
		, StrSotozeiSyouhizei_Nyusyuka		: $("input[name=hidSotoSyouhiMoney_Nyusyuka]").val()   //消費税金額          (入出荷予定伝票用)
		, lngZeiTaisyoMoney_Nyusyuka		: $("input[name=hidZeiTaisyoMoney_Nyusyuka]").val()	   //外税対象金額        (入出荷予定伝票用)
		, lngTenpoSumDenpyoMoneyIn_Nyusyuka	: lngTenSumDenpyoMoneyIn_Nyusyuka					   //店舗伝票合計(税込)  (入出荷予定伝票用)
		, StrTenpoSotozeiSyouhizei_Nyusyuka	: StrTenSotoSyouhizei_Nyusyuka						   //店舗消費税金額      (入出荷予定伝票用)
		, lngTenZeiTaisyoMoney_Nyusyuka		: lngTenZeiTaisyoMoney_Nyusyuka						   //店舗外税対象金額 (入出荷予定伝票用)
		, lngUtiSyouhizei_Nyusyuka			: $("input[name=hidUtiSyouhizei_Nyusyuka]").val()	   //伝票内税消費税金額(入出荷予定伝票用)
		, lngTenUtiSyouhizei_Nyusyuka		: lngTenUtiSyouhizei_Nyusyuka						   //店舗伝票内税消費税金額(入出荷予定伝票用)
		, strKitenDay	 		  			: $("#idSelect_Common_KitenDay").val()
        , intKowakeRecNumList	            : xMeisaiKowakeRecNumList.join(",")					   //小分け行番号
        , strHattyuSha	                    : afAjaxSearch_EscapeSJIS(xMeisaiHattyuSha.join(","))  //発注者
        , strSekininSha	                    : afAjaxSearch_EscapeSJIS(xMeisaiSekininSha.join(",")) //責任者
	}
	asDebugShowMap(xDataMap)
	$("#divDummyMeisai").load
		(  "../tjf060/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {afKakutei_CallBack(text, status);}
		);
}
function afKakutei_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			
			//コメント部、検索部、明細部を非表示
			afDeleteDisp()
			
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			
			//コメント部、検索部、明細部を非表示
			afDeleteDisp()
			break;
		
		case 'kamoku_check_NoSelect':	// 科目チェック(「選択なし」)
			if (!confirm("科目が異なる食材がありますが、よろしいですか？")) {
				$("input[name=hidKamokuCheckFlg]").val("0");
			}else{
				$("input[name=hidKamokuCheckFlg]").val("1");
				afKakutei()
			}
			break;
		
		case 'kamoku_check_Select':	// 科目チェック(「選択なし」以外)
			if (!confirm("指定した科目と異なる食材がありますが、よろしいですか？")) {
				$("input[name=hidKamokuCheckFlg]").val("0");
			}else{
				$("input[name=hidKamokuCheckFlg]").val("1");
				afKakutei()
			}
			break;
		case 'bumon_exist_data':	// 部門存在チェック
			// ajaxエラー
			afShowMessage('<% = Replace(MSG_ERR004, "{0}", "部門")%>');
			
			//部門セレクト再作成
			cfLoadSelect_idBumonSelector();
			break;
		default:
			$("input[name=hidKamokuCheckFlg]").val("0");
			//▼伝票表示エラーメッセージ
			if($("input[name=hidDenpyoFlg]").val() == "1"){
				afShowComment($("input[name=hidMessage_UpAjax]").val());
				$("img[name=imgCmdKakutei]").css("display", "block");	//PC
				$("#divReturnBtn1").css("display", "none");				//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
			
			}else{
				
				//コメント部、検索部、明細部を非表示
				afDeleteDisp()
				
				//▼伝票非表示メッセージ(エラーOr登録・更新完了)
				afShowLastMessage($("input[name=hidMessage_UpAjax]").val());
				
				//▼登録・更新完了メッセージ(伝票非表示)
				if($("input[name=hidDenpyoFlg]").val() != "2"){
					//【ﾎﾞﾀﾝ制御】
					//更新時ボタン
					$("#imgSyuusei").css("display", "block");			//修正を行う
					$("#imgNouhinmeisaiOut").css("display", "block");	//納品明細書
					$("#imgNewTouroku").css("display", "block");		//新規登録を行う

					<%'新規登録(出荷確定一覧、未出荷一覧)から遷移
					If agDispPhase = CON_PHASE_NEWLIST Or agDispPhase = CON_PHASE_NEWHENLIST Or agDispPhase = CON_PHASE_MINEWLIST Or agDispPhase = CON_PHASE_MINEWHENLIST Then%>
					   if ($("input[name=hidStartMode]").val() != "2"){
							$("#imgReturnItiran").css("display", "block");		//一覧に戻る
						}
					<%End If%>
					
					<%If agDispPhase = CON_PHASE_MISYUKKA Then
					'未出荷一覧から対象伝票削除%>
    				  parent.opener.asSubmit();
    				<%End If%>
					
				}
			}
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
	};
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : afDeleteDisp
'*	機能概要    : 画面非表示処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afDeleteDisp() {
	//コメント部、検索部、明細部を非表示
	$("#divHeader").hide();
	$("#divMeisai").hide();
	$("#idCommonCommentBlock").hide();
	$("#divDenpyoInfoDisplay").hide();	//ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ画面
	$("#divSetumei").hide();
	$("#idIsanInfo").hide();
	$(".syouhizei_display").hide()
	$(".syouhizei_lbldisplay").hide();
	$("#idCommonCommentBlock").hide();
	
	//【コマンドボタン非活性非表示】
	//[PC]------------------------------------------
	$("img[name=imgCmdKakutei]").css("display","none");			//『確定』
	$("img[name=imgCmdHenpinTouroku]").css("display","none");	//『返品伝票登録』
	$("img[name=imgCmdUriageTouroku]").css("display","none");	//『売上登録』
	$("img[name=imgCmdSabunTouroku]").css("display","none");	//『差分登録』
	$("img[name=imgCmdSyukkaItiran]").css("display","none");	//『出荷伝票一覧』
	$("img[name=imgCmdMisyukkaItiran]").css("display","none");	//『未出荷一覧』
	
	//[ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ]------------------------------------------
	$("table[name=imgCmdKakutei]").css("display","none");       //『確定』
	$("table[name=imgCmdSabunTouroku]").css("display","none");	//『差分登録』
	$("table[name=imgIsanKesikomi_tab]").css("display","none");	//『違算消込』
	$("table[name=imgDenpyoTorikeshi]").css("display","none");	//『伝票取消』
	$("table[name=imgCmdHenpinTouroku]").css("display","none");	//『返品登録』
	$("table[name=imgCmdBack]").css("display","none");			//『戻る』
	$("table[name=imgMTankaHanei]").css("display","none");		//ﾏｽﾀ単価反映
	$("#divReturnBtn1").css("display", "none");					//伝票情報反映
}

<%
'************************************************************************
'*	JS関数名    : afKakutei_Comment
'*	機能概要    : 確定ボタン・コメント表示制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afKakutei_Comment() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	var xDataMap = {
		  strLogName      		 : "<% = apstrLogName %>"
		, intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_KAKUTEI_COMMENT_DISP_CONTROL) %>
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
		, strUriageDay			 : $("input[name=hidUriageDay]").val()
	}
	asDebugShowMap(xDataMap)
	$("#divDummyMeisai").load
		(  "../tjf060/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {afKakutei_Comment_CallBack(text, status);}
		);
}
function afKakutei_Comment_CallBack(text, status) {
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
		default:	// コメント表示あり
			if($("input[name=hidMessage_Ajax]").val() != ""){
				afShowComment($("input[name=hidMessage_Ajax]").val());
				$("img[name=imgCmdKakutei]").css("display", "none");	//PC
				$("#divReturnBtn1").css("display", "none");			    //ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
				$("table[name=imgCmdKakutei]").css("display", "none");	//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
				
				//【消費税率】ラベル表示判断
				afChangeSyouhizeiLabel()
			}else{
				$("#idCommonCommentBlock").hide();
	
				$("img[name=imgCmdKakutei]").css("display", "block");	//PC
				if ($("#divDenpyoInfoInput").css("display")== "block"){
					$("#divReturnBtn1").css("display", "block");		//ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ
				}
				//【消費税率】ラベル表示判断
				afChangeSyouhizeiLabel()
			}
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
	};
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}




<%
'************************************************************************
'*	JS関数名    : asMeisaiSakujo
'*	機能概要    : 明細削除ボタン押下時処理
'*	引数        : xIdx:削除する明細Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.11. 4 不足項目追加 by西野
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'************************************************************************
%>
function asMeisaiSakujo(xIdx) {

	//▼コピーを作る
	var xClone = $("#CloneMoto").clone();
	
	//▼見た目修正
	xClone.find("font[name=fntSyokuzaiaNm]").text("");                    //食材名
	xClone.find("font[name=fntKikaku]").text("");                         //規格
	xClone.find("input[name=txtSyukkaQuantity]").val("");                 //出荷数量
	xClone.find("input[name=txtSyukkaQuantity]").css("display","none");
	xClone.find("font[name=fntSyukkaTani]").text("");                     //出荷単位
	xClone.find("font[name=fntTanka]").text("");                          //単価
	xClone.find("input[name=txtTanka]").val("");
	xClone.find("input[name=txtTanka]").css("display","none");
	xClone.find("font[name=fntKingaku]").text("");                        //金額
	xClone.find("font[name=fntTenpoTanka]").text("");                     //店舗単価
	xClone.find("input[name=txtTenpoTanka]").val("");
	xClone.find("input[name=txtTenpoTanka]").css("display","none");
	xClone.find("font[name=fntTenpoKingaku]").text("");                   //店舗金額
	xClone.find("font[name=fntIrisu]").text("");                          //入数
	xClone.find("font[name=fntJuchuSu]").text("");                        //受注数
	xClone.find("font[name=fntJuchuTani]").text("");                      //受注単位
	xClone.find("font[name=fntSyokuzaiCD]").text("");                  	  //食材ｺｰﾄﾞ
	xClone.find("img[name=imgJisshiDateCalender]").css("display","none"); //実施日
	xClone.find("span[name=lblJisshiDate]").text("");
	xClone.find("select[name=selTeikyoTime]").val("");                    //提供時間
	xClone.find("select[name=selTeikyoTime]").css("display","none");         
	xClone.find("input[name=txtShokusyu]").val("");                       //食種
	xClone.find("input[name=txtShokusyu]").css("display","none");         
	xClone.find("input[name=txtRyoriName]").val("");                       //料理名
	xClone.find("input[name=txtRyoriName]").css("display","none");         

	
	//▼隠し項目セット
	xClone.find("input[name=hidMeisaiKoushin]").val("9")	//データあり/なし
	xClone.find("input[name=hidKikaku]").val("")			//規格
	xClone.find("input[name=hidIrisu]").val("0")			//入数
	xClone.find("input[name=hidJuchusu]").val("0")			//受注(発注)数
	xClone.find("input[name=hidKigyoSyokuCD]").val("0")		//企業食材CD
	xClone.find("input[name=hidGyosyaSyokuCD]").val("0")	//業者食材CD
	xClone.find("input[name=hidGyosyaSyokuCD]").val("0")	//摘要文言
	xClone.find("input[name=hidSoubaKbn]").val("2")			//相場品区分
	xClone.find("input[name=hidMeisaiSyukkaSu]").val("0")	//出荷数量
	xClone.find("input[name=hidMeisaiTanka]").val("0")		//単価
	xClone.find("input[name=hidMeisaiKingaku]").val("0")	//金額
	xClone.find("input[name=hidMeisaiTenTanka]").val("0")	//店舗単価
	xClone.find("input[name=hidMeisaiTenKingaku]").val("0")	//店舗金額
	xClone.find("input[name=hidZeiKbn]").val("0")			//消費税区分
	xClone.find("input[name=hidMTenTanka]").val("0")		//店舗売価
	xClone.find("input[name=hidMTanka]").val("0")			//本部売価
	xClone.find("input[name=hidMTenTankatxt]").val("0")		//店舗売価(表示)
	xClone.find("input[name=hidMTankatxt]").val("0")		//本部売価(表示)
	xClone.find("input[name=hidZeiKbn]").val("0")			//消費税区分
	xClone.find("input[name=hidSyokuchiKbn]").val("0")		//諸口区分
	xClone.find("input[name=hidDelSyokuzaiFlg]").val("0")	//食材削除ﾌﾗｸﾞ
	xClone.find("input[name=hidVMTekiFlg]").val("0")		//店舗単価適用ﾌﾗｸﾞ
	xClone.find("input[name=hidVMFLG]").val("0")			//VM単価の使用判断ﾌﾗｸﾞ
	xClone.find("input[name=hidVMUPRt]").val("0")			//UP率
	xClone.find("input[name=hidVMUPKn]").val("0")			//UP額
	xClone.find("input[name=hidVMHasuKbn]").val("0")		//端数処理区分
	xClone.find("input[name=hidVMHsuketa]").val("0")		//端数桁数
	xClone.find("input[name=hidTankaKbn]").val("0")			//店舗単価適用区分
	xClone.find("input[name=hidNomalTenpoTanka]").val("0")	//店舗単価(固定値用)
	xClone.find("input[name=hidNomalTanka]").val("0")		//単価(固定値用)
	xClone.find("input[name=hidUpTanka]").val("0")			//元店舗売価
	xClone.find("input[name=hidSyokuzaiID]").val("0")		//食材ID
	xClone.find("input[name=hidMeisai_KamokuCD]").val("0")	//科目CD
	xClone.find("input[name=hidMeisai_KamokuName]").val("")	//科目名称
	xClone.find("input[name=hidMasterTanka]").val("0")	
	xClone.find("input[name=hidMasterTanka1]").val("0")	
	xClone.find("input[name=hidMasterTanka2]").val("0")		
	xClone.find("input[name=hidMasterTanka3]").val("0")		
	xClone.find("input[name=hidMasterTanka4]").val("0")	
	xClone.find("input[name=hidMasterTanka5]").val("0")		
	xClone.find("input[name=hidMasterTanka6]").val("0")		
	xClone.find("input[name=hidMasterTanka7]").val("0")	
	xClone.find("input[name=hidMasterTanka8]").val("0")		
	xClone.find("input[name=hidMasterTenTanka1]").val("0")		
	xClone.find("input[name=hidMasterTenKbn1]").val("0")	
	xClone.find("input[name=hidMasterTenTanka2]").val("0")		
	xClone.find("input[name=hidMasterTenKbn2]").val("0")		
	xClone.find("input[name=hidMasterTenTanka3]").val("0")	
	xClone.find("input[name=hidMasterTenKbn3]").val("0")		
	xClone.find("input[name=hidMasterTenTanka4]").val("0")		
	xClone.find("input[name=hidMasterTenKbn4]").val("0")	
	xClone.find("input[name=hidMasterTenTanka5]").val("0")		
	xClone.find("input[name=hidMasterTenTanka6]").val("0")
	xClone.find("input[name=hidMasterTenTanka7]").val("0")		
	xClone.find("input[name=hidMasterTenTanka8]").val("0")
	xClone.find("input[name=hidNyusyukaYotei_Kingaku]").val("0")
	xClone.find("input[name=hidNyusyukaYotei_TenKingaku]").val("0")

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
'*	JS関数名    : asIsanKeshikomi
'*	機能概要    : 違算消込処理（PC）
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asIsanKeshikomi() {
	//【売上日】に精算仕入日を表示
	$("#idUriageYear").val("<%=Left(apintShiireSeisanData,4) %>").trigger("selected");
	$("#idUriageMonth").val("<%=Mid(apintShiireSeisanData,6 ,2) %>").trigger("selected");
	$("#idUriageDay").val("<%=Right(apintShiireSeisanData,2) %>").trigger("selected");
	
	//【売上日】隠し項目に精算仕入日セット
	$("input[name=hidUriageDay]").val("<%=apintShiireSeisanData %>");

	//【消費税率】企業情報消費税率に変更		※ｻﾌﾞが存在しない場合は、精算仕入日から消費税率を判断
	if (<%=apintShiireSyouhizei %> == 0){
		afGetSyouhizeiRate();
	}else{
		
		$("input[name=hidSetSyouhizei]").val("<%=apintShiireSyouhizei %>"); //隠し項目にセット
		if($("input[name=hidSetSyouhizei]").val() ==$("#rdoSyouhiRate_0").val()){
			$("#rdoSyouhiRate_0").attr("checked","checked");
		}else{
			$("#rdoSyouhiRate_1").attr("checked","checked");
		}
		
		//現消費税率をセット
		 if($("input[name=hidSyouhiStartDay]").val() <=  $("input[name=hidUriageDay]").val()){
	 		$("input[name=hidGenSyouhizei]").val($("input[name=hidNewSyouhizei]").val());
		}else{
			$("input[name=hidGenSyouhizei]").val($("input[name=hidOldSyouhizei]").val());
		}
	}
	afChangeSyouhizeiLabel();

	//【科目CD】
	$("#idKamokuSelector").val(<%=aplngShiireKamokuCD %>).trigger("selected");

	 //明細部の企業情報(青色)の数量、単価、店舗単価を出荷情報(赤色)の値で上書き
	 //赤色(出荷情報)行分Loop
	for(var i = 0 ; i <  $(".shiiresaki_infomation").length ; i++){
		//【出荷数量】
		var xSyukkaSu = new String($("font[name=fontSyukkaQuantity_Isan]").eq(i).text()).replace(/,/g, "");
		$("input[name=hidMeisaiSyukkaSu]").eq(i).val(xSyukkaSu);					//隠し項目
		$("input[name=txtSyukkaQuantity]").eq(i).val($("font[name=fontSyukkaQuantity_Isan]").eq(i).text());		//テキストボックス
		
		//【単価】
		var SyukkaTanka = $("font[name=fontSyukkaTanka_Isan]").eq(i).text()
		SyukkaTanka = new String(SyukkaTanka).replace(/,/g, "");
		$("input[name=hidMeisaiTanka]").eq(i).val(SyukkaTanka);		//隠し項目
		$("font[name=fntTanka]").eq(i).text($("font[name=fontSyukkaTanka_Isan]").eq(i).text());				//ラベル
		$("input[name=txtTanka]").eq(i).val($("font[name=fontSyukkaTanka_Isan]").eq(i).text());				//テキストボックス
		
		//【金額】
		var SyukkaKingaku = $("font[name=fontKingaku_Isan]").eq(i).text()
		SyukkaKingaku = new String(SyukkaKingaku).replace(/,/g, "");
		$("input[name=hidMeisaiKingaku]").eq(i).val(SyukkaKingaku);	//隠し項目
		$("font[name=fntKingaku]").eq(i).text($("font[name=fontKingaku_Isan]").eq(i).text());			//ラベル
		
		//【店舗単価】
		var TenpoTanka = $("font[name=fontTenpoTanka_Isan]").eq(i).text()
		TenpoTanka = new String(TenpoTanka).replace(/,/g, "");
		$("input[name=hidMeisaiTenTanka]").eq(i).val(TenpoTanka);		//隠し項目
		$("font[name=fntTenpoTanka]").eq(i).text($("font[name=fontTenpoTanka_Isan]").eq(i).text());			//ラベル
		$("input[name=txtTenpoTanka]").eq(i).val($("font[name=fontTenpoTanka_Isan]").eq(i).text());			//テキストボックス
		
		//【店舗金額】
		var TenpoKingaku = $("font[name=fontTenpoKingaku_Isan]").eq(i).text()
		TenpoKingaku = new String(TenpoKingaku).replace(/,/g, "");
		$("input[name=hidMeisaiTenKingaku]").eq(i).val(TenpoKingaku);		//隠し項目
		$("font[name=fntTenpoKingaku]").eq(i).text($("font[name=fontTenpoKingaku_Isan]").eq(i).text());			//ラベルに表示
	}

	//【伝票合計金額(税込)】
	var xKingaku = new String($("#SumGoldIn_Isan").text()).replace(/,/g, "");
	$("input[name=hidSumGoldIn]").val(xKingaku);      //隠し項目
	$("#SumGoldIn").text($("#SumGoldIn_Isan").text());                   //ﾗﾍﾞﾙ
	//【伝票合計金額(税抜)】
	var xKingaku = new String($("#SumGoldOut_Isan").text()).replace(/,/g, "");
	$("input[name=hidSumGoldOut]").val(xKingaku);
	$("#SumGoldOut").text($("#SumGoldOut_Isan").text());
	//【外税消費税】
	var xKingaku = new String($("#SumGoldZei1_Isan").text()).replace(/,/g, "");
	$("input[name=hidSotoSyouhiMoney]").val(xKingaku);
	$("#SumGoldZei1").text($("#SumGoldZei1_Isan").text());
	//【店舗伝票合計金額(税込)】
	var xKingaku = new String($("#SumGoldIn_Tenpo_Isan").text()).replace(/,/g, "");
	$("input[name=hidSumGoldIn_Tenpo]").val(xKingaku);
	$("#SumGoldIn_Tenpo").text($("#SumGoldIn_Tenpo_Isan").text());
	//【店舗伝票合計金額(税抜)】
	var xKingaku = new String($("#SumGoldOut_Tenpo_Isan").text()).replace(/,/g, "");
	$("input[name=hidSumGoldOut_Tenpo]").val(xKingaku);
	$("#SumGoldOut_Tenpo").text($("#SumGoldOut_Tenpo_Isan").text());
	//【店舗外税消費税】
	var xKingaku = new String($("#SumGoldZei1_Tenpo_Isan").text()).replace(/,/g, "");
	$("input[name=hidTenSotoSyouhiMoney]").val(xKingaku);
	$("#SumGoldZei1_Tenpo").text($("#SumGoldZei1_Tenpo_Isan").text());
	
	//確定ボタン・コメント表示制御
	//afKakutei_Comment()
	
}

<%
'************************************************************************
'*	JS関数名    : asMasutaTankaHanei
'*	機能概要    : ﾏｽﾀ単価反映
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asMasutaTankaHanei() {

	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidMeisaiKoushin]").eq(i).val() == "9"){break;}
		if($("input[name=hidSoubaKbn]").eq(i).val() != "2"){
			//ﾗﾍﾞﾙとマスタ単価
			if($("font[name=fntTanka]").eq(i).text() != $("input[name=hidMTankatxt]").eq(i).val()){
				var xlbltancolor = "red"
			}else{
				var xlbltancolor = ""
			}
			
			//ﾃｷｽﾄﾎﾞｯｸｽとマスタ単価
			if($("input[name=txtTanka]").eq(i).val() != $("input[name=hidMTankatxt]").eq(i).val()){
				var xtxttancolor = "red"
			}else{
				var xtxttancolor = ""
			}
			
			//店舗ﾗﾍﾞﾙと店舗マスタ単価
			if(	$("font[name=fntTenpoTanka]").eq(i).text() != $("input[name=hidMTenTankatxt]").eq(i).val()){
				var xlbltentancolor = "red"
			}else{
				var xlbltentancolor = ""
			}
			
			//店舗ﾃｷｽﾄﾎﾞｯｸｽと店舗マスタ単価
			if(	$("input[name=txtTenpoTanka]").eq(i).val() != $("input[name=hidMTenTankatxt]").eq(i).val()){
				var xtxttentancolor = "red"
			}else{
				var xtxttentancolor = ""
			}
			
			//【単価】
			$("input[name=hidMeisaiTanka]").eq(i).val($("input[name=hidMTanka]").eq(i).val());		//隠し項目
			$("font[name=fntTanka]").eq(i).text($("input[name=hidMTankatxt]").eq(i).val());			//ラベル
			$("input[name=txtTanka]").eq(i).val($("input[name=hidMTankatxt]").eq(i).val());			//テキストボックス
			$("font[name=fntTanka]").eq(i).css("color", xlbltancolor);				//ラベル
			$("input[name=txtTanka]").eq(i).css("color", xtxttancolor);				//テキストボックス
			
			
			//【店舗単価】
			$("input[name=hidMeisaiTenTanka]").eq(i).val($("input[name=hidMTenTanka]").eq(i).val());		//隠し項目
			$("font[name=fntTenpoTanka]").eq(i).text($("input[name=hidMTenTankatxt]").eq(i).val());			//ラベル
			$("input[name=txtTenpoTanka]").eq(i).val($("input[name=hidMTenTankatxt]").eq(i).val());			//テキストボックス
			$("font[name=fntTenpoTanka]").eq(i).css("color", xlbltentancolor);			//ラベル
			$("input[name=txtTenpoTanka]").eq(i).css("color", xtxttentancolor);			//テキストボックス		
		
			//数量format
			if(afSyukkaBlur(i)){
				if(afSyukkaTankaBlur(i)){
					if(afTenpoTankaBlur(i)){
						var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(i).val();       //数量
						var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(i).val();          //単価
						var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(i).val();	   //店舗単価

						//【金額】計算
						afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,i);

						//【店舗金額】計算
						afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,i);
			}}}
		
		}
	}
	//確定ボタン・コメント表示制御
	//afKakutei_Comment()
	
}

<%
'************************************************************************
'*	JS関数名    : asDenpyoTorikeshi
'*	機能概要    : 伝票取消処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asDenpyoTorikeshi() {

	//数量のテキストボックスの数分、以下の処理を行う
	for (jIdx=0;jIdx < <%= COL_MAXDEN%> ;jIdx++){
		if($("input[name=hidMeisaiKoushin]").eq(jIdx).val() == "9"){break;}
		//数量に0セット
		$("input[name=txtSyukkaQuantity]").eq(jIdx).val("0")
		
		//数量変換
		if(afSyukkaBlur(jIdx)){
			if(afSyukkaTankaBlur(jIdx)){
				if(afTenpoTankaBlur(jIdx)){
					var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(jIdx).val();       //数量
					var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(jIdx).val();          //単価
					var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(jIdx).val();	   //店舗単価
					
					//【金額】計算
					afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,jIdx);
						
					//【店舗金額】計算
					afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,jIdx);
		}}}
	}		
}

<%
'************************************************************************
'*	JS関数名    : asIsanInfomationDisplay
'*	機能概要    : 違算情報表示/非表示判断処理
'*	引数        : vIsanFlag(0:違算表示しない、1:違算表示する)
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asIsanInfomationDisplay(vIsanFlag) {
	switch (vIsanFlag) {
		case 0 ://違算情報非表示ボタン押下

			$("#idKingakuLine2").css("display","none");		        // 企業情報【伝票合計金額】    :非表示
			$("#idKingakuLine4").css("display","none");		        // 企業情報【店舗伝票合計金額】:非表示
			$(".shiiresaki_infomation").css("display","none");      // 明細部の出荷先情報          :非表示
			
			$("#imgIsanInfomation").css("display","block");		    //「違算情報表示」  :表示
			$("#imgIsanInfomation_DispNon").css("display","none");  //「違算情報非表示」:非表示			
			break;

		case 1 ://違算情報表示ボタン押下					
			
			$("#idKingakuLine2").css("display","block");	        // 企業情報【伝票合計金額】:表示
			$(".shiiresaki_infomation").css("display","block");		// 明細部の出荷先情報      :表示
		
			if($("input[name=hidTenpoInfoFlg]").val() == "1" ){
				$("#idKingakuLine4").css("display","block");		// 企業情報【店舗伝票合計金額】:表示
			}else{
				$(".syukka_tenpo_tanka").css("display", "none");
			}
			
			$("#imgIsanInfomation").css("display","none");		    //「違算情報表示」  :非表示
			$("#imgIsanInfomation_DispNon").css("display","block"); //「違算情報非表示」:表示
			
			break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiChange_FCKubunJudg
'*	機能概要    : FC区分判断(ajax)[店舗変更時]
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afMeisaiChange_FCKubunJudg() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      		 : "<% = apstrLogName %>"
		, intTenpoCD        	 : $("input[name=hidTenpoCD]").val()
		, intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_FC_JUDGE) %>
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
	}
	asDebugShowMap(xDataMap)
	$("#divDummyMeisai").load
		(  "../tjf060/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {afMeisaiChange_FCKubunJudg_CallBack(text, status);}
		);
}
function afMeisaiChange_FCKubunJudg_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			//afShowMessage("<%= MSG_ERR001%>");
			break;
		default:
			if($("#hidTenKingakuInfo_Ajax").val() == "1"){
				//表示
				//店舗伝票合計金額(税込)、店舗伝票合計金額(税抜)、店舗外税消費税項目：表示
				$(".idTenpoKingakuLine1").css("display","block")
				$(".idKingakuLine_left").css("-webkit-border-bottom-left-radius","0px")
				$(".idKingakuLine_right").css("-webkit-border-bottom-right-radius","0px")
			
				//【店舗単価】・【店舗金額】項目表示
				$(".tenpo_tanka").css("display","block")
				$(".tenpo_kingaku").css("display","block")
				$(".changewidth").css("width","1010px")

				$("input[name=hidTenpoInfoFlg]").val("1");
			}else{
				//非表示
				//店舗伝票合計金額(税込)、店舗伝票合計金額(税抜)、店舗外税消費税項目：非表示
				$(".idTenpoKingakuLine1").css("display","none")
				$(".idKingakuLine_left").css("-webkit-border-bottom-left-radius"," 8px")
				$(".idKingakuLine_right").css("-webkit-border-bottom-right-radius"," 8px")
	
				$("#idKingakuLine4").css("display","none")
				
				//【店舗単価】・【店舗金額】項目：非表示
				$(".tenpo_tanka").css("display","none")
				$(".tenpo_kingaku").css("display","none")
				$(".changewidth").css("width","820px")
				
				$("input[name=hidTenpoInfoFlg]").val("0");
			}
			//FC区分を隠し項目にセット
			$("input[name=hidFCKbn]").val($("#hidFCKbn_Ajax").val());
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
	};
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : afMeisaiChange_BikoJudg
'*	機能概要    : 備考表示判断(ajax)[企業時]
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afMeisaiChange_BikoJudg() {
	// 明細Divをクリア
	$("#divDummyMeisai").html("");
	$("#divDummyMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName      		 : "<% = apstrLogName %>"
		, intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_BIKO_DISP_CONTROL) %>
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
		, strUriageDay			 : $("input[name=hidUriageDay]").val()
	}
	asDebugShowMap(xDataMap)
	$("#divDummyMeisai").load
		(  "../tjf060/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {afMeisaiChange_BikoJudg_CallBack(text, status);}
		);
}
function afMeisaiChange_BikoJudg_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:			//ｾﾚｸﾄボックス
		    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			    if($("input[name=hidBikoFlg_Ajax]").val() == "0" && $("#hidSoftoMeritUseFlg").val() == "0"){
				    $(".desiplay_biko").css("display", "none");
				    $(".desiplay_biko_shiire").css("display", "none");
			    }else{
				    $(".desiplay_biko").css("display", "block");
				    $(".desiplay_biko_shiire").css("display", "block");
		        }
	        <% Else %>
			    if($("input[name=hidBikoFlg_Ajax]").val() == "0"){
			        $(".desiplay_biko").css("display", "none");
			        $(".desiplay_biko_shiire").css("display", "none");
			    }else{
				    $(".desiplay_biko").css("display", "block");
                    $(".desiplay_biko_shiire").css("display", "block");
                }
            <% End If %>
			$("input[name=hidSyouhizeiKeta]").val($("input[name=hidSyouhiHasuKeta_Ajax]").val());
			$("input[name=hidSyouhizeiKubun]").val($("input[name=hidSyouhiHasuKbn_Ajax]").val());
			$("input[name=hidGoukeiKeta]").val($("input[name=hidGokeiHasuKeta_Ajax]").val());
			$("input[name=hidGoukeiKubun]").val($("input[name=hidGokeiHasuKbn_Ajax]").val());
			$("input[name=hidHacchuKigyoCD]").val($("input[name=hidHacchuKigyoCD_Ajax]").val());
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
	};
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : afMeisaiChange_SoftoMerit
'*	機能概要    : 企業セレクト変更時Ajax処理(ソフメリ項目表示判断)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function afMeisaiChange_SoftoMerit() {
    // 明細Divをクリア
    $("#divDummyMeisai").html("");
    $("#divDummyMeisai").hide();
    // ajaxWait画像を表示
    afAjaxWaitShow()
    
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

    var xDataMap = {
        strLogName      		 : "<% = apstrLogName %>"
		, intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_SOFTOMERIT_DISP_CONTROL) %>
		, strKitenDay	 		 : $("#idSelect_Common_KitenDay").val()
		, intFcMode			 	 : $("#idSelect_Common_Mode").val()
		, lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
		, lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
		, strUriageDay			 : $("input[name=hidUriageDay]").val()
    }
    asDebugShowMap(xDataMap)
    $("#divDummyMeisai").load
		(  "../tjf060/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {
		      afMeisaiChange_SoftoMerit_CallBack(text, status);}
		);
}
function afMeisaiChange_SoftoMerit_CallBack(text, status) {
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    // 処理結果確認
    if (status == "success") {
        switch (text) {
            case 'err':	// エラー
                afShowMessage("<%= MSG_ERR057%>");
                break;
            case 'timeout':	// タイムアウト
                afShowMessage("<%= MSG_ERR001%>");
                break;
            default:
                if($("#hidSoftoMeritUseFlg_Ajax").val() == "0"){
                    $(".clsDispSoftoMerit").css("display", "none");
                }else{
                    $(".clsDispSoftoMerit").css("display", "block");
                }
                $("#hidSoftoMeritUseFlg").val($("#hidSoftoMeritUseFlg_Ajax").val());
                $("#hidUsingDateFlg").val($("#hidUsingDateFlg_Ajax").val());
                $("#hidKowakeNyuryokuRiyouFlg").val($("#hidKowakeNyuryokuRiyouFlg_Ajax").val());
                

                if($("#hidUsingDateFlg_Ajax").val() == "0"){
                    $(".clsUsingDate").css("display", "none");                    
                }else{
                    $(".clsUsingDate").css("display", "block");         
                    //使用日初期値の制御                            
                    //訂正モードの場合の使用日制御
                    <%If apintDefault_DisplayFlag = CON_MODE_TEISEI Then%>
                        //ｻﾌﾞMF有で実施日空白
                        if($("input[name=hidUsingDay]").val().length == 0){
                            break;
                        }
                        //実施日が設定されている場合(ｻﾌﾞMF無は除く)
                        if($("input[name=hidUsingDay]").val().length != 0 && 
                              $("input[name=hidUsingDay]").val() != "0000/00/00"){
                            break;
                        }                    	
                    <%End If%>

                    //発注ｺﾝﾄﾛｰﾙの初期値が未設定の場合
                    if($("#hidUsingDateDefaultNum_Ajax").val().length == 0){
                        $("input[name=hidUsingDay]").val("");
                        $("#htxtUsingDate").text(""); 	
                        $("#idUsingYear").val("");                            
                        $("#idUsingMonth").val("");
                        $("#idUsingDay").val("");
                        afGetUsingDayYoubi_Syoki("idUsingYoubi");
                        afGetUsingDayYoubi_Syoki("idUsingYoubi2");
                        break;
                    }                    
                        
                    var strUsingDate = 
                        cfDateAdd("d", $("#hidUsingDateDefaultNum_Ajax").val(), 
                                        $("input[name=hidNouhinDay]").val()).substr(0,10);                    
                    $("input[name=hidUsingDay]").val(strUsingDate);
                    $("#htxtUsingDate").text(strUsingDate); 	
                    if(strUsingDate.length != 0){
                        $("#idUsingYear").val(strUsingDate.substr(0,4));                            
                        $("#idUsingMonth").val(strUsingDate.substr(5,2));
                        $("#idUsingDay").val(strUsingDate.substr(8,2));
                    }
                    afGetUsingDayYoubi_Syoki("idUsingYoubi");
                    afGetUsingDayYoubi_Syoki("idUsingYoubi2");
                }
                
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
        };

    // ajaxWait画面非表示化
    afAjaxWaitHide();
    //備考表示判定
    afMeisaiChange_BikoJudg();
}


<%
'************************************************************************
'*	JS関数名    : afSyukkaBlur
'*	機能概要    : 出荷数量変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afSyukkaBlur(vIdx) {

	var SyukkaQuantity = new String($("input[name=txtSyukkaQuantity]").eq(vIdx).val()).replace(/,/g, "");	//「,」カンマを削除
	$("input[name=txtSyukkaQuantity]").eq(vIdx).val(SyukkaQuantity)											//【出荷数量】テキストボックスにセット
	
	//--カンマ処理、小数3桁表示---------
	if(cfTextFormatNumber(frmMeisai.txtSyukkaQuantity[vIdx],7,3,1) == false || SyukkaQuantity == ""){
		$("input[name=hidMeisaiSyukkaSu]").eq(vIdx).val(SyukkaQuantity);
		return false;
	}else{
		var SyukkaQuantity = new String($("input[name=txtSyukkaQuantity]").eq(vIdx).val()).replace(/,/g, "");	//「,」カンマを削除
		$("input[name=hidMeisaiSyukkaSu]").eq(vIdx).val(SyukkaQuantity);										//【出荷数量】隠し項目にセット
	}

	return true;
}


<%
'************************************************************************
'*	JS関数名    : afSyukkaTankaBlur
'*	機能概要    : 出荷単価変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afSyukkaTankaBlur(vIdx) {
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*PC端末：単体修正する/しないの条件あり*************************************%>
	 //【単価修正する】選択
		if ($("input[name=rdoTankaSyusei]:checked").val()==1 || $("input[name=hidSoubaKbn]").eq(vIdx).val() == "2"){
			
			var ShiireTanka = $("input[name=txtTanka]").eq(vIdx).val();
			ShiireTanka = ShiireTanka.replace(/,/g, "");			     //「,」カンマを削除
			
			if(ShiireTanka == ""){
				var ShiireTanka = $("input[name=hidNomalTanka]").eq(vIdx).val();
			}
			
			//【出荷単価】隠し項目・ﾃｷｽﾄﾎﾞｯｸｽにセット
			$("input[name=hidMeisaiTanka]").eq(vIdx).val(ShiireTanka)
			$("input[name=txtTanka]").eq(vIdx).val(ShiireTanka);
			
			//--カンマ処理、小数3桁表示---------
			if(cfTextFormatNumber(frmMeisai.txtTanka[vIdx],7,2,1 ) == false ||  $("input[name=txtTanka]").eq(vIdx).val() == ""){return false;}
		}
	 //【単価修正しない】選択
		else{
			var ShiireTanka = $("font[name=fntTanka]").eq(vIdx).text();
			ShiireTanka = ShiireTanka.replace(/,/g, "");	             //「,」カンマを削除

			//【出荷単価】隠し項目にセット
			$("input[name=hidMeisaiTanka]").eq(vIdx).val(parseFloat(ShiireTanka));
		}
	<%Else
	'*PC端末以外：テキストボックス表示時のみ************************************%>

		var ShiireTanka = $("input[name=txtTanka]").eq(vIdx).val();
		ShiireTanka = ShiireTanka.replace(/,/g, "");			    //「,」カンマを削除
		
		//【出荷単価】隠し項目にセット
		$("input[name=hidMeisaiTanka]").eq(vIdx).val(ShiireTanka)

		//--カンマ処理、小数2桁表示---------
		if(cfTextFormatNumber(frmMeisai.hidMeisaiTanka[vIdx],7,2,1) == false ||  $("input[name=hidMeisaiTanka]").eq(vIdx).val() == ""){return false;}

		//【出荷単価】テキストボックスにセット
		$("input[name=txtTanka]").eq(vIdx).val($("input[name=hidMeisaiTanka]").eq(vIdx).val());

		var ShiireTanka = $("input[name=txtTanka]").eq(vIdx).val();
		ShiireTanka = ShiireTanka.replace(/,/g, "");			   //「,」カンマを削除

		//【出荷単価】隠し項目にセットし直し
		$("input[name=hidMeisaiTanka]").eq(vIdx).val(parseFloat(ShiireTanka));
	<%End If%>
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afTenpoTankaBlur
'*	機能概要    : 店舗単価変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afTenpoTankaBlur(vIdx) {

	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*PC端末：単体修正する/しないの条件あり**********************************************************%>
	 //【単価修正する】選択
		if ($("input[name=rdoTankaSyusei]:checked").val()==1 || $("input[name=hidSoubaKbn]").eq(vIdx).val() == "2"){
				var TenpoTanka =  $("input[name=txtTenpoTanka]").eq(vIdx).val();
			TenpoTanka = TenpoTanka.replace(/,/g, "");					      	//「,」カンマを削除
			
			//【店舗単価】隠し項目・ﾃｷｽﾄﾎﾞｯｸｽにセット
			$("input[name=hidMeisaiTenTanka]").eq(vIdx).val(TenpoTanka)
			$("input[name=txtTenpoTanka]").eq(vIdx).val(TenpoTanka);
			
			//--カンマ処理、小数3桁表示---------
			if(cfTextFormatNumber(frmMeisai.txtTenpoTanka[vIdx],7,2,1) == false || $("input[name=txtTenpoTanka]").eq(vIdx).val() == ""){return false;
			}else{
				if(!($("input[name=hidVMFLG]").eq(vIdx).val()=="1" && $("input[name=hidVMUPRt]").eq(vIdx).val() == 0)){
					//【店舗単価(固定値用)】隠し項目にセット
					$("input[name=hidNomalTenpoTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
				}
			}
		}
	 //【単価修正しない】選択
		else{
		
			var TenpoTanka =  $("font[name=fntTenpoTanka]").eq(vIdx).text();
			TenpoTanka = TenpoTanka.replace(/,/g, "");						   //「,」カンマを削除
			
			//【店舗単価】隠し項目にセット
			$("input[name=hidMeisaiTenTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
		
		}
	<%Else
	'*PC端末以外：テキストボックス表示時のみ**************************************%>
		var TenpoTanka = $("input[name=txtTenpoTanka]").eq(vIdx).val();
	    TenpoTanka = TenpoTanka.replace(/,/g, "");						 //「,」カンマを削除

		//【店舗単価】隠し項目にセット
		$("input[name=hidMeisaiTenTanka]").eq(vIdx).val(TenpoTanka)
		
		//--カンマ処理、小数2桁表示---------
		if(cfTextFormatNumber(frmMeisai.hidMeisaiTenTanka[vIdx],7,2,1) == false ||  $("input[name=hidMeisaiTanka]").eq(vIdx).val() == ""){return false;}
			
		//【店舗単価】テキストボックスにセット
		$("input[name=txtTenpoTanka]").eq(vIdx).val($("input[name=hidMeisaiTenTanka]").eq(vIdx).val());
	
		var TenpoTanka = $("input[name=txtTenpoTanka]").eq(vIdx).val();
	    TenpoTanka = TenpoTanka.replace(/,/g, "");					     //「,」カンマを削除

		//【店舗単価】隠し項目にセットし直し
		$("input[name=hidMeisaiTenTanka]").eq(vIdx).val(parseFloat(TenpoTanka));
	<%End If%>
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiKingakuKeisan
'*	機能概要    : 明細部金額計算処理
'*	引数        : vSyukkaQuantity:出荷数量、vSyukkaTanka:単価、vIdx:Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afMeisaiKingakuKeisan(vSyukkaQuantity, vSyukkaTanka,vIdx) {

	//【金額】
	var SyukkaMoney = parseFloat(vSyukkaQuantity) * parseFloat(vSyukkaTanka);
	SyukkaMoney = afRounding(SyukkaMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
	//【金額】隠し項目にセット
	$("input[name=hidMeisaiKingaku]").eq(vIdx).val(parseFloat(SyukkaMoney));
	
	//【金額】表示
	SyukkaMoney = cfChgNumToStr(SyukkaMoney,1);	//３桁区切り
    $("font[name=fntKingaku]").eq(vIdx).text(SyukkaMoney);

	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();

}


<%
'************************************************************************
'*	JS関数名    : afMeisaiTenpoKingakuKeisan
'*	機能概要    : 明細部店舗金額計算処理
'*	引数        : vSyukkaQuantity:出荷数量、vTenpoTanka:店舗単価、vIdx:Index
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afMeisaiTenpoKingakuKeisan(vSyukkaQuantity, vTenpoTanka,vIdx) {

	//【金額】
	var SyukkaMoney = parseFloat(vSyukkaQuantity) * parseFloat(vTenpoTanka);
	SyukkaMoney = afRounding(SyukkaMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
	//【金額】隠し項目にセット
	$("input[name=hidMeisaiTenKingaku]").eq(vIdx).val(parseFloat(SyukkaMoney));
	
	//【金額】表示
	SyukkaMoney = cfChgNumToStr(SyukkaMoney,1);	//３桁区切り
    $("font[name=fntTenpoKingaku]").eq(vIdx).text(SyukkaMoney);

	//伝票合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();

}

<%
'************************************************************************
'*	JS関数名    : afDenpyoKingaku_Saikeisan	
'*	機能概要    : 伝票合計金額再計算
'*	引数        : 
'*	備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'************************************************************************
%>
function afDenpyoKingaku_Saikeisan(){
	var xSotozeiSyokuzaiSum	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum	= 0	//非課税食材合計
	var xSotoSyokuzaiSum_Nyusyuka	= 0	//外税食材合計(入出荷予定伝票用)
	var xUtiSYokuzaiSum_Nyusyuka	= 0	//内税食材合計(入出荷予定伝票用)
	var xHiSyokuzaiSum_Nyusyuka		= 0	//非課税食材合計(入出荷予定伝票用)
	var xSyouhizeiRate

	//伝票合計金額(税抜)
	var xDenpyoGoukeiIn = 0
	for(var i = 0; i < 6 ; i++){
		if ($("input[name=hidZeiKbn]").eq(i).val() == 0){
			//【外税食材合計】-消費税区分=0 ---------------------------
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat($("input[name=hidMeisaiKingaku]").eq(i).val())
			xSotoSyokuzaiSum_Nyusyuka = parseFloat(xSotoSyokuzaiSum_Nyusyuka) +  parseFloat($("input[name=hidNyusyukaYotei_Kingaku]").eq(i).val())
		}else if(	$("input[name=hidZeiKbn]").eq(i).val() == "1"){
			//【内税食材合計】-消費税区分 =1 --------------------------→合計桁数処理にて合計単位で丸める
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding($("input[name=hidMeisaiKingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
			xUtiSYokuzaiSum_Nyusyuka =  parseFloat(xUtiSYokuzaiSum_Nyusyuka) + afRounding($("input[name=hidNyusyukaYotei_Kingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計】-消費税区分 =2-------------------------
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat($("input[name=hidMeisaiKingaku]").eq(i).val())
			xHiSyokuzaiSum_Nyusyuka =  parseFloat(xHiSyokuzaiSum_Nyusyuka) +  parseFloat($("input[name=hidNyusyukaYotei_Kingaku]").eq(i).val())
		}
	}
	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	xSotoSyokuzaiSum_Nyusyuka = afRounding(xSotoSyokuzaiSum_Nyusyuka,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidZeiTaisyoMoney]").val(xSotozeiSyokuzaiSum);
	$("input[name=hidZeiTaisyoMoney_Nyusyuka]").val(xSotoSyokuzaiSum_Nyusyuka);
		
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	xHiSyokuzaiSum_Nyusyuka = afRounding(xHiSyokuzaiSum_Nyusyuka,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//--------------------------------------------------------------------------------------------------------------------------------------------------
	
	//【外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	var xSotoSyouhizei_Nyusyuka =  parseFloat(xSotoSyokuzaiSum_Nyusyuka) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xSotoSyouhizei_Nyusyuka = afRounding(xSotoSyouhizei_Nyusyuka,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidSotoSyouhiMoney]").val(xGaizeiSyouhizei);
	$("input[name=hidSotoSyouhiMoney_Nyusyuka]").val(xSotoSyouhizei_Nyusyuka);
	
	//表示
	$("#SumGoldZei1").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / (parseFloat(100) +  parseFloat($("input[name=hidSetSyouhizei]").val()))
	xUtizeiSyouhizei = afRounding(xUtizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	var xUtiSyouhizei_Nyusyuka =  parseFloat(xUtiSYokuzaiSum_Nyusyuka) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / (parseFloat(100) +  parseFloat($("input[name=hidSetSyouhizei]").val()))
	xUtiSyouhizei_Nyusyuka = afRounding(xUtiSyouhizei_Nyusyuka,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidUtiSyouhizei]").val(xUtizeiSyouhizei);
	$("input[name=hidUtiSyouhizei_Nyusyuka]").val(xUtiSyouhizei_Nyusyuka)
	
	//【伝票合計金額(税込)】⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xGaizeiSyouhizei) +  parseFloat(xUtizeiSYokuzaiSum) +  parseFloat(xHikazeiSyokuzaiSum)
	var xDenpyoGoukeiIn_Nyusyuka =  parseFloat(xSotoSyokuzaiSum_Nyusyuka) +  parseFloat(xSotoSyouhizei_Nyusyuka) +  parseFloat(xUtiSYokuzaiSum_Nyusyuka) +  parseFloat(xHiSyokuzaiSum_Nyusyuka)
	
	//隠し項目にセット
	$("input[name=hidSumGoldIn]").val(xDenpyoGoukeiIn);
	$("input[name=hidSumGoldIn_Nyusyuka]").val(xDenpyoGoukeiIn_Nyusyuka);
	
	//表示
	$("#SumGoldIn").text(cfChgNumToStr(xDenpyoGoukeiIn,1));

	//【伝票合計金額(税抜)】⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xUtizeiSYokuzaiSum) -  parseFloat(xUtizeiSyouhizei) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldOut]").val(xDenpyoGoukeiOut);
	//表示
	$("#SumGoldOut").text(cfChgNumToStr(xDenpyoGoukeiOut,1));
}

<%
'************************************************************************
'*	JS関数名    : afTenpoDenpyoKingaku_Saikeisan	
'*	機能概要    : 店舗伝票合計金額再計算
'*	引数        : 
'*	備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'************************************************************************
%>
function afTenpoDenpyoKingaku_Saikeisan(){
	var xSotozeiSyokuzaiSum	= 0	//外税食材合計
	var xUtizeiSYokuzaiSum	= 0	//内税食材合計
	var xHikazeiSyokuzaiSum	= 0	//非課税食材合計
	var xSotoSyokuzaiSum_Nyusyuka	= 0	//外税食材合計(入出荷予定伝票用)
	var xUtiSYokuzaiSum_Nyusyuka	= 0	//内税食材合計(入出荷予定伝票用)
	var xHiSyokuzaiSum_Nyusyuka		= 0	//非課税食材合計(入出荷予定伝票用)
	var xSyouhizeiRate

	//伝票合計金額(税抜)
	var xDenpyoGoukeiIn = 0
	for(var i = 0; i < 6 ; i++){
		if ($("input[name=hidZeiKbn]").eq(i).val() == 0){
			//【店舗外税食材合計】--消費税区分=0 ---------------------------
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat($("input[name=hidMeisaiTenKingaku]").eq(i).val())
			xSotoSyokuzaiSum_Nyusyuka = parseFloat(xSotoSyokuzaiSum_Nyusyuka) +  parseFloat($("input[name=hidNyusyukaYotei_TenKingaku]").eq(i).val())
		}else if(	$("input[name=hidZeiKbn]").eq(i).val() == "1"){
			//【店舗内税食材合計】--消費税区分 =1 --------------------------→合計桁数処理にて合計単位で丸める
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding($("input[name=hidMeisaiTenKingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
			xUtiSYokuzaiSum_Nyusyuka =  parseFloat(xUtiSYokuzaiSum_Nyusyuka) + afRounding($("input[name=hidNyusyukaYotei_TenKingaku]").eq(i).val(),Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【店舗非課税食材合計】--消費税区分 =2-------------------------
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat($("input[name=hidMeisaiTenKingaku]").eq(i).val())
			xHiSyokuzaiSum_Nyusyuka =  parseFloat(xHiSyokuzaiSum_Nyusyuka) +  parseFloat($("input[name=hidNyusyukaYotei_TenKingaku]").eq(i).val())
		}
	}
	
	//【店舗外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	xSotoSyokuzaiSum_Nyusyuka = afRounding(xSotoSyokuzaiSum_Nyusyuka,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidTenZeiTaisyoMoney]").val(xSotozeiSyokuzaiSum);
	$("input[name=hidTenZeiTaisyoMoney_Nyusyuka]").val(xSotoSyokuzaiSum_Nyusyuka);
		
	//【店舗非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	xHiSyokuzaiSum_Nyusyuka = afRounding(xHiSyokuzaiSum_Nyusyuka,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//--------------------------------------------------------------------------------------------------------------------------------------------------
	
	//【店舗外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	var xSotoSyouhizei_Nyusyuka =  parseFloat(xSotoSyokuzaiSum_Nyusyuka) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xSotoSyouhizei_Nyusyuka = afRounding(xSotoSyouhizei_Nyusyuka,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidTenSotoSyouhiMoney]").val(xGaizeiSyouhizei);
	$("input[name=hidTenSotoSyouhiMoney_Nyusyuka]").val(xSotoSyouhizei_Nyusyuka);
	
	//表示
	$("#SumGoldZei1_Tenpo").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【店舗内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / ( parseFloat(100) +  parseFloat($("input[name=hidSetSyouhizei]").val()))
	xUtizeiSyouhizei = afRounding(xUtizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	var xUtiSyouhizei_Nyusyuka =  parseFloat(xUtiSYokuzaiSum_Nyusyuka) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / ( parseFloat(100) +  parseFloat($("input[name=hidSetSyouhizei]").val()))
	xUtiSyouhizei_Nyusyuka = afRounding(xUtiSyouhizei_Nyusyuka,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidTenUtiSyouhizei]").val(xUtizeiSyouhizei);
	$("input[name=hidTenUtiSyouhizei_Nyusyuka]").val(xUtiSyouhizei_Nyusyuka);
	
	
	//【店舗伝票合計金額(税込)】⇒ 外税食材合計 + 外税消費税 + 内税食材合計 + 非課税食材合計
	var xDenpyoGoukeiIn =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xGaizeiSyouhizei) +  parseFloat(xUtizeiSYokuzaiSum) +  parseFloat(xHikazeiSyokuzaiSum)
	var xDenpyoGoukeiIn_Nyusyuka =  parseFloat(xSotoSyokuzaiSum_Nyusyuka) +  parseFloat(xSotoSyouhizei_Nyusyuka) +  parseFloat(xUtiSYokuzaiSum_Nyusyuka) +  parseFloat(xHiSyokuzaiSum_Nyusyuka)
	
	//隠し項目にセット
	$("input[name=hidSumGoldIn_Tenpo]").val(xDenpyoGoukeiIn);
	$("input[name=hidSumGoldIn_Tenpo_Nyusyuka]").val(xDenpyoGoukeiIn_Nyusyuka);
	
	//表示
	$("#SumGoldIn_Tenpo").text(cfChgNumToStr(xDenpyoGoukeiIn,1));
	
	
	//【店舗伝票合計金額(税抜)】⇒ 外税食材合計 + 内税食材合計 - 内税消費税 + 非課税食材合計
	xDenpyoGoukeiOut =  parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xUtizeiSYokuzaiSum) -  parseFloat(xUtizeiSyouhizei) +  parseFloat(xHikazeiSyokuzaiSum)
	//隠し項目にセット
	$("input[name=hidSumGoldOut_Tenpo]").val(xDenpyoGoukeiOut);
	//表示
	$("#SumGoldOut_Tenpo").text(cfChgNumToStr(xDenpyoGoukeiOut,1));
	
}

<%
'************************************************************************
'*	JS関数名    : afTankaSyuuseiJudge
'*	機能概要    : 単価項目判断(ラベル/テキストボックス)
'*	引数        : xFlg 0:単価修正する/しない変更時、1:食材追加時
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afTankaSyuuseiJudge(xFlg) {
	if (xFlg == 0){
	//単価修正しない
	if ($("input[name=rdoTankaSyusei]:checked").val()==0){
		for(var i = 0 ; i <  6 ; i++){
			if($("input[name=hidMeisaiKoushin]").eq(i).val() != "9"){
				if(!($("input[name=hidSyokuchiKbn]").eq(i).val() == "1" && $("input[name=hidDataPhase]").val() == <% = CON_DATA_NONE%>)){
					if($("input[name=txtTanka]").eq(i).val() != $("font[name=fntTanka]").eq(i).text()){
							if (!confirm("元の単価情報に戻りますが、よろしいですか？")){
								$("#rdoTankaSyusei_1").attr("checked","checked");
								return;
							}else{break;}
					}else if($("input[name=txtTenpoTanka]").eq(i).val() != $("font[name=fntTenpoTanka]").eq(i).text()){
							if (!confirm("元の単価情報に戻りますが、よろしいですか？")){
								$("#rdoTankaSyusei_1").attr("checked","checked");
								return;
							}else{break;}
					}
				}
		}}
	}}
	
	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidMeisaiKoushin]").eq(i).val() != "9"){
		
				//単価修正しない
				if ($("input[name=rdoTankaSyusei]:checked").val()==0){
					if(!($("input[name=hidSyokuchiKbn]").eq(i).val() == "1" && $("input[name=hidDataPhase]").val() == <% = CON_DATA_NONE%>)){
						$("input[name=txtTanka]").eq(i).val($("font[name=fntTanka]").eq(i).text())
						$("input[name=txtTenpoTanka]").eq(i).val($("font[name=fntTenpoTanka]").eq(i).text())
					}
	
					if($("input[name=hidSoubaKbn]").eq(i).val() != "2"){
						//【出荷単価】・【店舗単価】ラベル表示
						$("font[name=fntTanka]").eq(i).css("display", "block");
						$("input[name=txtTanka]").eq(i).css("display", "none");
						$("font[name=fntTenpoTanka]").eq(i).css("display", "block");
						$("input[name=txtTenpoTanka]").eq(i).css("display", "none");
						$("input[name=hidTankaHensyuFlg]").val("0");
					}else{
						$("font[name=fntTanka]").eq(i).css("display", "none");
						$("input[name=txtTanka]").eq(i).css("display", "block");
						$("font[name=fntTenpoTanka]").eq(i).css("display", "none");
						$("input[name=txtTenpoTanka]").eq(i).css("display", "block");
						$("input[name=hidTankaHensyuFlg]").val("1");
					}
				}
				//単価修正する
				else{
					//【出荷単価】・【店舗単価】テキスト表示
					$("font[name=fntTanka]").eq(i).css("display", "none");
					$("input[name=txtTanka]").eq(i).css("display", "block");
					$("font[name=fntTenpoTanka]").eq(i).css("display", "none");
					$("input[name=txtTenpoTanka]").eq(i).css("display", "block");
					$("input[name=hidTankaHensyuFlg]").val("1");
				}
				
				//$("input[name=txtTanka]").eq(i).css("color","");
				//$("input[name=txtTenpoTanka]").eq(i).css("color","");
				//$("font[name=fntTanka]").eq(i).css("color","");
				//$("font[name=fntTenpoTanka]").eq(i).css("color","");
				
				if($("input[name=txtTanka]").eq(i).val() != "2"){
				if(afSyukkaBlur(i)){
					if(afSyukkaTankaBlur(i)){
						if(afTenpoTankaBlur(i)){
							var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(i).val();       //数量
							var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(i).val();          //単価
							var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(i).val();	   //店舗単価
				
							afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,i)
						//	if($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1"){
								afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,i)
						//	}
				}}}
			    }
		}
	}
}


<%
'************************************************************************
'*	JS関数名    : afGetShiirebiYoubi
'*	機能概要    : 曜日取得(納品日、売上日、ﾋﾟｯｷﾝｸﾞ日)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

'【納品日】%>
function afGetNouhinbiYoubi() {

	// 納品日の曜日取得
	cfSetWeekdayName_ById("idNouhinYear","idNouhinMonth","idNouhinDay","idNouhinbiYoubi");

	//納品日隠し項目セット
	$("input[name=hidNouhinDay]").val($("#idNouhinYear").val() + "/" + $("#idNouhinMonth").val() + "/" + $("#idNouhinDay").val());
	
	//消費税率表示判断
	afGetSyouhizeiRate()
	//消費税ラベル判断
	afChangeSyouhizeiLabel()
	
	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
	
	//店舗合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();
}
<%
'【売上日】%>
function afGetUriagebiYoubi() {

	// 売上日の曜日取得
	cfSetWeekdayName_ById("idUriageYear","idUriageMonth","idUriageDay","idUriagebiYoubi");
	
	// 売上日隠し項目セット
	$("input[name=hidUriageDay]").val($("#idUriageYear").val() + "/" + $("#idUriageMonth").val() + "/" + $("#idUriageDay").val());
	
	//消費税率表示判断
	afGetSyouhizeiRate()
	//消費税ラベル判断
	afChangeSyouhizeiLabel()
	
	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
						
	//店舗合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();
	
	//コメント・確定ボタン制御
	afKakutei_Comment();

	return true;
}
<%
'【ﾋﾟｯｷﾝｸﾞ日】%>
function afGetPikkingbiYoubi() {

	// ﾋﾟｯｷﾝｸﾞ日の曜日取得
	cfSetWeekdayName_ById("idPikkingYear","idPikkingMonth","idPikkingDay","idPikkingbiYoubi");
	
	if ($("#idPikkingYear").val() == ""){
		// ﾋﾟｯｷﾝｸﾞ日隠し項目セット
		$("input[name=hidPikkingDay]").val("");
	}else{
		// ﾋﾟｯｷﾝｸﾞ日隠し項目セット
		$("input[name=hidPikkingDay]").val($("#idPikkingYear").val() + "/" + $("#idPikkingMonth").val() + "/" + $("#idPikkingDay").val());
	}
	return true;
}

<%
'【使用日　日付】%>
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
'【使用日　曜日】%>
function afGetUsingDayYoubi() {

    // 使用日の曜日取得
    cfSetWeekdayName_ById("idUsingYear","idUsingMonth","idUsingDay","idUsingYoubi");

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
'*	JS関数名    : afGetShiirebiYoubi
'*	機能概要    : 曜日取得(納品日、売上日、ﾋﾟｯｷﾝｸﾞ日)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
'【納品日】%>
function afGetNouhinbiYoubi_Syoki(xNouhinYoubiId) {

	// 納品日の曜日取得
	cfSetWeekdayName_ById("idNouhinYear","idNouhinMonth","idNouhinDay",xNouhinYoubiId);

	return true;
}
<%
'【売上日】%>
function afGetUriagebiYoubi_Syoki(xUriageYoubiId) {

	// 売上日の曜日取得
	cfSetWeekdayName_ById("idUriageYear","idUriageMonth","idUriageDay",xUriageYoubiId);

	return true;
}
<%
'【ﾋﾟｯｷﾝｸﾞ日】%>
function afGetPikkingbiYoubi_Syoki(xPikkingYoubiId) {

	// ﾋﾟｯｷﾝｸﾞ日の曜日取得
	cfSetWeekdayName_ById("idPikkingYear","idPikkingMonth","idPikkingDay",xPikkingYoubiId);

	
	return true;
}
<%
'【使用日　曜日】%>
function afGetUsingDayYoubi_Syoki(xUsingDayYoubiId) {

    // 使用日の曜日取得
    cfSetWeekdayName_ById("idUsingYear","idUsingMonth","idUsingDay",xUsingDayYoubiId);

    return true;
}
<%
'************************************************************************
'*	JS関数名    : afGetSyouhizeiRate
'*	機能概要    : 消費税率表示判断
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afGetSyouhizeiRate() {
	//消費税率取得
	 if($("input[name=hidNouhinDay]").val() < $("input[name=hidSyouhiStartDay]").val() && 
	    $("input[name=hidSyouhiStartDay]").val() <= $("input[name=hidUriageDay]").val()){
		<%'納品日<新消費税開始日<=売上日%>
	    
	    if($("input[name=hidSyouhiStartDay]").val() <=  $("input[name=hidUriageDay]").val()){
	 		//新消費税
	 		var xSyouhizeiRate = $("input[name=hidNewSyouhizei]").val(); 
	 		$("#rdoSyouhiRate_1").attr("checked","checked");

		 }else{
		 	//旧消費税
	 		var xSyouhizeiRate = $("input[name=hidOldSyouhizei]").val(); 
	 		$("#rdoSyouhiRate_0").attr("checked","checked");
		 }
	    
	    //消費税にセット
	    $("input[name=hidSetSyouhizei]").val(xSyouhizeiRate);
	    $("input[name=hidGenSyouhizei]").val(xSyouhizeiRate);

	 }else{
	 	if($("input[name=hidSyouhiStartDay]").val() <=  $("input[name=hidUriageDay]").val()){
	 		//新消費税
	 		var xSyouhizeiRate = $("input[name=hidNewSyouhizei]").val(); 
		}else{
			//旧消費税
	 		var xSyouhizeiRate = $("input[name=hidOldSyouhizei]").val(); 
		 }
	   //消費税にセット
	    $("input[name=hidSetSyouhizei]").val(xSyouhizeiRate);
	    $("input[name=hidGenSyouhizei]").val(xSyouhizeiRate);

	 }
	return true;
}

<%
'************************************************************************
'*	JS関数名    : afChangeSyouhizeiLabel
'*	機能概要    : 消費税ラベル判断
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>

function afChangeSyouhizeiLabel() {

	 if($("input[name=hidNouhinDay]").val() < $("input[name=hidSyouhiStartDay]").val() && 
	    $("input[name=hidSyouhiStartDay]").val() <= $("input[name=hidUriageDay]").val()){
		<%'納品日<新消費税開始日<=売上日%>
	    
	     //【消費税率】ラジオボタン：表示
		 <%'PC端末
		 If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			   <%If apAllTeiseiFlg Then %>
			   		$(".syouhizei_display").css("display","block");
			   		$(".syouhizei_lbldisplay").css("display","none");
			   <%Else%>
			   		$(".syouhizei_display").css("display","none");
			   		$(".syouhizei_lbldisplay").css("display","block");
			   		$("#idSyouhizeiritu_Now").text($("input[name=hidSetSyouhizei]").val() + "%")
			   <%End If%>
			   
	 			//外税消費税(○%)表示
	 			$(".HedderSumGoldZei1").text("(" + $("input[name=hidSetSyouhizei]").val() + "%)");

		  <%'ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ端末
		  Else %>
		  	   <%If apAllTeiseiFlg Then %>
		  	  	 	$(".syouhizei_display").css("display","block");
			   		$(".syouhizei_lbldisplay").css("display", "block");
					$("#idSyouhizeiritu_Now_hanei").text($("input[name=hidSetSyouhizei]").val() + "%")
			   <%Else%>
			   		$(".syouhizei_display").css("display","none");
			   		$("#idSyouhizeiritu_Now_hanei").text($("input[name=hidSetSyouhizei]").val() + "%")
			   <%End If%>
		  <%End If %>
	 }else{
		//【消費税率】ラジオボタン：非表示
		 $(".syouhizei_display").css("display","none");
		 $(".syouhizei_lbldisplay").css("display","none");
		 
		 //外税消費税(○%)非表示
	   	$(".HedderSumGoldZei1").text("");
	 }
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_ScreenTransition
'*	機能概要    : 画面遷移前の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 8. 1 画面遷移前確認ﾒｯｾｰｼﾞ追加・返品伝票数量ﾏｲﾅｽ入力ﾁｪｯｸ追加 by安田
'************************************************************************
%>
function asCheckInput_ScreenTransition(){
	<%If apTankaSyuseiFlg = "1" Then%>
		return true;
	<%End If%>
	
	//▼【企業名】「選択なし」以外を選択
	if($("#idKigyoSelector").val() != "0"){
		//入力内容が破棄されますが、よろしいですか？";
	    if (!confirm("<% = MSG_COMF008%>")){return false;}
	}	
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_TuikaSyokuzai
'*	機能概要    : 検索条件入力部の入力チェック(追加食材選択押下時)
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function asCheckInput_TuikaSyokuzai(){

	//▼【企業名】「選択なし」項目選択
	if($("#idKigyoSelector").val() == "0"){
		alert("企業名を選択して下さい。")
		$("#idKigyoSelector").focus();
		return false;
	}

	//▼【店舗】「選択なし」項目選択
	if(	$("#idTenpoSelector").val() == "0"){
		alert("店舗を選択して下さい。")
		$("#idTenpoSelector").focus();
		return false;
	}

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Hedder
'*	機能概要    : 伝票ヘッダー部の入力チェック(確定押下時)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
'*              : Rev 18. 6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function asCheckInput_Hedder(){

	//---------------------------------------------------
	// ヘッダー部
	//---------------------------------------------------
	<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
		//▼【企業名】「選択なし」項目選択
		if($("#idKigyoSelector").val() == "0"){
			alert("企業名を選択して下さい。")
			$("#idKigyoSelector").focus();
			return false;
		}

		//▼【店舗】「選択なし」項目選択
		if(	$("input[name=hidTenpoCD]").val() == "0"){
			alert("店舗を選択して下さい。")
			$("#idTenpoSelector").focus();
			return false;
		}
		
		//▼【部門】「選択なし」項目選択
		if($("#idBumonSelector").children().length != 1 && $("#idBumonSelector option:selected").val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "部門")%>');
			$("#idBumonSelector").focus();
			return false;
		}
		
		//-【元伝票番号】-----------------------------------------
				
		//名称SQLチェック
		cfValidateSQL_ById("selDenpyomoto");
		
		//数値チェック
		if (cfValidateIsCode_ById("selDenpyomoto",1)==false){return false;}
		
		//桁数チェック
		if (!cfValidateHankakuLength_ById("selDenpyomoto",8)) {return false;}
		
		//-【納品日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idNouhinYear","idNouhinMonth","idNouhinDay")) {return false;}
			
		//-【売上日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idUriageYear","idUriageMonth","idUriageDay")) {return false;}
			
		if( $("#idPikkingYear").val() != "" || $("#idPikkingMonth").val() != ""  || $("#idPikkingDay").val() != "" ){
			//-【ﾋﾟｯｷﾝｸﾞ日】-----------------------------------------
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idPikkingYear","idPikkingMonth","idPikkingDay")) {return false;}
		}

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
		        //納品日以降の設定かチェック
		        if(!cfValidateDateCompare_ByVal($("#idNouhinYear").val(),$("#idNouhinMonth").val(),$("#idNouhinDay").val(),
                                                $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                    ){
		            alert("使用日には納品日以降を設定してください。");
		            $("#idUsingYear").focus();
		            return false;
		        }
		    }
		}

	<%Else%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then 'PC端末ログイン時%>
		
			//-【売上日】-----------------------------------------
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idUriageYear","idUriageMonth","idUriageDay")) {return false;}
			
			if( $("#idPikkingYear").val() != "" || $("#idPikkingMonth").val() != ""  || $("#idPikkingDay").val() != "" ){
				//-【ﾋﾟｯｷﾝｸﾞ日】-----------------------------------------
				//日付の妥当性チェック
				if (!cfValidateIsDate_ById("idPikkingYear","idPikkingMonth","idPikkingDay")) {return false;}
			}
			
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
			        //納品日以降の設定かチェック
			        if(!cfValidateDateCompare_ByVal($("#idNouhinYear").val(),$("#idNouhinMonth").val(),$("#idNouhinDay").val(),
                                                    $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                        ){
			            alert("使用日には納品日以降を設定してください。");
			            $("#idUsingYear").focus();
			            return false;
			        }
			    }
			}

		<%End If%>
	<%End If%>
	
	//-【伝票合計金額(税込)】-----------------------------------------
	if ($("input[name=hidSumGoldIn]").val() > 99999999 || $("input[name=hidSumGoldIn]").val() < -99999999 ){
		alert("明細金額の制限を越えています。")
		return false;
	}

	//-【店舗伝票合計金額(税込)】-----------------------------------------
	if ($("input[name=hidSumGoldIn_Tenpo]").val() > 99999999 || $("input[name=hidSumGoldIn_Tenpo]").val() < -99999999 ){
		alert("明細金額の制限を越えています。");
		return false;
	}
	
	//-【備考】-----------------------------------------
	if($(".desiplay_biko").css("display") == "block"){
		//名称SQLチェック
		cfValidateSQL_ById("txtBikou");
		//桁数チェック
		if (cfValidateLength_ById("txtBikou",100)==false){return false;}
	}

    <%'科目チェック'%>
    if($("#idKamokuSelector").val() == null){
        alert("科目リストが読み込まれていないため、確定できません。");
        return false;
    }
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput_Meisai
'*	機能概要    : 伝票明細部の入力チェック(確定押下時)
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14. 8. 1 画面遷移前確認ﾒｯｾｰｼﾞ追加・返品伝票数量ﾏｲﾅｽ入力ﾁｪｯｸ追加 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'************************************************************************
%>
function asCheckInput_Meisai(){
	var xSumSyukkasu
	xSumSyukkasu = 0
	//---------------------------------------------------
	// 明細部
	//---------------------------------------------------
	
	/* 共通 **********************************************/
	
	if($("input[name=hidMeisaiKoushin]").eq(0).val() == "9"){
		alert("明細を入力してください。");
		return false;
	}
	
	//明細に入力されている分、Loop
	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidMeisaiKoushin]").eq(i).val() != "9"){
			//-【出荷数量】-----------------------------------------
			//名称SQLチェック
			cfValidateSQL(frmMeisai.hidMeisaiSyukkaSu[i]);
			cfValidateSQL(frmMeisai.txtSyukkaQuantity[i]);
			
			//ブランクチェック(必須チェック)
			if (cfValidateIsBlank(frmMeisai.hidMeisaiSyukkaSu[i],"出荷数量")==false){
				$("input[name=txtSyukkaQuantity]").eq(i).focus();
				return false;
			}
			
			//桁数チェック(整数部7桁、小数部3桁)+数値チェック
			if (!cfValidateIsNumeric2(frmMeisai.hidMeisaiSyukkaSu[i],7,3)){
			$("input[name=txtSyukkaQuantity]").eq(i).focus();
			return false;}
			
			//返品伝票時
			if($("input[name=hidDenKbn]").val()=="1"){
				//マイナスチェック
				if ($("input[name=hidMeisaiSyukkaSu]").eq(i).val().charAt(0)=="-") {
					alert("<% = COL_MEG_HENPIN_MINUS%>");
					$("input[name=txtSyukkaQuantity]").eq(i).focus();
					return false;
				}
			}
			
			//-【出荷単価】-----------------------------------------
			//名称SQLチェック
			cfValidateSQL(frmMeisai.hidMeisaiTanka[i]);
			cfValidateSQL(frmMeisai.txtTanka[i]);
			
			//ブランクチェック(必須チェック)
			if (cfValidateIsBlank(frmMeisai.hidMeisaiTanka[i],"単価")==false){
				$("input[name=txtTanka]").eq(i).focus();
				return false;}
						
			//桁数チェック(整数部7桁、小数部2桁)
			if ( cfValidateIsNumeric2(frmMeisai.hidMeisaiTanka[i],7,2) ==false){
			$("input[name=txtTanka]").eq(i).focus();
			return false;}
			
			//マイナスチェック
			if (!cfValidateMinus(frmMeisai.hidMeisaiTanka[i])){
			$("input[name=txtTanka]").eq(i).focus();
			return false;}
			
			//マスタ単価チェック
			if($("input[name=hidSoubaKbn]").eq(i).val() != "2" && $("input[name=hidDelSyokuzaiFlg]").eq(i).val() != "1"){
				//ゼロチェック
				if($("input[name=hidHacchuKigyoCD]").val() == "0" && $("input[name=hidMeisaiTanka]").eq(i).val() <= 0){
						alert("単価は0以下の入力は不可です。");
						$("input[name=txtTanka]").eq(i).focus();
						return false;
				}
			
				var xTankaErrFlg=false;
				var jInputTanka=Number($("input[name=hidMeisaiTanka]").eq(i).val());
				if (jInputTanka==Number($("input[name=hidMTanka]").eq(i).val()))       { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka]").eq(i).val()))  { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka1]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka2]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka3]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka4]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka5]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka6]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka7]").eq(i).val())) { xTankaErrFlg=true; }
				if (jInputTanka==Number($("input[name=hidMasterTanka8]").eq(i).val())) { xTankaErrFlg=true; }
				if ($("input[name=hidIsanKeshiFlg]").val()== "1"){
					if (jInputTanka==Number($("input[name=hidIsanTanka]").eq(i).val())) { xTankaErrFlg=true; }	//違算
				}
				if (xTankaErrFlg==false){
					alert("マスタに登録されていない単価は入力できません");
					$("input[name=txtTanka]").eq(i).focus();
					return false;
				}
			}
		
			//-【出荷金額】-----------------------------------------
			//桁数チェック
			if(($("input[name=hidMeisaiKingaku]").eq(i).val() < -99999999) || (99999999 < $("input[name=hidMeisaiKingaku]").eq(i).val())){
				alert("明細金額の制限を越えています。");
				return false;
			}
			
			//-【店舗単価】-----------------------------------------
			//名称SQLチェック
			cfValidateSQL(frmMeisai.hidMeisaiTenTanka[i]);
			cfValidateSQL(frmMeisai.txtTenpoTanka[i]);

			//ブランクチェック(必須チェック)
			if (cfValidateIsBlank(frmMeisai.hidMeisaiTenTanka[i],"店舗単価")==false){
			$("input[name=txtTenpoTanka]").eq(i).focus();
			return false;}

			//桁数チェック(整数部7桁、小数部2桁)
			if ( cfValidateIsNumeric2(frmMeisai.hidMeisaiTenTanka[i],7,2) ==false){
			$("input[name=txtTenpoTanka]").eq(i).focus();
			return false;}

			//マイナスチェック
			if (!cfValidateMinus(frmMeisai.hidMeisaiTenTanka[i])){
			$("input[name=txtTenpoTanka]").eq(i).focus();
			return false;}
			
			if($("input[name=hidSoubaKbn]").eq(i).val() != "2" && $("input[name=hidDelSyokuzaiFlg]").eq(i).val() != "1"){
			if($("input[name=hidFCKbn]").val()=="1"){
				//ゼロチェック
				if($("input[name=hidHacchuKigyoCD]").val() == "0" && $("input[name=hidMeisaiTenTanka]").eq(i).val() <= 0){
					alert("店舗単価は0以下の入力は不可です。");
					$("input[name=txtTenpoTanka]").eq(i).focus();
					return false;
				}

				//マスタ単価チェック
				xTankaErrFlg=false;
//				jInputTanka=cfChgStrToNum($("input[name=hidMeisaiTenTanka]").eq(i).val());
				//小数第3位を四捨五入して小数第2位にするように修正
				jInputTanka = afRounding(cfChgStrToNum($("input[name=hidMeisaiTenTanka]").eq(i).val())*100,1,0)/100;
				if (jInputTanka==cfChgStrToNum($("input[name=hidTenpoTanka_M]").eq(i).val())){ xTankaErrFlg=true; }

				if ($("input[name=hidVMTekiFlg]").eq(i).val() == "1") {
				// 店舗単価設定を利用する場合
					jChkTanka = afGetTenpoTanka($("input[name=hidMeisaiTanka]").eq(i).val()
												, $("input[name=hidVMTekiFlg]").eq(i).val()
												, $("input[name=hidMasterTenTanka1]").eq(i).val()
												, $("input[name=hidVMTekiFlg]").eq(i).val()
												, $("input[name=hidVMUPRt]").eq(i).val()
												, $("input[name=hidVMUPKn]").eq(i).val()
												, $("input[name=hidVMHasuKbn]").eq(i).val()
												, $("input[name=hidVMHsuketa]").eq(i).val());
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
					jChkTanka = afGetTenpoTanka($("input[name=hidMeisaiTanka]").eq(i).val()
												, $("input[name=hidMasterTenKbn2]").eq(i).val()
												, $("input[name=hidMasterTenTanka2]").eq(i).val()
												, $("input[name=hidVMTekiFlg]").eq(i).val()
												, $("input[name=hidVMUPRt]").eq(i).val()
												, $("input[name=hidVMUPKn]").eq(i).val()
												, $("input[name=hidVMHasuKbn]").eq(i).val()
												, $("input[name=hidVMHsuketa]").eq(i).val());
					if (jInputTanka==jChkTanka){ xTankaErrFlg=true; }
					jChkTanka = afGetTenpoTanka($("input[name=hidMeisaiTanka]").eq(i).val()
												, $("input[name=hidMasterTenKbn3]").eq(i).val()
												, $("input[name=hidMasterTenTanka3]").eq(i).val()
												, $("input[name=hidVMTekiFlg]").eq(i).val()
												, $("input[name=hidVMUPRt]").eq(i).val()
												, $("input[name=hidVMUPKn]").eq(i).val()
												, $("input[name=hidVMHasuKbn]").eq(i).val()
												, $("input[name=hidVMHsuketa]").eq(i).val());
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
					jChkTanka = afGetTenpoTanka($("input[name=hidMeisaiTanka]").eq(i).val()
											, $("input[name=hidMasterTenKbn4]").eq(i).val()
											, $("input[name=hidMasterTenTanka4]").eq(i).val()
											, $("input[name=hidVMTekiFlg]").eq(i).val()
											, $("input[name=hidVMUPRt]").eq(i).val()
											, $("input[name=hidVMUPKn]").eq(i).val()
											, $("input[name=hidVMHasuKbn]").eq(i).val()
											, $("input[name=hidVMHsuketa]").eq(i).val());
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
				} else {
					// 従来の単価計算の場合
					switch(Number($("input[name=hidMasterTenKbn1]").eq(i).val())){
						case 0:
							jChkTanka=afRounding(Number($("input[name=hidMeisaiTanka]").eq(i).val())*(1+Number($("input[name=hidMasterTenTanka1]").eq(i).val()/100))*100,1,0)/100;
							break;
						case 1:
							jChkTanka=cfChgStrToNum($("input[name=hidMeisaiTanka]").eq(i).val())+Number($("input[name=hidMasterTenTanka1]").eq(i).val());
							break;
						default :
							jChkTanka = cfChgStrToNum($("input[name=hidMasterTenTanka1]").eq(i).val());
					}
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
					switch(Number($("input[name=hidMasterTenKbn2]").eq(i).val())) {
						case 0:
							jChkTanka=afRounding(Number($("input[name=hidMeisaiTanka]").eq(i).val())*(1+Number($("input[name=hidMasterTenTanka2]").eq(i).val()/100))*100,1,0)/100;
							break;
						case 1:
							jChkTanka=Number($("input[name=hidMeisaiTanka]").eq(i).val())+Number($("input[name=hidMasterTenTanka2]").eq(i).val());
							break;
						default :
							jChkTanka = cfChgStrToNum($("input[name=hidMasterTenTanka2]").eq(i).val());
					}
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
					switch(Number($("input[name=hidMasterTenKbn3]").eq(i).val())) {
						case 0:
							jChkTanka=afRounding(Number($("input[name=hidMeisaiTanka]").eq(i).val())*(1+Number($("input[name=hidMasterTenTanka3]").eq(i).val()/100))*100,1,0)/100;
							break;
						case 1:
							jChkTanka=Number($("input[name=hidMeisaiTanka]").eq(i).val())+Number($("input[name=hidMasterTenTanka3]").eq(i).val());
							break;
						default :
							jChkTanka = cfChgStrToNum($("input[name=hidMasterTenTanka3]").eq(i).val())
					}
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }	
					switch(Number($("input[name=hidMasterTenKbn4]").eq(i).val())) {
						case 0:
							jChkTanka=afRounding(Number($("input[name=hidMeisaiTanka]").eq(i).val())*(1+Number($("input[name=hidMasterTenTanka4]").eq(i).val()/100))*100,1,0)/100;
							break;
						case 1:
							jChkTanka=Number($("input[name=hidMeisaiTanka]").eq(i).val())+Number($("input[name=hidMasterTenTanka4]").eq(i).val());
							break;
						default :
							jChkTanka = cfChgStrToNum($("input[name=hidMasterTenTanka4]").eq(i).val());
					}
				}

				if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				jChkTanka = $("input[name=hidMasterTenTanka5]").eq(i).val();
				if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				jChkTanka = $("input[name=hidMasterTenTanka6]").eq(i).val();
				if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				jChkTanka = $("input[name=hidMasterTenTanka7]").eq(i).val();
				if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				jChkTanka = $("input[name=hidMasterTenTanka8]").eq(i).val();
				if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				if ($("input[name=hidIsanKeshiFlg]").val()== "1"){
					jChkTanka = $("input[name=hidIsanTenTanka]").eq(i).val();
					if (jInputTanka==jChkTanka) { xTankaErrFlg=true; }
				}
				
				//マスタ単価自動反映
				if ($("#hidMstTankaHaneiKbn").val()==1) {
					jChkTanka = $("input[name=hidMotoNyuTTanka]").eq(i).val();
					if (jInputTanka==jChkTanka){
						xTankaErrFlg = true;
					}
				}
				if (xTankaErrFlg == false) {
					alert("マスタに登録されていない店舗単価は入力できません。");
					$("input[name=txtTenpoTanka]").eq(i).focus();
					return false;
				}
			}}

			//-【店舗金額】-----------------------------------------
			//桁数チェック
			if(($("input[name=hidMeisaiTenKingaku]").eq(i).val() < -99999999) || (99999999 < $("input[name=hidMeisaiTenKingaku]").eq(i).val())){
				alert("明細金額の制限を越えています。");
				return false;
			}
            
			<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then%>
			if( $("#hidSoftoMeritUseFlg").val() == "1" ){
			    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then 'PC%>
			        //-【食種】-----------------------------------------
			        //名称SQLチェック	
			        cfValidateSQL(frmMeisai.txtShokusyu[i]);
			        //桁数チェック(整数部7桁、小数部2桁)
			        if (!cfValidateZenkakuLength(frmMeisai.txtShokusyu[i],30) ){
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
                <%End If%>
			}
            <% End If %>
		}
	}

	//マスタ単価自動反映
	for(var i = 0 ; i <  6 ; i++){
		if($("input[name=hidMeisaiKoushin]").eq(i).val() != "9"){
			if (asSetMasterTanka(i) == false) {
				return false;
			}
		}
	}
	
	//伝票合計金額計算
	afDenpyoKingaku_Saikeisan();
	//伝票合計金額計算
	afTenpoDenpyoKingaku_Saikeisan();
	
	<%If apintDefault_DisplayFlag <> CON_MODE_TEISEI Then%>
		//明細に入力されている分、Loop
		for(var i = 0 ; i <  6 ; i++){
			if($("input[name=hidMeisaiKoushin]").eq(i).val() == "9"){break;}
			//出荷数チェック
			xSumSyukkasu = parseFloat($("input[name=hidMeisaiSyukkaSu]").eq(i).val())
			if(xSumSyukkasu != "0"){break;}
		}
		
		if (xSumSyukkasu == "0"){
			alert("出荷数量が0以外の明細を入力してください。");
			$("input[name=txtSyukkaQuantity]").eq(0).focus();
			return false;
		}
	<%End If%>

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupSyokuzaiKensakuLayer
'*	機能概要    : 追加食材(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'************************************************************************
%>
function asOpenPopupSyokuzaiKensakuLayer() {
	// 明細Divをクリア
	$("#idKensakuLayerMeisai").html("");
	$("#idKensakuLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
		  ,lngKigyoCD     : $("input[name=hidKigyoCD]").val()
		 ,lngHaisouPattern: $("input[name=hidHaisouPatternCD]").val()
		 ,lngKamokuHininKubun	    : $("input[name=hidKamokuHininKubun]").val()

	}
	asDebugShowMap(xDataMap, "asOpenPopupSyokuzaiKensakuLayer")
	$("#idKensakuLayerMeisai").load
		(  "../tjf060/meisai_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupSyokuzaiKensakuLayer_CallBack(text, status);}
		);
}
function asOpenPopupSyokuzaiKensakuLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idKensakuLayer");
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
'*	JS関数名    : asSetMasterTanka
'*	機能概要    : マスタ単価自動反映
'*	引数        : 
'*	備考        :
'*  更新履歴	: Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*          	: Rev 14.11. 5 マスタ単価反映不具合対応         by西野
'************************************************************************
%>
function asSetMasterTanka(jIdx) {
	if ($("input[name=hidSoubaKbn]").eq(jIdx).val() != "2" && $("#hidMstTankaHaneiKbn").val()==1) {
		
		//単価がマスタ単価と同じ場合はマスタ単価、異なる場合は元の単価
	    if (parseFloat($("input[name=hidMTanka]").eq(jIdx).val())==parseFloat($("input[name=hidMeisaiTanka]").eq(jIdx).val())) {
			//入力単価
			$("input[name=hidNyusyukaYotei_Tanka]").eq(jIdx).val($("input[name=hidMeisaiTanka]").eq(jIdx).val());
		} else {
			//元の単価
			$("input[name=hidNyusyukaYotei_Tanka]").eq(jIdx).val($("input[name=hidMasterTanka]").eq(jIdx).val());
		}
		
		//店舗単価がマスタ単価と同じ場合はマスタ単価、異なる場合は元の単価
	    if (parseFloat($("input[name=hidMTenTanka]").eq(jIdx).val())==parseFloat($("input[name=hidMeisaiTenTanka]").eq(jIdx).val())) {
			$("input[name=hidNyusyukaYotei_TenTanka]").eq(jIdx).val($("input[name=hidMeisaiTenTanka]").eq(jIdx).val());
		} else {
			$("input[name=hidNyusyukaYotei_TenTanka]").eq(jIdx).val($("input[name=hidMotoNyuTTanka]").eq(jIdx).val());
		}
	}else if ($("input[name=hidSoubaKbn]").eq(jIdx).val() == "2"){
		//入力単価
		$("input[name=hidNyusyukaYotei_Tanka]").eq(jIdx).val($("input[name=hidMeisaiTanka]").eq(jIdx).val());
		$("input[name=hidNyusyukaYotei_TenTanka]").eq(jIdx).val($("input[name=hidMeisaiTenTanka]").eq(jIdx).val());
	}else{
		$("input[name=hidNyusyukaYotei_Tanka]").eq(jIdx).val($("input[name=hidMasterTanka]").eq(jIdx).val());
		$("input[name=hidNyusyukaYotei_TenTanka]").eq(jIdx).val($("input[name=hidMotoNyuTTanka]").eq(jIdx).val());
	}
	
	//数量format
	var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(jIdx).val();            //数量
	var SyukkaTanka 	= $("input[name=hidNyusyukaYotei_Tanka]").eq(jIdx).val();       //単価
	var TenpoTanka		= $("input[name=hidNyusyukaYotei_TenTanka]").eq(jIdx).val();	//店舗単価

	//【金額】計算
	var xNyusyukMoney = parseFloat(SyukkaQuantity) * parseFloat(SyukkaTanka);
	xNyusyukMoney = afRounding(xNyusyukMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));

	//隠し項目にセット
	$("input[name=hidNyusyukaYotei_Kingaku]").eq(jIdx).val(xNyusyukMoney)
	
	//【店舗金額】計算
	var xTenNyusyukMoney = parseFloat(SyukkaQuantity) * parseFloat(TenpoTanka);
	xTenNyusyukMoney = afRounding(xTenNyusyukMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	
	//隠し項目にセット
	$("input[name=hidNyusyukaYotei_TenKingaku]").eq(jIdx).val(xTenNyusyukMoney)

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
		if($("input[name=hidMeisaiKoushin]").eq(xIdx).val() == "9"){break;}
		
		var SyukkaQuantity	= $("input[name=hidMeisaiSyukkaSu]").eq(xIdx).val();       //数量
		var SyukkaTanka 	= $("input[name=hidMeisaiTanka]").eq(xIdx).val();          //単価
		var TenpoTanka		= $("input[name=hidMeisaiTenTanka]").eq(xIdx).val();	   //店舗単価
		
		//【金額】計算
		afMeisaiKingakuKeisan(SyukkaQuantity, SyukkaTanka,xIdx);

		//【店舗金額】計算
		afMeisaiTenpoKingakuKeisan(SyukkaQuantity,TenpoTanka,xIdx);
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
		if($("input[name=hidMeisaiKoushin]").eq(xIdx).val() == "9"){break;}

		var SyukkaQuantity = new String($("font[name=fontSyukkaQuantity_Isan]").eq(xIdx).text()).replace(/,/g, "");
		var SyukkaTanka    = new String($("font[name=fontSyukkaTanka_Isan]").eq(xIdx).text()).replace(/,/g, "");
		var TenpoTanka     = new String($("font[name=fontTenpoTanka_Isan]").eq(xIdx).text()).replace(/,/g, "");

		var xIsanKingaku = SyukkaQuantity * SyukkaTanka
		var xTenpoIsanKingaku = SyukkaQuantity * TenpoTanka
		
		xIsanKingaku = afRounding(xIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		xTenpoIsanKingaku = afRounding(xTenpoIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
		//▼【金額】隠し項目
	//	 $("input[name=hidIsanUriageMoney]").eq(xIdx).val(xIsanKingaku)
	//	 $("input[name=hidIsanUriageTenKingaku]").eq(xIdx).val(xTenpoIsanKingaku)
		
		//▼【金額】表示
		var xIsanKingakuTxt = cfChgNumToStr(xIsanKingaku,1);	//３桁区切り
	    $("font[name=fontKingaku_Isan]").eq(xIdx).text(xIsanKingakuTxt);
	    
	    var xTenpoIsanKingakuTxt = cfChgNumToStr(xTenpoIsanKingaku,1);	//３桁区切り
	    $("font[name=fontTenpoKingaku_Isan]").eq(xIdx).text(xTenpoIsanKingakuTxt);
	    
	    //▼【金額】差異判断
	    if(xIsanKingaku != $("input[name=hidMeisaiKingaku]").eq(xIdx).val()){
	    	 $("font[name=fontKingaku_Isan]").eq(xIdx).css("color", "red");
	    }else{
	    	$("font[name=fontKingaku_Isan]").eq(xIdx).css("color", "");
	    }
	    
	    if(xTenpoIsanKingaku != $("input[name=hidMeisaiTenKingaku]").eq(xIdx).val()){
	    	$("font[name=fontTenpoKingaku_Isan]").eq(xIdx).css("color", "red");
	    }else{
	    	$("font[name=fontTenpoKingaku_Isan]").eq(xIdx).css("color", "");
	    }
	    
	    //▼【売上金額】税区分振り分け
	    if ($("input[name=hidZeiKbn]").eq(xIdx).val() == 0){
			//【外税食材合計(消費税区分=0 )】
			xSotozeiSyokuzaiSum = parseFloat(xSotozeiSyokuzaiSum) +  parseFloat(xIsanKingaku)
		}else if(	$("input[name=hidZeiKbn]").eq(xIdx).val() == "1"){
			//【内税食材合計(消費税区分 =1 )】→合計桁数処理にて明細単位で丸める
			xUtizeiSYokuzaiSum =  parseFloat(xUtizeiSYokuzaiSum) + afRounding(xIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計(消費税区分 =2)】
			xHikazeiSyokuzaiSum =  parseFloat(xHikazeiSyokuzaiSum) +  parseFloat(xIsanKingaku)
		}
		
		//▼【店舗売上金額】税区分振り分け
	    if ($("input[name=hidZeiKbn]").eq(xIdx).val() == 0){
			//【外税食材合計(消費税区分=0 )】
			xSotozeiSyokuzaiSum_T = parseFloat(xSotozeiSyokuzaiSum_T) +  parseFloat(xTenpoIsanKingaku)
		}else if(	$("input[name=hidZeiKbn]").eq(xIdx).val() == "1"){
			//【内税食材合計(消費税区分 =1 )】→合計桁数処理にて明細単位で丸める
			xUtizeiSYokuzaiSum_T =  parseFloat(xUtizeiSYokuzaiSum_T) + afRounding(xTenpoIsanKingaku,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		}else{
			//【非課税食材合計(消費税区分 =2)】
			xHikazeiSyokuzaiSum_T =  parseFloat(xHikazeiSyokuzaiSum_T) +  parseFloat(xTenpoIsanKingaku)
		}
	}
	
	//▼伝票合計金額(税込)(税抜)・外税消費税-------------------------------------------------------	
	//【外税食材合計】→合計桁数処理にて合計単位で丸める
	xSotozeiSyokuzaiSum = afRounding(xSotozeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
	//【非課税食材合計】→合計桁数処理にて合計単位で丸める
	xHikazeiSyokuzaiSum = afRounding(xHikazeiSyokuzaiSum,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));	
	
	//【外税消費税】⇒ ((外税食材合計※1) * 消費税率 / 100) ※消費税端数処理に当てはめる
	var xGaizeiSyouhizei =  parseFloat(xSotozeiSyokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xGaizeiSyouhizei = afRounding(xGaizeiSyouhizei,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//表示
	$("#SumGoldZei1_Isan").text(cfChgNumToStr(xGaizeiSyouhizei,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei =  parseFloat(xUtizeiSYokuzaiSum) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSetSyouhizei]").val()))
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
	var xGaizeiSyouhizei_T =  parseFloat(xSotozeiSyokuzaiSum_T) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / 100
	xGaizeiSyouhizei_T = afRounding(xGaizeiSyouhizei_T,Number($("input[name=hidSyouhizeiKubun]").val()),Number($("input[name=hidSyouhizeiKeta]").val()));
	//表示
	$("#SumGoldZei1_Tenpo_Isan").text(cfChgNumToStr(xGaizeiSyouhizei_T,1));
	
	//【内税消費税】⇒ (内税食材合計※1 * 消費税率 / (100 + 消費税率))※消費税端数処理に当てはめる
	var xUtizeiSyouhizei_T =  parseFloat(xUtizeiSYokuzaiSum_T) *  parseFloat($("input[name=hidSetSyouhizei]").val()) / (parseFloat(100) + parseFloat($("input[name=hidSetSyouhizei]").val()))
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
	var apcurTanka = $("input[name=hidMeisaiTanka]").eq(xIdx).val()
	
	if ($("input[name=hidVMFLG]").eq(xIdx).val()=="1") {
		//単価, 店舗単価, VM店舗単価適用ﾌﾗｸﾞ,UP率, UP額, 端数処理区分. 端数桁数
		apcurTanka = GetVMTenpoShiireTanka($("input[name=hidMeisaiTanka]").eq(xIdx).val(), $("input[name=hidMeisaiTenTanka]").eq(xIdx).val(), $("input[name=hidVMTekiFlg]").eq(xIdx).val(), $("input[name=hidVMUPRt]").eq(xIdx).val(), $("input[name=hidVMUPKn]").eq(xIdx).val(), $("input[name=hidVMHasuKbn]").eq(xIdx).val(), $("input[name=hidVMHsuketa]").eq(xIdx).val(),$("input[name=hidNomalTenpoTanka]").eq(xIdx).val());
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
function GetVMTenpoShiireTanka(monHonbuTannka,monTenpoTannka,numTankaFlag,upRate,upMoney,numShoriKubun,numKetasu,numNomalTanka) {

	var monHonbuTannka = monHonbuTannka;
	var monTenpoTannka = monTenpoTannka;
	var numTankaFlag = Number(numTankaFlag);
	var upRate = Number(upRate);
	var upMoney = Number(upMoney);
	var numShoriKubun = Number(numShoriKubun);
	var numKetasu = Number(numKetasu);
	var numNomalTanka = Number(numNomalTanka);
	
	var apvResult;

	if (numTankaFlag==0 ) {
		return monHonbuTannka;
	}

	
	if (upRate==0){
		monTannka = numNomalTanka;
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




<%'▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ専用▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<%
'************************************************************************
'*	JS関数名    : ajOnReturn
'*	機能概要    : 伝票情報反映
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function ajOnReturn() {
	
	//消費税ラベル表示判断
	afChangeSyouhizeiLabel()
	
	cfSlidePage("divDenpyoInfoInput", "divDenpyoInfoDisplay", "right");
	
	<%If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
	'新規登録時%> 
	
		//▼伝票反映
		$("#txtDenpyoNo").text("*");                                            				//伝票番号
		$("#htxtMotoDenpyoNo").text($("#selDenpyomoto").val());                 				//元伝票番号
		$("#htxtDenpyoKbn").text($("#selDenKubun option:selected").text());                     //伝票区分
		$("#htxtShiharaiKbn").text($("#selKubun option:selected").text());      				//支払区分
		$("#htxtNouhinDate").text($("input[name=hidNouhinDay]").val());  	                	//納品日
		$("#htxtUriageDate").text($("input[name=hidUriageDay]").val());                    		//売上日
		$("#htxtPikkingDate").text($("input[name=hidPikkingDay]").val()); 	                	//ﾋﾟｯｷﾝｸﾞ日
		if ($("#idUsingYear").val() != "" ) {
		    $("#htxtUsingDate").text($("#idUsingYear").val() + "/" + $("#idUsingMonth").val() + "/" + $("#idUsingDay").val());  //使用日
		} else {
		    $("#htxtUsingDate").text("");
		}
		$("#htxtKigyo").text($("#idKigyoSelector option:selected").text());             		//企業名
		$("#htxtTenpo").text($("#idTenpoSelector option:selected").text());             		//店舗名
		$("#htxtBumon").text($("#idBumonSelector option:selected").text());            			//部門名
		$("#htxtKamoku").text($("#idKamokuSelector option:selected").text());          			//科目名
		$("#htxtHaisou").text($("#idShiiresakiHaisouPatternSelector option:selected").text());  //配送ﾊﾟﾀｰﾝ
		$("#htxtBiko").text($("#txtBikou").val());                                     			//備考
		
	<%Else%>
		$("#htxtUriageDate").text($("input[name=hidUriageDay]").val());                    		//売上日
	    $("#htxtPikkingDate").text($("input[name=hidPikkingDay]").val()); 	                 	//ﾋﾟｯｷﾝｸﾞ日
	    if ($("#idUsingYear").val() != "" ) {
	        $("#htxtUsingDate").text($("#idUsingYear").val() + "/" + $("#idUsingMonth").val() + "/" + $("#idUsingDay").val());  //使用日
	    } else {
	        $("#htxtUsingDate").text("");
	    }
		$("#htxtKamoku").text($("#idKamokuSelector option:selected").text());           		//科目名
		$("#htxtHaisou").text($("#idShiiresakiHaisouPatternSelector option:selected").text());  //配送ﾊﾟﾀｰﾝ
		$("#htxtBiko").text($("#txtBikou").val());                                      		//備考
		$("table[name=imgMTankaHanei]").css("display","block");
	<%End If%>
	$("#divReturnBtn1").css("display", "none");	             //伝票反映ボタン
	$("table[name=imgCmdKakutei]").css("display", "block");	 //確定ボタン
	$(".tablet_command").css("width", "98%");				 //コマンド部調整
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput_LayerOpen_Tablet
'*	機能概要    : 検索条件入力部の入力チェック(伝票情報反映押下時[Tablet])
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*  更新履歴    : Rev 18. 6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
%>
function asCheckInput_LayerOpen_Tablet(){

	//---------------------------------------------------
	// ヘッダー部
	//---------------------------------------------------

	/*伝票登録、返品登録(新規)時***************************/
	<%	If apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then %>
		//-【元伝票番号】-----------------------------------------
		//名称SQLチェック
		cfValidateSQL_ById("selDenpyomoto");
		
		//数値チェック
		if (cfValidateIsCode_ById("selDenpyomoto",1)==false){return false;}
		
		//桁数チェック
		if (!cfValidateHankakuLength_ById("selDenpyomoto",8)) {return false;}
		
		//-【納品日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idNouhinYear","idNouhinMonth","idNouhinDay")) {return false;}
		
		//-【売上日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idUriageYear","idUriageMonth","idUriageDay")) {return false;}
	
		//-【ﾋﾟｯｷﾝｸﾞ日】-----------------------------------------
		if( $("#idPikkingYear").val() != "" || $("#idPikkingMonth").val() != ""  || $("#idPikkingDay").val() != "" ){
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idPikkingYear","idPikkingMonth","idPikkingDay")) {return false;}
		}
		
        //-【使用日】-----------------------------------------	            
		if($("#hidUsingDateFlg").val() == 2){			    
		    //必須チェック
		    if(     $("#idUsingYear").val() == "" || $("#idUsingMonth").val() == ""  || $("#idUsingDay").val() == "" ){
		        alert("使用日を入力してください。");
		        $("#idUsingYear").focus();
		        return false;
		    }
		}               
		if($("#hidUsingDateFlg").val() != 0){			    			    
		    if( $("#idUsingYear").val() != "" || $("#idUsingMonth").val() != ""  || $("#idUsingDay").val() != "" ){
		        //日付の妥当性チェック
		        if (!cfValidateIsDate_ById("idUsingYear","idUsingMonth","idUsingDay")) {return false;}
		        //納品日以降の設定かチェック
		        if(!cfValidateDateCompare_ByVal($("#idNouhinYear").val(),$("#idNouhinMonth").val(),$("#idNouhinDay").val(),
                                                $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                    ){
		            alert("使用日には納品日以降を設定してください。");	
		            $("#idUsingYear").focus();
		            return false;
		        }
		    }
		}

		afGetNouhinbiYoubi_Syoki("idNouhinbiYoubi2");
		afGetUriagebiYoubi_Syoki("idUriagebiYoubi2");
		afGetPikkingbiYoubi_Syoki("idPikkingbiYoubi2");
		afGetUsingDayYoubi_Syoki("idUsingYoubi2");
		
		//-【企業名】-----------------------------------------
		if ($("#idKigyoSelector").val()=="0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "企業名")%>');
			$("#idKigyoSelector").focus();
			return false;
		}
		
		//-【店舗名】-----------------------------------------
		if ($("#idTenpoSelector").val()=="0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "店舗")%>');
			$("#idTenpoSelector").focus();
			return false;
		}
		
		//-【部門コード】-----------------------------------------
		if($("#idBumonSelector").children().length != 1 && $("#idBumonSelector option:selected").val() == "0"){
			alert('<%=Replace(MSG_ERR004, "{0}", "部門")%>');
			$("#idBumonSelector").focus();
			return false;
		}
		
		//-【備考】-----------------------------------------
		//名称SQLチェック
		cfValidateSQL_ById("txtBikou");
		
		//桁数チェック
		if (cfValidateLength_ById("txtBikou",100)==false){return false;}

	<%End If %>
	/*伝票訂正、返品伝票登録、差分伝票登録時****************/
	<%If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then %>
		//-【売上日】-----------------------------------------
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idUriageYear","idUriageMonth","idUriageDay")) {return false;}
	
		//-【ﾋﾟｯｷﾝｸﾞ日】-----------------------------------------
		if( $("#idPikkingYear").val() != "" || $("#idPikkingMonth").val() != ""  || $("#idPikkingDay").val() != "" ){
			//日付の妥当性チェック
			if (!cfValidateIsDate_ById("idPikkingYear","idPikkingMonth","idPikkingDay")) {return false;}
		}
        //-【使用日】-----------------------------------------	            
		if($("#hidUsingDateFlg").val() == 2){			    
		    //必須チェック
		    if(     $("#idUsingYear").val() == "" || $("#idUsingMonth").val() == ""  || $("#idUsingDay").val() == "" ){
		        alert("使用日を入力してください。");
		        $("#idUsingYear").focus();
		        return false;
		    }
		}               
		if($("#hidUsingDateFlg").val() != 0){			    			    
		    if( $("#idUsingYear").val() != "" || $("#idUsingMonth").val() != ""  || $("#idUsingDay").val() != "" ){
		        //日付の妥当性チェック
		        if (!cfValidateIsDate_ById("idUsingYear","idUsingMonth","idUsingDay")) {return false;}
		        //納品日以降の設定かチェック
		        if(!cfValidateDateCompare_ByVal($("#idNouhinYear").val(),$("#idNouhinMonth").val(),$("#idNouhinDay").val(),
                                                $("#idUsingYear").val(),$("#idUsingMonth").val(),$("#idUsingDay").val())
                    ){
		            alert("使用日には納品日以降を設定してください。");
		            $("#idUsingYear").focus();
		            return false;
		        }
		    }
		}
		
		//-【備考】-----------------------------------------
		//名称SQLチェック
		cfValidateSQL_ById("txtBikou");

		//桁数チェック
		if (cfValidateLength_ById("txtBikou",100)==false){return false;}

		afGetUriagebiYoubi_Syoki("idUriagebiYoubi2");
		afGetPikkingbiYoubi_Syoki("idPikkingbiYoubi2");
		afGetUsingDayYoubi_Syoki("idUsingYoubi2");
	<%End If %>
	
	return true;
}

/************************************************************************
  関数名	: function asAddRow()
  機能概要	: 店舗単価の算出計算
  引数		: 
  備考		:
  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************/
function afGetTenpoTanka(xInputTanka, xMstTenTankaKubun, xMstTenTanka, xMstTSFlag, xMstTSUpRate, xMstTSUpGaku, xMstTSHasuKbn, xMstTSHasuKeta) {
	var xReturn = 0;
	var xNumInputTanka       = Number(xInputTanka);
	var xNumMstTenTankaKubun = Number(xMstTenTankaKubun);
	var xNumMstTenTanka      = Number(xMstTenTanka);
	if (xMstTSFlag == "1") {
		var xNumTSUpRate = Number(xMstTSUpRate);
		var xNumTSUpGaku = Number(xMstTSUpGaku);
		var xNumMstTSHasuKbn = 2
		if (xMstTSHasuKbn != "") {
			xNumMstTSHasuKbn = Number(xMstTSHasuKbn)
		}
		switch (xMstTSHasuKeta) {
			case "1": // 0
				xReturn = afRounding(((xNumInputTanka*xNumTSUpRate) + xNumTSUpGaku), xNumMstTSHasuKbn-1, 0);
				break
			case "2": // 0.1
				xReturn = afRounding(((xNumInputTanka*xNumTSUpRate) + xNumTSUpGaku)*10, xNumMstTSHasuKbn-1, 0)/10;
				break;
			default: // 0.01
				xReturn = afRounding(((xNumInputTanka*xNumTSUpRate) + xNumTSUpGaku)*100, xNumMstTSHasuKbn-1, 0)/100;
				break;
		}
	} else {
		switch (xNumMstTenTankaKubun) {
			case 0:
				xReturn = afRounding(xNumInputTanka*(1+Number(xNumMstTenTanka/100))*100,1,0)/100;
				break;
			case 1:
				xReturn = xNumInputTanka + xNumMstTenTanka;
				break;
			default :
				xReturn = xMstTenTanka;
		}
	}
	return xReturn;	
}

/************************************************************************
  関数名	: function asAddRow()
  機能概要	: 食材検索画面（明細行追加画面）へ遷移
  引数		: 
  備考		:
  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************/

function asAddRow() {
	ag_idShiiresakiHaisouPatternSelectorLayer_SetValue = $("input[name=hidHaisouPatternCD]").val();
	ag_idShiiresakiHaisouPatternSelectorLayer_InitFlag = true;
	cfLoadSelect_idShiiresakiHaisouPatternSelectorLayer();
	cfSlidePage("divDisplayAll", "divSearchPage_Syokuzai", "left");
	return;
}

/************************************************************************
  関数名	: function asChangeConditions()
  機能概要	: 伝票情報編集画面へ遷移
  引数		: 
  備考		:
  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************/
function asChangeConditions() {
	cfSlidePage("divDenpyoInfoDisplay", "divDenpyoInfoInput", "left");
	$("table[name=imgMTankaHanei]").css("display","none");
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
  更新履歴  : Rev 14. 3. 6 新規作成 by安田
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

//--------------------------------------------------
// 終了前メッセージ
//--------------------------------------------------
function afAskEnd(){
	<% csAskEnd "売上伝票" %>
	return true;
}


// -->
</script>
<%
End Sub
%>
