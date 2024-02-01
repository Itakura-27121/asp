<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名: command_js.asp
'*  機能概要　: コマンド画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.11.24 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*  　　　　　: Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*            : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161) by 川上
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
%>
<script type="text/javascript">
//=================================================
// 画面ロード時
//=================================================
$(function () {

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch,.tblSearchBtn").click(function () {
		//入力チェック
		if (!csjInputCheck()) {
			return;
		}

		//クッキー保存
		asjSaveCookieData();

		//データのクリア
		$('#hidKigyoCheckDate').val('');
		$('#hidKigyoCheckKigyoCd').val('');
		$('#hidKigyoCheckHaisoCd').val('');
		$('#hidKigyoCheckPickingBi').val('');

		//検索データの保持
		asSetKensakuJoukenToHidden()
		
		//処理中制御
		<%Select Case cfGetDeviceTypeWithoutOS%>
		<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
		//タブレット・スマートフォン時にのみコマンド部表示後明細部表示を行う(店舗別受注状況ボタン等表示のため）
			$("#iddivCommand").html('');
	
			$("#iddivCommand").load("ajax_multidevice.asp"
			, {
				Phase               : <%= P_CON_PHASE_COMMAND2 %>
			}
			, function (text, status, request) {
			    //トップ・メニュー・戻る 非表示
			    $("#idMenuButtonTable").hide();
				//Ajax処理
				$("#divMeisai").load("../tjf010/ajax.asp"
				, {
					Phase                    : <%= P_CON_PHASE_SEARCH %>
					,rdoShuturyokuTanni      : $("input[name=rdoShuturyokuTanni]:checked").val()	//出力単位[1:企業単位/2:店舗単位/3:明細単位]
					,EigyoshoSelector   	 : $('#hidEigyoshoSelector').val()						//選択営業所CD
					,SKigyoSelector          : $('#hidSKigyoSelector').val()						//選択企業CD
					,SKamokuSelector         : $('#hidSKamokuSelector').val()						//選択科目CD
					,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()				    //選択配送パターンCD
					,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()						//日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]
					,chkDenpyo               : $('#hidchkDenpyo').val()								//修正・追加伝票を含む
					,rdoDateKikan            : $('#hidrdoDateKikan').val()							//日付指定[1:単日指定/2:範囲指定]
					,DateFrom                : $('#hidDateFrom').val()								//FROM年月日
					,DateTo                  : $('#hidDateTo').val()								//TO年月日
					,rdoKaiPage              : $('#hidrdoKaiPage').val()							//改ページ[1:なし/2:店舗単位]
					,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()					//出力条件
					,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()				//受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]
					,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()						//食材表示単位[1:単価単位/2:発注単位]
					,chkHattyuComment        : asjSetHattyuCommentChkValue()						//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
					,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()					//発注コメント使用フラグ[0:不可/1:可]
					,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()					//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
					,hidHacchuKbnFlg         : $('#hidHacchuKbnFlg').val()							//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
					,hidHacchuKbn			 : $('#hidHacchuKbn').val()								//発注区分対象
				    ,hidDenpyoShubetu        : $('#hidDenpyoShubetu').val()						    //伝票種別
				    ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()				//トーホー様企業と取引のある仕入先が存在フラグ
				}
				, function (text, status, request) {
				    //トップ・メニュー・戻る 表示
				    $("#idMenuButtonTable").show();
					if (asjExecute_CallBack(text, status)){
					}
				});
			});

			asjProcessingCntrol_CommandNotReload()
		<%Case G_CON_DEVICE_PC%>
			//処理中制御
			asjProcessingCntrol();
			//Ajax処理
		    $("#divMeisai").load("../tjf010/ajax.asp"
			, {
				Phase                    : <%= P_CON_PHASE_SEARCH %>
				,rdoShuturyokuTanni      : $("input[name=rdoShuturyokuTanni]:checked").val()	//出力単位[1:企業単位/2:店舗単位/3:明細単位]
				,EigyoshoSelector  		 : $('#hidEigyoshoSelector').val()						//選択営業所CD
				,SKigyoSelector          : $('#hidSKigyoSelector').val()						//選択企業CD
				,SKamokuSelector         : $('#hidSKamokuSelector').val()						//選択科目CD
				,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()				    //選択配送パターンCD
				,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()						//日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]
				,chkDenpyo               : $('#hidchkDenpyo').val()								//修正・追加伝票を含む
				,rdoDateKikan            : $('#hidrdoDateKikan').val()							//日付指定[1:単日指定/2:範囲指定]
				,DateFrom                : $('#hidDateFrom').val()								//FROM年月日
				,DateTo                  : $('#hidDateTo').val()								//TO年月日
				,rdoKaiPage              : $('#hidrdoKaiPage').val()							//改ページ[1:なし/2:店舗単位]
				,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()					//出力条件
				,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()				//受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]
				,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()						//食材表示単位[1:単価単位/2:発注単位]
				,chkHattyuComment        : asjSetHattyuCommentChkValue()						//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
				,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()					//発注コメント使用フラグ[0:不可/1:可]
				,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()					//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg         : $('#hidHacchuKbnFlg').val()							//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()								//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()						    //伝票種別
				,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()				//トーホー様企業と取引のある仕入先が存在フラグ
			}
			, function (text, status, request) {
				if (asjExecute_CallBack(text, status)){
				}
			});
		<%End Select%>


	});

	//------------------------------------------------
	// プレビュー押下時処理
	//------------------------------------------------
	$("#imgPreview,.tblPreviewBtn").click(function () {
		var jTempThisId
		jTempThisId = $(this).attr("id");

		//入力チェック
		if (!csjInputCheck()) {
			return;
		}

		//明細クリアチェック
		if (!csjCheckMeisaiClear()) {
			return;
		}

		//クッキー保存
		asjSaveCookieData();

		//処理中制御
		if (jTempThisId == "tblPreviewBtn") {
			asjProcessingCntrol_CommandNotReload()
		}else {
			asjProcessingCntrol();
		}

		//検索データの保持
		asSetKensakuJoukenToHidden()

		//Ajax処理
		$("#divMeisai").load("../tjf010/ajax.asp"
		, {
			Phase               : <%= P_CON_PHASE_PREVIEW %>
			,rdoShuturyokuTanni      : $("input[name=rdoShuturyokuTanni]:checked").val()	//出力単位[1:企業単位/2:店舗単位/3:明細単位]
			,EigyoshoSelector  		 : $('#hidEigyoshoSelector').val()						//選択営業所CD
			,SKigyoSelector          : $('#hidSKigyoSelector').val()						//選択企業CD
			,SKamokuSelector         : $('#hidSKamokuSelector').val()						//選択科目CD
			,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()				    //選択配送パターンCD
			,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()						//日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]
			,chkDenpyo               : $('#hidchkDenpyo').val()								//修正・追加伝票を含む
			,rdoDateKikan            : $('#hidrdoDateKikan').val()							//日付指定[1:単日指定/2:範囲指定]
			,DateFrom                : $('#hidDateFrom').val()								//FROM年月日
			,DateTo                  : $('#hidDateTo').val()								//TO年月日
			,rdoKaiPage              : $('#hidrdoKaiPage').val()							//改ページ[1:なし/2:店舗単位]
			,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()					//出力条件
			,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()				//受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]
			,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()						//食材表示単位[1:単価単位/2:発注単位]
			,chkHattyuComment        : asjSetHattyuCommentChkValue()						//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
			,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()					//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
			,hidHacchuKbnFlg         : $('#hidHacchuKbnFlg').val()							//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
			,hidHacchuKbn			 : $('#hidHacchuKbn').val()								//発注区分対象
			,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()						    //伝票種別
			,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()				//トーホー様企業と取引のある仕入先が存在フラグ
			
			,hidPage            : csGetCookie('hidPage')
			,hidDate            : csGetCookie('hidDate')
			,hidTime            : csGetCookie('hidTime')
		  }
		, function (text, status, request) {
			if (asjExecute_CallBack(text, status)){
			}
			if ( text.indexOf("<%= MSG_INF007 %>") > -1 || text.indexOf("<%= MSG_ERR001 %>") > -1 || text.indexOf("<%= MSG_ERR055 %>") > -1){
				//検索データ無し or タイムアウト
				$("#iddivCommand").html('');
				$("#iddivCommand").load("ajax_multidevice.asp"
				, {
					Phase : <%= P_CON_PHASE_COMMAND2 %>
				  }
				, function (text, status, request) {
				});
			}else{
				//正常処理
				$("#divMeisai").html("");
				if (jTempThisId == "tblPreviewBtn") {
					//検索条件表示
					$("#divKensaku").show();
				}
			}
		});
	});

	//------------------------------------------------
	// 店舗別受注状況押下時処理
	//------------------------------------------------
//	$("#imgTenpobetu").click(function () {
	$("#imgTenpobetu").live("click", function(){

		//チェックされた行の日付と企業コードを取得
		var jDate=[];
		var jKigyouCD=[];
		var jHaisoCD = [];
		var jPickingBi = [];
		var jSelectedKey=[];
		$("[name='chkSelect[]']:checked").each(function(){
			jDate.push(this.value.substr(0,10));
			jHaisoCD.push(Number(this.value.substring(10, 14)));
			jPickingBi.push(this.value.substring(14, 24))
			jKigyouCD.push(this.value.substring(24));
			jSelectedKey.push(this.value);
		});

		if (!csjInputCheck_Meisai(jSelectedKey.length)) {
			return;
		}

		//企業明細で選択したチェックを保持しておく
		$('#hidKigyoCheckDate').val(jDate.join(","));
		$('#hidKigyoCheckKigyoCd').val(jKigyouCD.join(","));
		$('#hidKigyoCheckHaisoCd').val(jHaisoCD.join(","));
		$('#hidKigyoCheckPickingBi').val(jPickingBi.join(","));

		<%Select Case cfGetDeviceTypeWithoutOS%>
		<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
		//タブレット・スマートフォン時にのみコマンド部表示後明細部表示を行う(店舗別受注状況ボタン等表示のため）
			//処理中制御
			$("#iddivCommand").html('');

			$("#iddivCommand").load("ajax_multidevice.asp"
			, {
				Phase               : <%= P_CON_PHASE_COMMAND2 %>
			}
			, function (text, status, request) {
				//Ajax処理
				$("#divMeisai").load("../tjf010/ajax.asp"
				, {
					Phase                   : <%= P_CON_PHASE_TENPOBETU %>
					,apstrSysDate           : $("#hidapstrSysDate").val()
					,Date                   : jDate.join(",")
					,KigyouCD               : jKigyouCD.join(",")
    				,HaisoCD                : jHaisoCD.join(",")
        			,PickingBi              : jPickingBi.join(",")
					,hidKigyoCheckDate      : jDate.join(",")
					,hidKigyoCheckKigyoCd   : jKigyouCD.join(",")
				    ,hidKigyoCheckHaisoCd   : jHaisoCD.join(",")
				    ,hidKigyoCheckPickingBi : jPickingBi.join(",")
					//検索画面項目の引継
					,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
					,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
				    ,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()	    //選択配送パターンCD
					,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
					,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
					,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
					,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
					,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
					,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
					,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
					,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
					,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()		//発注コメント使用フラグ[0:不可/1:可]
					,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
					,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()						//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
					,hidHacchuKbn			 : $('#hidHacchuKbn').val()							//発注区分対象
				    ,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()						//伝票種別
			        ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()			//トーホー様企業と取引のある仕入先が存在フラグ

				  }
				, function (text, status, request) {
					if (asjExecute_CallBack(text, status)){
					}
				});
			});

			asjProcessingCntrol_CommandNotReload()
			
		<%Case G_CON_DEVICE_PC%>
			//処理中制御
			asjProcessingCntrol();
			
			//Ajax処理
			$("#divMeisai").load("../tjf010/ajax.asp"
			, {
				Phase                   : <%= P_CON_PHASE_TENPOBETU %>
				,apstrSysDate           : $("#hidapstrSysDate").val()
				,Date                   : jDate.join(",")
				,KigyouCD               : jKigyouCD.join(",")
				,HaisoCD                : jHaisoCD.join(",")
    			,PickingBi              : jPickingBi.join(",")
				,hidKigyoCheckDate      : jDate.join(",")
				,hidKigyoCheckKigyoCd   : jKigyouCD.join(",")
				,hidKigyoCheckHaisoCd   : jHaisoCD.join(",")
			    ,hidKigyoCheckPickingBi : jPickingBi.join(",")
				//検索画面項目の引継
				,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
				,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
				,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()	    //選択配送パターンCD
				,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
				,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
				,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
				,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
				,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
				,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
				,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
				,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
				,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()		//発注コメント使用フラグ[0:不可/1:可]
				,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()					//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()				//伝票種別
			    ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()  //トーホー様企業と取引のある仕入先が存在フラグ

			  }
			, function (text, status, request) {
				if (asjExecute_CallBack(text, status)){
				}
			});
		<%End Select%>


	});



	//------------------------------------------------
	// 受注内容表示押下時処理
	//------------------------------------------------
//	$("#imgJuchuNaiyou").click(function () {
	$("#imgJuchuNaiyou").live("click", function(){

		//チェックされた行の日付と企業コードを取得
		var jDate = [];
		var jKigyouCD = [];
		var jHaisoCD = [];
		var jPickingBi = [];
		var jSelectedKey = [];
		$("[name='chkSelect[]']:checked").each(function () {
			jDate.push(this.value.substr(0, 10));
			jHaisoCD.push(Number(this.value.substring(10, 14)));
			jPickingBi.push(this.value.substring(14, 24))
			jKigyouCD.push(this.value.substring(24));
			jSelectedKey.push(this.value);
		});

		if (!csjInputCheck_Meisai(jSelectedKey.length)) {
			return;
		}

		//受注内容表示フラグをセット
		$('#hidJuchuNaiyouFlag').val('1');

		<%Select Case cfGetDeviceTypeWithoutOS%>
		<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
		    //処理中制御
		    asjProcessingCntrol_MeisaiNotClear();
		    $("#divMeisaiForJuchuNaiyo").html("");

		    //検索条件非表示
		    asjCloseSearchCondition();
    		
		    //Ajax処理
		    $("#divMeisaiForJuchuNaiyo").load("../tjf010/ajax.asp"
		    , {
			    Phase                    : <%= P_CON_PHASE_HYOUJI %>
			    ,apstrSysDate            : $("#hidapstrSysDate").val()
			    ,Date                    : jDate.join(",")
			    ,HaisoCD                 : jHaisoCD.join(",")
			    ,KigyouCD                : jKigyouCD.join(",")
			    ,PickingBi               : jPickingBi.join(",")
			    ,SelectedKey             : jSelectedKey.join(",")
			    //検索画面項目の引継
				,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
			    ,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
			    ,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()	    //選択配送パターンCD
			    ,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
			    ,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
			    ,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
			    ,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
			    ,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
			    ,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
			    ,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
			    ,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
			    ,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()					//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()				//伝票種別
			    ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	//トーホー様企業と取引のある仕入先が存在フラグ
		    }
		    , function(text, status) {
			    asjExecute_CallBack(text, status);
			    //ボタン表示制御
			    asSetTenpoAndJuchuCommandButton();
		    })

			asjProcessingCntrol_CommandNotReload()

		<%Case G_CON_DEVICE_PC%>
			//処理中制御
			asjProcessingCntrol();
			
			//Ajax処理
	        $("#divMeisaiForJuchuNaiyo").load("../tjf010/ajax.asp"
	        , {
		        Phase                    : <%= P_CON_PHASE_HYOUJI %>
		        ,apstrSysDate            : $("#hidapstrSysDate").val()
		        ,Date                    : jDate.join(",")
		        ,HaisoCD                 : jHaisoCD.join(",")
		        ,KigyouCD                : jKigyouCD.join(",")
		        ,PickingBi               : jPickingBi.join(",")
		        ,SelectedKey             : jSelectedKey.join(",")
		        //検索画面項目の引継
		        ,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
		        ,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
		        ,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()	    //選択配送パターンCD
		        ,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
		        ,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
		        ,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
		        ,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
		        ,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
		        ,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
		        ,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
		        ,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
		        ,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()					//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()				//伝票種別
			    ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()				//トーホー様企業と取引のある仕入先が存在フラグ
	        }
	        , function(text, status) {
		        asjExecute_CallBack(text, status);
		        //ボタン表示制御
		        asSetTenpoAndJuchuCommandButton();
	        })
		<%End Select%>
	});

    //------------------------------------------------
    // 受注予定照会押下時処理
    //------------------------------------------------
	$("#imgJuchuYotei").click(function () {

	    // 一番上にScrollTopさせる
	    $(window).scrollTop(0);

	    //クッキー保存
	    asjSaveCookieData();

	    //処理中制御
	    asjProcessingCntrol();

	    document.frmJuchuYotei.submit();	    

	});


	//------------------------------------------------
	// ダウンロード押下時処理
	//------------------------------------------------
	$("#imgDownload").click(function () {

		//入力チェック
		if (!csjInputCheck()) {
			return;
		}

		//明細クリアチェック
		if (!csjCheckMeisaiClear()) {
			return;
		}

		//クッキー保存
		asjSaveCookieData();

		//処理中制御
		asjProcessingCntrol();

		//検索データの保持
		asSetKensakuJoukenToHidden()
		var xData = {
			Phase               : <%= P_CON_PHASE_DOWNLOAD1 %>
			,rdoShuturyokuTanni         : $("input[name=rdoShuturyokuTanni]:checked").val()	//出力単位[1:企業単位/2:店舗単位/3:明細単位]
			,EigyoshoSelector  			: $('#hidEigyoshoSelector').val()					//選択営業所CD
			,hidSKigyoSelector          : $('#hidSKigyoSelector').val()						//選択企業CD
			,hidSKamokuSelector         : $('#hidSKamokuSelector').val()					//選択科目CD
            ,hidSHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()				//選択配送パターンCD
			,hidrdoHidukeSitei          : $('#hidrdoHidukeSitei').val()						//日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]
			,hidchkDenpyo               : $('#hidchkDenpyo').val()							//修正・追加伝票を含む
			,hidrdoDateKikan            : $('#hidrdoDateKikan').val()						//日付指定[1:単日指定/2:範囲指定]
			,hidDateFrom                : $('#hidDateFrom').val()							//FROM年月日
			,hidDateTo                  : $('#hidDateTo').val()								//TO年月日
			,hidrdoKaiPage              : $('#hidrdoKaiPage').val()							//改ページ[1:なし/2:店舗単位]
			,hidchkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()				//出力条件
			,hidrdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()			//受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]
			,hidrdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()					//食材表示単位[1:単価単位/2:発注単位]
			,chkHaisoSyuyakuFlg         : $('#hidHaisoSyuyakuChkFlg').val()				    //配送パターン集約チェックフラグ[false:集約しない/true:集約する]
			,hidDenpyoShubetu		    : $('#hidDenpyoShubetu').val()				        //伝票種別
			,hidExistTohoTradeKigyoFlg  : $('#hidExistTohoTradeKigyoFlg').val()				//トーホー様企業と取引のある仕入先が存在フラグ
		};
		//Ajax処理
		$("#divMeisai").load("../tjf010/ajax.asp"
		, xData
		, function (text, status, request) {
			if (asjExecute_CallBack(text, status)){
			}
			if ( text.indexOf("<%= MSG_INF007 %>") > -1 || text.indexOf("<%= MSG_ERR001 %>") > -1 ){
				//検索データ無し or タイムアウト
				return;
			}else{
				//正常処理
				$("#divMeisai").html("");
			}

			//データはOKだったのでダウンロードのためのsubmit()
			$("#hidPhase").val(<%= P_CON_PHASE_DOWNLOAD2 %>);
			document.frmKensaku.submit();
		});
	});

})

//入力チェック
function csjInputCheck() {

	//企業名必須
	if ($("#idSKigyoSelector").val()==null) {
	    alert( MSG_ERR001.replace("{0}","企業名"));
	    csFocus($("#idSKigyoSelector"));
		return false;
	}

	//配送パターン名必須
	if ($("#idShiiresakiHaisouPatternSelector").val()==null) {
	    alert( MSG_ERR001.replace("{0}","配送パターン名"));
	    csFocus($("#idShiiresakiHaisouPatternSelector"));
		return false;
	}

	//共通入力チェック
	if (!csjInputCheck_Common()) {
		return false;
	}

	// 対象期間の範囲チェック
	if (!csjCheckDateRange()) {
		return false;
	}

	return  true;
}

//=================================================
// 対象期間の範囲チェック
// 年度指定：1ヶ月以内
//=================================================
function csjCheckDateRange(){

	if ($("input[name=rdoDateKikan]:checked").val() == <%= P_CON_HIDUKESITEI_TANJITU %> ){
		return true;
	}
	
	jFrom = new Date(parseInt($("#idFromYear").val()), $("#idFromMonth").val(), $("#idFromDay").val());
	jTo = new Date(parseInt($("#idToYear").val()), $("#idToMonth").val()-1, $("#idToDay").val());
	if (jFrom <= jTo){
	    alert(MSG_ERR019);
	    csFocus($("#idFromYear"));
		return false;
	}

	return true;
}

//明細クリアチェック
function csjCheckMeisaiClear() {

	//明細部が空の時は実行OK
	if ($("#divMeisai").html() == '') {
		return true;
	}

	//明細部に検索データなしのメッセージがある時は実行OK
	if ($("#divMeisai").html().indexOf("<%= MSG_INF007 %>") != -1) {
		return true;
	}
	//明細部にタイムアウトのメッセージがある時は実行OK
	if ($("#divMeisai").html().toUpperCase().indexOf("<%= MSG_ERR001 %>".toUpperCase()) != -1) {
		return true;
	}

	//確認メッセージを表示
	if (!confirm(MSG_COMF012)) {
		return false;
	}

	return true;
}

//検索条件をhidden項目にセット
function asSetKensakuJoukenToHidden(){

	//データのセット
	var jSKigyoVal;
	//企業名複数選択の中に選択無しが含まれていれば選択無しとする
	if($("#idSKigyoSelector").attr("selectedIndex") == 0){
	    jSKigyoVal = 0;
	}else{
	    jSKigyoVal = $("#idSKigyoSelector").val().join(",");
	}
	var jDenpyo  = $("#chkDenpyo").attr("checked");
	var jKaiPage = $("input[name=rdoKaiPage]:checked").val();
	var jShuturyokuJouken = $("#chkShuturyokuJouken").attr("checked");
	var jHattyuComment  = $("#HattyuCommentCheckbox").attr("checked");
    var jHaisoSyuyaku;
    if ($("input[name=rdoPageBreak]:checked").val() == <%=P_CON_PAGE_BREAK_ON%>){
        jHaisoSyuyaku = false;
    }else{
        jHaisoSyuyaku = true;
    };
    
	var jHaisoPatternVal;
	//配送パターン名複数選択の中に選択無しが含まれている or 配送集約チェックがONであれば選択無しとする
	if($("#idShiiresakiHaisouPatternSelector").attr("selectedIndex") == 0 || (jHaisoSyuyaku)){
	    jHaisoPatternVal = -999;
	}else{
	    jHaisoPatternVal = $("#idShiiresakiHaisouPatternSelector").val().join(",");
	}

	if ( $("input:radio[name=rdoHidukeSitei]:checked").val()=='1' ){
		//受注日
		jDenpyo = false;	//修正・追加伝票を含む:チェック無し
	}
	if ( $("input:radio[name=rdoJuchuShuturyokuTanni]:checked").val()=='2' ){
		//食材単位(店舗別)
		jKaiPage = 1;				//改ページ:なし
		jShuturyokuJouken = false;	//出力条件:チェック無し
	}

	//日付
	var jDateFrom   = $("#idFromYear").val()  + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val();
	var jDateTo     = $("#idToYear").val()  + "/" + $("#idToMonth").val() + "/" + $("#idToDay").val();

    //伝票種別
	var jDenpyoShubetu
	if ( $('#hidExistTohoTradeKigyoFlg').val() == 'False' ){
	    jDenpyoShubetu = 0;
	} else {
	    jDenpyoShubetu = $("input:radio[name=rdoDenpyoShubetu]:checked").val();
	}

	$('#hidEigyoshoSelector').val( $("#idEigyoshoSelector").val() );		        //営業所企業CD
	$('#hidSKigyoSelector').val( jSKigyoVal );			                            //選択企業CD
	$('#hidSKamokuSelector').val( $("#idSKamokuSelector").val() );			        //選択科目CD
	$('#hidSHaisoPatternSelector').val( jHaisoPatternVal );                         //選択配送パターンCD
	$('#hidHaisoSyuyakuChkFlg').val( jHaisoSyuyaku );								//配送パターン集約ﾌﾗｸﾞ

	$('#hidrdoHidukeSitei').val( $("input[name=rdoHidukeSitei]:checked").val() );	//日付指定[1:受注日/2:納品日/3:ﾋﾟｯｷﾝｸﾞ日]
	$('#hidchkDenpyo').val( jDenpyo );												//修正・追加伝票を含む
	$('#hidrdoDateKikan').val( $("input[name=rdoDateKikan]:checked").val() );		//日付指定[1:単日指定/2:範囲指定]
	$('#hidDateFrom').val( jDateFrom );												//日付FROM
	$('#hidDateTo').val( jDateTo );													//日付TO
	$('#hidrdoKaiPage').val( jKaiPage );											//改ページ[1:なし/2:店舗単位]
	$('#hidchkShuturyokuJouken').val( jShuturyokuJouken );							//出力条件
	$('#hidrdoJuchuShuturyokuTanni').val( $("input:radio[name=rdoJuchuShuturyokuTanni]:checked").val() );	//受注内容出力単位[1:伝票単位/2:食材単位(店舗別)]
	$('#hidrdoShokuzaiTanni').val( $("input:radio[name=rdoShokuzaiTanni]:checked").val() );					//食材表示単位[1:単価単位/2:発注単位]
	$('#hidHattyuCommentChkFlg').val( jHattyuComment );														//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
	$('#hidHacchuKbn').val( $("input:radio[name=rdoHacchuKbnTaisho]:checked").val() );					//発注区分対象[0:全て / 1:通常発注分 / 2:通常締後の追加発注分
	$('#hidDenpyoShubetu').val( jDenpyoShubetu );					                                    //伝票種別[0:全て / 1:通常伝票 / 2:通常伝票]
}

//発注コメントチェック値を返す処理
function asjSetHattyuCommentChkValue(){
	if ($('#hidHattyuCommentUseFlg').val() == 1){
		return $('#hidHattyuCommentChkFlg').val();
	}else{
		return false;
	}
}
</script>
