<!-- ajax_js.asp -->
<%
'************************************************************************
'*  ファイル名: ajax_js.asp
'*  機能概要　: 明細画面(ajax処理)用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev 12.6.15 新規作成 by 神田
'*  　　　　　: Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.10.7  V2A9-516 配送締め時間設定の簡素化について（s-1231）  by 伊藤
'************************************************************************
%>

<%
Sub asMakeJavaScript_Ajax()
'************************************************************************
'*  関数名　　: asMakeJavaScript_Ajax()
'*  機能概要　: 明細画面(ajax処理)用JavaScript関数作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.15 新規作成 by 神田
'*  　　　　　: Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.10.7  V2A9-516 配送締め時間設定の簡素化について（s-1231）  by 伊藤
'************************************************************************
%>
<script type="text/javascript">
<!-- 
	var SubWin

	//=======================================
	// 各ボタンの押下処理
	//=======================================
	$(function () {

		//------------------------------------------------
		// 全選択押下時処理
		//------------------------------------------------
		$(".imgSubSelectAll").click(function () {
			$(".chkSelect").attr("checked", true);
		});

		//------------------------------------------------
		// 全選択解除押下時処理
		//------------------------------------------------
		$(".imgSubSelectAllCancel").click(function () {
			$(".chkSelect").attr("checked", false);
		});

		//------------------------------------------------
		// 出力済明細データ出力押下時処理
		//------------------------------------------------
		$(".imgSubDataPDF").click(function () {
			//チェックされた行の日付と企業コードを取得
			var jDate = [];
			var jKigyouCD = [];
			var jHaisoCD = [];
    		var jPickingBi = [];
			var jSelectedKey = [];
			var jJoken = '';

			var jTextDate = '';
			var jTextKigyou = '';
			var jTextHaiso = '';
    		var jTextPickingBi = '';
			var jTextSelectedKey = '';
			
			if ( $("[name='chkSelect[]']").length ){
				//選択チェックorHidden項目が存在
				if ( $("[name='chkSelect[]']").attr("type")=='checkbox' ){
					jJoken = ':checked';
				}
				$("[name='chkSelect[]']" + jJoken).each(function () {
					jDate.push(this.value.substr(0, 10));
				    jHaisoCD.push(Number(this.value.substring(10, 14)));
        			jPickingBi.push(this.value.substring(14, 24))
				    jKigyouCD.push(this.value.substring(24));
					jSelectedKey.push(this.value);
				});

				if (!csjInputCheck_Meisai(jSelectedKey.length)) {
					return;
				}
				jTextDate = jDate.join(",");
				jTextKigyou = jKigyouCD.join(",");
				jTextHaiso = jHaisoCD.join(",");
                jTextPickingBi = jPickingBi.join(",");
				jTextSelectedKey = jSelectedKey.join(",");
			}


			asjProcessingCntrol_MeisaiNotClear();
			if ($('#hidDisplayMode').val()!='2'){
				//受注内容表示divをクリア
				$('#divMeisaiForJuchuNaiyo').html('');
			}

			//Ajax処理
			$("#divMeisaiForPDF").load("../tjf010/ajax.asp"
			, {
				Phase               : <%= P_CON_PHASE_SELECTPDF %>
				,Date               : jTextDate
				,KigyouCD           : jTextKigyou
				,HaisoCD            : jTextHaiso
				,PickingBi          : jTextPickingBi
				,SelectedKey        : jTextSelectedKey
				,SKamokuSelector    : $('#hidSKamokuSelector').val()	//科目CD
				,rdoHidukeSitei     : $('#hidrdoHidukeSitei').val()		//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
				,rdoDateKikan       : $('#hidrdoDateKikan').val()		//日付指定[単日指定/範囲指定]
				,rdoKaiPage         : $('#hidrdoKaiPage').val()			//改ページ[なし/店舗単位]
				,chkShuturyokuJouken: $('#hidchkShuturyokuJouken').val()//科目単位での出力有
				,hidPage            : csGetCookie('hidPage')
				,hidDate            : csGetCookie('hidDate')
				,hidTime            : csGetCookie('hidTime')
				,EigyoshoSelector   : $('#hidEigyoshoSelector').val()	//選択営業所CD
				,SKigyoSelector     : $('#hidSKigyoSelector').val()		//選択企業CD
				,DateFrom	        : $('#hidDateFrom').val()			//FROM年月日
				,DateTo	            : $('#hidDateTo').val()				//TO年月日
				,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
				,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
				,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
				,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
				,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
                ,SHaisoPatternSelector   : $('#hidSHaisoPatternSelector').val()	    //選択配送パターンCD
				,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()						//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()							//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()						//伝票種別
		        ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	        //トーホー様企業と取引のある仕入先が存在フラグ
			}
			, function(text, status) {
				asjExecute_CallBack(text, status);
				//ボタン表示制御
				asSetTenpoAndJuchuCommandButton();
			})
		});

		//------------------------------------------------
		// 出力済明細ダウンロード押下時処理
		//------------------------------------------------
		$(".imgSubDownload").click(function () {
			//チェックされた行の日付と企業コードを取得
			var jDate = [];
			var jKigyouCD = [];
			var jHaisoCD = [];
    		var jPickingBi = [];
			var jSelectedKey = [];
			var jJoken = '';

			var jTextDate = '';
			var jTextKigyou = '';
			var jTextHaiso = '';
    		var jTextPickingBi = '';
			var jTextSelectedKey = '';

			if ( $("[name='chkSelect[]']").length ){
				//選択チェックorHidden項目が存在
				if ( $("[name='chkSelect[]']").attr("type")=='checkbox' ){
					jJoken = ':checked';
				}
				$("[name='chkSelect[]']" + jJoken).each(function () {
					jDate.push(this.value.substr(0, 10));
				    jHaisoCD.push(Number(this.value.substring(10, 14)));
        			jPickingBi.push(this.value.substring(14, 24))
				    jKigyouCD.push(this.value.substring(24));
					jSelectedKey.push(this.value);
				});

				if (!csjInputCheck_Meisai(jSelectedKey.length)) {
					return;
				}
				jTextDate = jDate.join(",");
				jTextKigyou = jKigyouCD.join(",");
				jTextHaiso = jHaisoCD.join(",");
                jTextPickingBi = jPickingBi.join(",");
				jTextSelectedKey = jSelectedKey.join(",");
			}

			asjProcessingCntrol_MeisaiNotClear();
			if ($('#hidDisplayMode').val()!='2'){
				//受注内容表示divをクリア
				$('#divMeisaiForJuchuNaiyo').html('');
			}

			//Ajax処理
			$("#divMeisaiForPDF").load("../tjf010/ajax.asp"
			, {
				Phase               : <%= P_CON_PHASE_SELECTCSV1 %>
				,Date               : jTextDate
				,KigyouCD           : jTextKigyou
				,HaisoCD            : jTextHaiso
				,PickingBi          : jTextPickingBi
				,SelectedKey        : jTextSelectedKey
				,rdoShuturyokuTanni         : $("input[name=rdoShuturyokuTanni]:checked").val()	//出力単位[1:企業単位/2:店舗単位/3:明細単位]
				,EigyoshoSelector	        : $('#hidEigyoshoSelector').val()					//選択営業所CD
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
				,chkHattyuComment			: asjSetHattyuCommentChkValue()						//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
				,hidHaisoSyuyakuChkFlg      : $('#hidHaisoSyuyakuChkFlg').val()			        //配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg			: $('#hidHacchuKbnFlg').val()						//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn				: $('#hidHacchuKbn').val()							//発注区分対象
				,hidDenpyoShubetu		    : $('#hidDenpyoShubetu').val()						//伝票種別
		        ,hidExistTohoTradeKigyoFlg  : $('#hidExistTohoTradeKigyoFlg').val()	            //トーホー様企業と取引のある仕入先が存在フラグ
			}
			, function(text, status) {
				asjExecute_CallBack(text, status);
				if ( text.indexOf("<%= MSG_INF007 %>") > -1 || text.indexOf("<%= MSG_ERR001 %>") > -1 ){
				//検索データ無し or タイムアウト
					//ボタン表示制御
					asSetTenpoAndJuchuCommandButton();
					return;
				}
				$("#hidPhase").val("<%= P_CON_PHASE_SELECTCSV2 %>");
				$("#hidDate").val(jDate.join(","));
				$("#hidKigyouCD").val(jKigyouCD.join(","));
				$("#hidHaisoCD").val(jHaisoCD.join(","));
				$("#hidPickingBi").val(jPickingBi.join(","));
				$("#hidSelectedKey").val(jSelectedKey.join(","));
				document.frmKensaku.submit();
				//ボタン表示制御
				asSetTenpoAndJuchuCommandButton();
			})
		});

		//------------------------------------------------
		// 戻る押下時処理
		//------------------------------------------------
		$(".imgSubReturn").click(function () {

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
					Phase                    : <%= P_CON_PHASE_MODORU %>
					,apstrSysDate            : $("#hidapstrSysDate").val()
					,Date                    : $('#hidKigyoCheckDate').val()
					,KigyouCD                : $('#hidKigyoCheckKigyoCd').val()
    				,HaisoCD                 : $('#hidKigyoCheckHaisoCd').val()
				    ,PickingBi               : $('#hidKigyoCheckPickingBi').val()
					,hidKigyoCheckDate       : $('#hidKigyoCheckDate').val()
					,hidKigyoCheckKigyoCd    : $('#hidKigyoCheckKigyoCd').val()
				    ,hidKigyoCheckHaisoCd    : $('#hidKigyoCheckHaisoCd').val()
				    ,hidKigyoCheckPickingBi  : $('#hidKigyoCheckPickingBi').val()
					//検索画面項目の引継
					,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
					,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
					,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
					,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
					,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
					,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
					,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
					,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
					,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
					,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
					,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()		//発注コメント使用フラグ[0:不可/1:可]
				    ,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()	    //配送パターン集約チェックフラグ[false:集約しない/true:集約する]
					,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()						//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
					,hidHacchuKbn			 : $('#hidHacchuKbn').val()							//発注区分対象
				    ,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()						//伝票種別
		            ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	        //トーホー様企業と取引のある仕入先が存在フラグ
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
				Phase                    : <%= P_CON_PHASE_MODORU %>
				,apstrSysDate            : $("#hidapstrSysDate").val()
				,Date                    : $('#hidKigyoCheckDate').val()
				,KigyouCD                : $('#hidKigyoCheckKigyoCd').val()
				,HaisoCD                 : $('#hidKigyoCheckHaisoCd').val()
				,PickingBi               : $('#hidKigyoCheckPickingBi').val()
				,hidKigyoCheckDate       : $('#hidKigyoCheckDate').val()
				,hidKigyoCheckKigyoCd    : $('#hidKigyoCheckKigyoCd').val()
				,hidKigyoCheckHaisoCd    : $('#hidKigyoCheckHaisoCd').val()
				,hidKigyoCheckPickingBi  : $('#hidKigyoCheckPickingBi').val()
				//検索画面項目の引継
				,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
				,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
				,rdoHidukeSitei          : $('#hidrdoHidukeSitei').val()			//日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]
				,chkDenpyo               : $('#hidchkDenpyo').val()					//修正・追加伝票を含む
				,rdoDateKikan            : $('#hidrdoDateKikan').val()				//日付指定[単日指定/範囲指定]
				,rdoKaiPage              : $('#hidrdoKaiPage').val()				//改ページ[なし/店舗単位]
				,chkShuturyokuJouken     : $('#hidchkShuturyokuJouken').val()		//出力条件[科目単位での出力有]
				,rdoJuchuShuturyokuTanni : $('#hidrdoJuchuShuturyokuTanni').val()	//受注内容出力単位[伝票単位/食材単位(店舗別)]
				,rdoShokuzaiTanni        : $('#hidrdoShokuzaiTanni').val()			//食材表示単位[単価単位/発注単位]
				,chkHattyuComment        : asjSetHattyuCommentChkValue()			//発注コメント表示チェックフラグ[false:表示なし/true:表示あり]
				,HattyuCommentUseFlg     : $('#hidHattyuCommentUseFlg').val()		//発注コメント使用フラグ[0:不可/1:可]
				,hidHacchuKbnFlg         : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val() 				//発注区分対象
				,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()		//配送パターン集約チェックフラグ[false:集約しない/true:集約する]
				,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
				,hidHacchuKbn			 : $('#hidHacchuKbn').val()					//発注区分対象
				,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()				//伝票種別
		        ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	//トーホー様企業と取引のある仕入先が存在フラグ
			}
			, function (text, status, request) {
				if (asjExecute_CallBack(text, status)){
				}
			});
		<%End Select%>

		});

		//------------------------------------------------
		// 休日設定押下時処理
		//------------------------------------------------
		$(".imgKyuujitu").click(function () {
			var jOption
			jOption = ''
			jOption = jOption + 'width = 1280'
			jOption = jOption + ',height = 600'
			jOption = jOption + ',left = 50'
			jOption = jOption + ',top = 50'
			jOption = jOption + ',menubar = no'
			jOption = jOption + ',toolbar = no'
			jOption = jOption + ',location = no'
			jOption = jOption + ',status = no'
			jOption = jOption + ',resizable = yes'
			jOption = jOption + ',scrollbars = no'
			SubWin = window.open('<%= LOAD_MAPPATH_2 %>/food/master/tmf880?popup=1', null, jOption)
		});

		//------------------------------------------------
		// 前のデータ押下時処理
		//------------------------------------------------
		$(".imgSubPrevData").click(function () {

			//キー項目の設定
			var jDate;
			var jKey;
			jDate = $("#hidPrevBreakDate").val();
			jKey  = $("#hidPrevBreakKey").val();

			//ページ遷移処理
			asjMovePage(jDate, jKey);
		});

		//------------------------------------------------
		// 次のデータ押下時処理
		//------------------------------------------------
		$(".imgSubNextData").click(function () {

			//キー項目の設定
			var jDate;
			var jKey;
			jDate = $("#hidNextBreakDate").val();
			jKey  = $("#hidNextBreakKey").val();

			//ページ遷移処理
			asjMovePage(jDate, jKey);
		});

		//------------------------------------------------
		// 戻る押下時処理(※受注内容表示からの戻る)
		//------------------------------------------------
		$(".imgSubReturnMeisai").click(function () {

			<%Select Case cfGetDeviceTypeWithoutOS%>
			<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
			//タブレット・スマートフォン時にのみコマンド部表示後明細部表示を行う(店舗別受注状況ボタン等表示のため）
				//Ajax処理
				$("#iddivCommand").html('');

				$("#iddivCommand").load("ajax_multidevice.asp"
				, {
					Phase               : <%= P_CON_PHASE_COMMAND2 %>
				}
				, function (text, status, request) {

					//Ajax処理
					$("#divMeisai").load("../tjf010/ajax.asp"
					, {
						Phase                   : $('#hidModoruPhase').val()
						,apstrSysDate           : $('#hidapstrSysDate').val()
						,Date                   : $('#hidCheckDate').val()
						,KigyouCD               : $('#hidCheckKigyoCd').val()
    					,HaisoCD                : $('#hidCheckHaisoCd').val()
    					,PickingBi              : $('#hidCheckPickingBi').val()
						,hidKigyoCheckDate      : $('#hidKigyoCheckDate').val()
						,hidKigyoCheckKigyoCd   : $('#hidKigyoCheckKigyoCd').val()
    					,hidKigyoCheckHaisoCd   : $('#hidKigyoCheckHaisoCd').val()
    					,hidKigyoCheckPickingBi : $('#hidKigyoCheckPickingBi').val()
						//検索画面項目の引継
						,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
						,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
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
		                ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	//トーホー様企業と取引のある仕入先が存在フラグ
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
					Phase                   : $('#hidModoruPhase').val()
					,apstrSysDate           : $('#hidapstrSysDate').val()
					,Date                   : $('#hidCheckDate').val()
					,KigyouCD               : $('#hidCheckKigyoCd').val()
					,PickingBi              : $('#hidCheckPickingBi').val()
					,HaisoCD                : $('#hidCheckHaisoCd').val()
					,hidKigyoCheckDate      : $('#hidKigyoCheckDate').val()
					,hidKigyoCheckKigyoCd   : $('#hidKigyoCheckKigyoCd').val()
					,hidKigyoCheckHaisoCd   : $('#hidKigyoCheckHaisoCd').val()
					,hidKigyoCheckPickingBi : $('#hidKigyoCheckPickingBi').val()
					//検索画面項目の引継
					,EigyoshoSelector        : $('#hidEigyoshoSelector').val()			//選択営業所CD
					,SKamokuSelector         : $('#hidSKamokuSelector').val()			//科目CD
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
		            ,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	//トーホー様企業と取引のある仕入先が存在フラグ
				}
				, function (text, status, request) {
					if (asjExecute_CallBack(text, status)){
					}
				});
			<%End Select%>
		});

	})

	//=======================================
	// サブウィンドウの設定
	//=======================================
	// 親ウインドウが閉じる際に、子ウインドウも閉じる
	onunload = function() {
		// 子ウインドウを閉じる
		if(!SubWin) return false; 
		SubWin.close();
	}


//ページ遷移(受注内容表示)
function asjMovePage(vDate, vKey){

	//処理中制御
	asjProcessingCntrol();

	//Ajax処理
	$("#divMeisai").load("../tjf010/ajax.asp"
	, {
		Phase                : <%= P_CON_PHASE_PAGE_MOVE %>
		,apstrSysDate        : $("#hidapstrSysDate").val()
		,hidPdfSysDate       : $('#hidPdfSysDate').val()
		,Date                : $('#hidCheckDate').val()
		,KigyouCD            : $('#hidCheckKigyoCd').val()
		,HaisoCD             : $('#hidCheckHaisoCd').val()
		,PickingBi           : $('#hidCheckPickingBi').val()
		,SelectedKey         : $('#hidCheckSelectedKey').val()
		,hidPageBreak_Date   : vDate
		,hidPageBreak_Key    : vKey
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
		,chkHaisoSyuyakuFlg      : $('#hidHaisoSyuyakuChkFlg').val()	    //配送パターン集約チェックフラグ[false:集約しない/true:集約する]
		,hidHacchuKbnFlg		 : $('#hidHacchuKbnFlg').val()				//発注区分対象 使用ﾌﾗｸﾞ[0:不可/1:可]
		,hidHacchuKbn			 : $('#hidHacchuKbn').val()					//発注区分対象
		,hidDenpyoShubetu		 : $('#hidDenpyoShubetu').val()				//伝票種別
		,hidExistTohoTradeKigyoFlg : $('#hidExistTohoTradeKigyoFlg').val()	//トーホー様企業と取引のある仕入先が存在フラグ
	}
	, function (text, status, request) {
		if (asjExecute_CallBack(text, status)){
		}
	});
}

//-->
</script>
<%
End Sub
%>