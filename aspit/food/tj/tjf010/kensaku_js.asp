<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku_js.asp
'*  機能概要　: 検索画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.11.18 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*	 　　　　 : Rev 12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*	 　　　　 : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
%>
<script type="text/javascript">
	//=================================================
	// 画面ロード時
	//=================================================
    $(function() {
        //------------------------------------------------
        // 入力リセット押下時処理
        //------------------------------------------------
        $("#imgReset,.tblResetBtn").click(function() {
            if (confirm(MSG_COMF016)) {
                frmKensaku.reset();
                cfInitDateSelect();
                asjLoadCookieData();
                //各項目のdisabled制御
                asjSetChkDenpyo_Disabled();
                asjSetChouhyouOutput_Disabled();
                $("#idShiiresakiHaisouPatternSelector").attr('disabled', true);
            }
        });

        //クッキー取得
        asjLoadCookieData();

        //各項目のdisabled制御
        asjSetChkDenpyo_Disabled();
        asjSetChouhyouOutput_Disabled();

        //=================================================
        // 配送パターン集約チェックボックス変更時処理
        //=================================================
        $("#rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF%>").click(function() {
            $("#idShiiresakiHaisouPatternSelector").attr('disabled', true);
        });
        $("#rdoPageBreak_<%=P_CON_PAGE_BREAK_ON%>").click(function() {
            $("#idShiiresakiHaisouPatternSelector").attr('disabled', false);
        });

    })
	
	//=================================================
    // 日付指定[受注日/納品日/ﾋﾟｯｷﾝｸﾞ日]ラジオボタンClick処理
	//=================================================
	$('input:radio[name=rdoHidukeSitei]').click(function () {
		asjSetChkDenpyo_Disabled();
	});

	//=================================================
	// 受注内容出力単位[伝票単位/食材単位(店舗別)]ラジオボタンClick処理
	//=================================================
	$('input:radio[name=rdoJuchuShuturyokuTanni]').click(function () {
		asjSetChouhyouOutput_Disabled();
	});

	//=================================================
	// クッキー保存処理
	//=================================================
	function asjSaveCookieData() {
		// 出力単位
		asjSetCookieData_rdo("rdoShuturyokuTanni");

		// 日付指定(受注日/納品日)
		asjSetCookieData_rdo("rdoHidukeSitei");

		// 日付指定(修正・追加伝票を含む)
		asjSetCookieData_chk("chkDenpyo");

		// 単日指定・範囲指定
		asjSetCookieData_rdo("rdoDateKikan")

		// 帳票出力指定(改ページ)
		asjSetCookieData_rdo("rdoKaiPage");

		// 帳票出力指定(出力条件)
		asjSetCookieData_chk("chkShuturyokuJouken");

		// 受注内容出力単位(伝票単位/食材単位(店舗別))
		asjSetCookieData_rdo("rdoJuchuShuturyokuTanni");

		// 食材表示単位(単価単位/発注単位)
		asjSetCookieData_rdo("rdoShokuzaiTanni");
		
		// 発注コメント表示
		asjSetCookieData_chk("HattyuCommentCheckbox");
	}

	//=================================================
	// クッキー保存処理(ラジオボタン)
	//=================================================
	function asjSetCookieData_rdo(jId) {
		csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
	}

	//=================================================
	// クッキー保存処理(チェックボックス)
	//=================================================
	function asjSetCookieData_chk(jId) {
		csSetCookie(jId, $("#" + jId).attr("checked"));
	}

	//=================================================
	// クッキー取得処理
	//=================================================
	function asjLoadCookieData() {
		// 出力単位
		asjLoadCookieData_rdo("rdoShuturyokuTanni", 3)

		// 日付指定(受注日/納品日/ﾋﾟｯｷﾝｸﾞ日)
		asjLoadCookieData_rdo("rdoHidukeSitei", 3)

		// 日付指定(修正・追加伝票を含む)
		asjLoadCookieData_chk_Checked("chkDenpyo");

		// 単日指定・範囲指定
		asjLoadCookieData_rdo("rdoDateKikan",2);

		// 帳票出力指定(改ページ)
		asjLoadCookieData_rdo("rdoKaiPage", 2)

		// 帳票出力指定(出力条件)
		asjLoadCookieData_chk("chkShuturyokuJouken");

		// 受注内容出力単位(伝票単位/食材単位(店舗別))
		asjLoadCookieData_rdo("rdoJuchuShuturyokuTanni");

		// 食材表示単位(単価単位/発注単位)
		asjLoadCookieData_rdo("rdoShokuzaiTanni");
		
		// 発注コメント表示
		asjLoadCookieData_chk("HattyuCommentCheckbox");
	}

	//=================================================
	// クッキー取得処理(ラジオボタン)
	//=================================================
	function asjLoadCookieData_rdo(jId, jMax) {
		var xValue
		var re

		xValue = csGetCookie(jId);
		re = new RegExp("[1-" + jMax + "]");
		if (!re.test(xValue)) {
			return;
		}

		$("#" + jId + "_" + xValue).attr('checked', 'checked');
		$("#" + jId + "_" + xValue).click();
	}

	//=================================================
	// クッキー取得処理(チェックボックス) default:チェック無し
	//=================================================
	function asjLoadCookieData_chk(jId) {
		if (csGetCookie(jId) == 'true') {
			$("#" + jId).attr("checked", true);
		} else {
			$("#" + jId).attr("checked", false);
		}
	}

	//=================================================
	// クッキー取得処理(チェックボックス) default:チェック有り
	//=================================================
	function asjLoadCookieData_chk_Checked(jId) {
		if (csGetCookie(jId) == 'false') {
			$("#" + jId).attr("checked", false);
		} else {
			$("#" + jId).attr("checked", true);
		}
	}

	//=================================================
	// 修正・追加伝票のチェックボックスdisabled制御
	//=================================================
	function asjSetChkDenpyo_Disabled(){
		if ( $('input:radio[name=rdoHidukeSitei]:checked').val()==1 ){
			$('#chkDenpyo').attr('disabled','disabled');
		}else{
			$('#chkDenpyo').attr('disabled','');
		}
	}

	//=================================================
	// 帳票出力指定の設定およびdisabled制御
	//=================================================
	function asjSetChouhyouOutput_Disabled(){
		if ( $('input:radio[name=rdoJuchuShuturyokuTanni]:checked').val()==1 ){
		//伝票単位
			//改ページ
			$('input:radio[name=rdoKaiPage]').attr('disabled','');
			//出力条件
			$('#chkShuturyokuJouken').attr('disabled','');
			//発注コメント表示
			$('#HattyuCommentCheckbox').attr('disabled','');
		}else{
		//食材単位
			//改ページ
			$('input:radio[name=rdoKaiPage]').attr('disabled','disabled');
			//出力条件
			$('#chkShuturyokuJouken').attr('disabled','disabled');
			//発注コメント表示
			$('#HattyuCommentCheckbox').attr('disabled','disabled');
		}
	}

	//=================================================
	// ajaxWait画像の表示
	//=================================================
	function afAjaxWaitShow() {
		$("#imgAjaxWait").show();
		$("#idAjaxWaitBlock").show();
		$("#idCommonMessageBlock").hide();
	}
	//=================================================
	// ajaxWait画像の非表示
	//=================================================
	function afAjaxWaitHide() {
		$("#imgAjaxWait").hide();
		$("#idAjaxWaitBlock").hide();
	}

</script>
