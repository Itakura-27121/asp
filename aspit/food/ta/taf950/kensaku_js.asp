<!-- kensaku_js.asp Rev 23.5.29 -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'*                : Rev 19.10.28 No.19_035  ios12,android9対応(s-978) by 川浪
'*                : Rev 23.5.29  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateKensakuJavascript() 
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.27 新規作成 by 橋本
'*            : Rev 19.10.28 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	
	//出力条件の表示制御
    function asjChangeKensakuDisplay() {
        $("#divKensaku").toggle();
        asToggleSearchLayerButton();
    }

    //出力条件の表示制御
    function asToggleSearchLayerButton() {
        if ($("#divKensaku").css("display") == "none") {
            //OPENの画像
            $("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
            $("#imgSearchLayer").attr("alt","出力条件を表示します");
        } else {
            //CLOSEの画像
            $("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
            $("#imgSearchLayer").attr("alt","出力条件を非表示にします");
		}
	}
	
	//原価金額表示区分
	function asjChangeGenkaKingakuKbn(xVal) {
		var i;
		var data;
		
		for(i=0;i<<%=apIntTenpoCnt + 1 %>;i++) {
			data = $("#idHidTenpoList" + i).val().split(":");
			if(data[0] == xVal) {
				if(data[1] == "0") {
					//FC区分=0　店舗仕入金額を選択、本部仕入金額は非活性
					$("input[name='rdoGenka']").val(["1"]);
					$("#idRdoGenka0").attr('disabled', 'disabled'); 
				} else {
					//FC区分=1　本部仕入金額を選択
					$("#idRdoGenka0").attr('disabled', ''); 
				}
				break;
			}
		}
	}
	
	//検索実行
	function asjOnclickSearch() {
		var selIdx;
		var data;
		
		$("#imgSearch").hide();
		$("#imgUpdate").hide();
		
		//クッキー保存
		asjSetCondition();
		
		selIdx = $("#idTenpoSelector option:selected").val();
		
		//実行ﾌﾗｸﾞ
		$("#idHidSearchFlg").val("1");
		//企業名(ｾﾚｸﾄﾎﾞｯｸｽ)
		$("#idHidSelKigyoName").val($("#idKigyoSelector option:selected").text());
		//店舗名(ｾﾚｸﾄﾎﾞｯｸｽ)
		$("#idHidSelTenpoName").val($("#idTenpoSelector option:selected").text());
		//前年実績(ﾗｼﾞｵﾎﾞﾀﾝ)
		$("#idHidJissekiTxt").val($("label[for='"+$("input:radio[name='rdoJisseki']:checked").attr("id")+"']").text());
		
		
		//店舗コード
		for(i=0;i<<%=apIntTenpoCnt + 1%>;i++) {
			data = $("#idHidTenpoList" + i).val().split(":");
			if(data[0] == selIdx) {
				$("input[name='hidSelTenpoCd']").val(data[2]);
				break;
			}
		}
		
		$("#idFrmSearch").submit();
	}
	
	//検索条件をクッキーへ保存
	function asjSetCondition() {
		//前年実績
		csSetCookie("RdoJisseki",$("input[name='rdoJisseki']:checked").val());
		
		//原価金額表示区分
		<% If Cstr(SESSION("wk_ComType")) <> "4" And apBlnFcKbnFlg Then %>
			csSetCookie("RdoGenka_c",$("input[name='rdoGenka']:checked").val());
		<% End If%>
	}
	
	//リセットボタン押下
	function asjReset() {
		//年
		$("#idFromYear").val($("#idHidResetYear").val());
		
		//月
		$("#selMonth").val($("#idHidResetMonth").val());
				
		//前年実績
		if(csGetCookie("RdoJisseki") == "") {
			$("input[name='rdoJisseki']").val(["1"]);
		} else {
			$("input[name='rdoJisseki']").val([csGetCookie("RdoJisseki")]);
		}
		
		//企業
		$("#idKigyoSelector option:first-child").attr("selected","selected");
		$("#idKigyoSelector").change();
		
		//店舗
		$("#idTenpoSelector option:first-child").attr("selected","selected");

		
		//原価表示区分
		<% If Cstr(SESSION("wk_ComType")) <> "4" And apBlnFcKbnFlg Then %>
			asjChangeGenkaKingakuKbn($("#idTenpoSelector option:selected").val());
			//本部仕入金額が非活性の場合、店舗仕入金額を選択する
			if($("#idRdoGenka0").attr("disabled")) {
				document.frmSearch.rdoGenka[1].checked = true;
			} else {
				var jVal =csGetCookie("RdoGenka_c");
				if (jVal == "") { jVal = "1" }
				// チェックボックスのチェック
				if (document.frmSearch.rdoGenka){
					document.frmSearch.rdoGenka[jVal].checked = true;
				}
			}
		<% End If%>
	}
	
	//検索条件を画面へセット
	function asjGetCondtion() {
		var i;
		
		<% If apInitErrCd <> "" Then %>
			// 検索部表示時エラーの場合、検索ボタン、検索部開閉ボタンを非表示化
			$("#imgSearch").hide();
			$("#imgSearchLayer").hide();
		<% Else %>
			<% If Request("hidExeFlg") = "" Then %>
				<% If CStr(Session("ComType")) = CON_ASPIT Then %>
					$("#idHidResetYear").val($("#idFromYear").val());
				<% Else %>
					$("#idHidResetYear").val($("#idFromYear option:selected").val());
				<% End If %>
				$("#idHidResetMonth").val($("#selMonth option:selected").val());
		
				// 原価表示区分
				<% If Cstr(SESSION("wk_ComType")) <> "4" And apBlnFcKbnFlg Then %>
					//本部仕入金額が非活性の場合、店舗仕入金額を選択する
					if($("#idRdoGenka0").attr("disabled")) {
						document.frmSearch.rdoGenka[1].checked = true;
					} else {
						var jVal =csGetCookie("RdoGenka_c");
						if (jVal == "") { jVal = "1" }
						// チェックボックスのチェック
						if (document.frmSearch.rdoGenka){
							document.frmSearch.rdoGenka[jVal].checked = true;
						}
					}
				<% End If%>
			<% Else %>
				<% If apIntDefault_ErrCd = "" Then %>
		
					$("input[name='rdoJisseki']:checked").val(csGetCookie("RdoJisseki"));
		
				<% If Cstr(SESSION("wk_ComType")) <> "4" Or Cstr(SESSION("wk_ComType")) = CON_TENPO Then %> 
						$("input[name='rdoGenka']:checked").val([csGetCookie("RdoGenka_c")]);
					
						<% If Request("hidExeFlg") = "1" Then %>
							for(i = 1;i <= 12; i++) {
								if(i != 8 || i != 9) {
									asjToggleDetail(i,asjGetColumnHideInfo(i));
								}
							}
						<% End If%>
					<% End If%>
				<% End If %>
			<% End If %>
		<% End If %>
	}
	
	-->
	</script>

<% End Sub %>