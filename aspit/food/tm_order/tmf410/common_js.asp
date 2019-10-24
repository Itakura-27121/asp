<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 明細画面・複写登録共通ののJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 共通JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	If  apstrwkComType <> CON_TENPO Then
		
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	End If
	
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)  '初期表示画面用
	
	
%>

<script type="text/javascript">
<!--
<%
'************************************************************************
'*	JS関数名    : asCheckInput_Kensaku
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asCheckInput_Kensaku(){
	
	<%if apstrwkComType = CON_HONBU Then %>
	    //◆業態セレクト・必須チェック
	    if ($("select[name='selGyotai']").val()==null) {
		    alert('業態名を選択してください');
		    $("#idGyotaiSelector").focus();
		    return false;
	    }  
	    //◆店舗セレクト・必須チェック（発注分類設定単位が店舗の時のみ）
	    if ($("*[name=rdoHacchuBunruiTanni]:checked").val() == <%=P_CON_HB_TANNI_TENPO %>){
	        if ($("select[name='selTenpo']").val()==null) {
		        alert('店舗名を選択してください');
		        $("#idTenpoSelector").focus();
		        return false;
	        }
	    }
	<%End If %>
	//◆使用期間
	//--指定日・妥当性チェック
	if (!($("#Shitei_Year").val()=="" && $("#Shitei_Month").val() =="99" && $("#Shitei_Day").val() == "99")){
	    if (!cfValidateIsDate_ById("Shitei_Year", "Shitei_Month", "Shitei_Day")) {
		    return false;
	    }
	}
	//--チェックボックス・必須チェック
	if (!$("#chkUse_End").is(':checked') && !$("#chkUse_Now").is(':checked') && !$("#chkUse_Before").is(':checked')){
	    alert("使用期間を選択してください");
	    $("#chkUse_End").focus();
	    return false;
	}
	//◆使用業務区分
	//--必須チェック
	if (!$("#chkUse_ZaikoHacchu").is(':checked') && !$("#chkUse_HacchuOnly").is(':checked') && !$("#chkUse_ZaikoOnly").is(':checked')){
	    alert("使用業務区分を選択してください");
	    $("#chkUse_ZaikoHacchu").focus();
	    return false;
	}
	//◆発注分類CD
	switch($("input[name='rdoHBShitei']:checked").val() - 0) {
	case <%=P_CON_INPUT_SHITEI_VALUE%>:
	case <%=P_CON_INPUT_SHITEI_FRONTMATCH%>:
	case <%=P_CON_INPUT_SHITEI_RANGE%>:
	    //発注分類コードFromコードチェック
	    if (!cfValidateIsCode_ById("idtxtHacchuBunruiCD_F", 1)) {
		    return false;
	    }
	    if ($("input[name='rdoHBShitei']:checked").val() - 0 == <%=P_CON_INPUT_SHITEI_RANGE%>) {
	        //発注分類コードToコードチェック
	        if (!cfValidateIsCode_ById("idtxtHacchuBunruiCD_T", 1)) {
		        return false;
	        }
	        // 大小比較チェック
			if (!cfValidateNumCompare_ById('idtxtHacchuBunruiCD_F', 'idtxtHacchuBunruiCD_T')) {
			    return false;
			}
	    }
	    break;
	case <%=P_CON_INPUT_SHITEI_MULTI%>:
	    var xArray = $("#idtxtHacchuBunruiCD").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
	    //チェックを通った値の保存用
	    var xCheckedCdArray = new Array();
	    for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$("#hidHBCodeMulti").val(jQuery.trim(xArray[xIdx]));
				//桁数チェック
				if (!cfValidateHankakuLength_ById("hidHBCodeMulti", 4)) {
					$("#idtxtHacchuBunruiCD").focus();
					return false;
				}
				//コードチェック
				if (!cfValidateIsCode_ById("hidHBCodeMulti", 1)) {
					$("#idtxtHacchuBunruiCD").focus();
					return false;
				}
				
				//コードチェックを通った値を保存
				xCheckedCdArray.push($("#hidHBCodeMulti").val());
				
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		//件数チェック
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$("#idtxtHacchuBunruiCD").focus();
			return false;
		}
		//コードチェックを通った値をセット
		$("#idtxtHacchuBunruiCD").val(xCheckedCdArray.join());
		break;  
	}  
	
	//◆発注分類名称
	//--SQLチェック
	cfValidateSQL_ById("idtxtHacchuBunruiNM");	
}


<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChangeKensakuDisplay() {
	//alert('【prototype】検索条件の表示を切り替えます');
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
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
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : afSetShiteibiLbl
'*	機能概要    : 指定日の値をラベルにセット
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function afSetShiteibiLbl(){
		$("#hidShiteibi").val($("#Shitei_Year").val() + "/" + $("#Shitei_Month").val() + "/" + $("#Shitei_Day").val());
		afGetYoubi();
		$(".Shiteibi_Lbl").html($("#hidShiteibi").val());
		
		if (!($("#Shitei_Year").val()=="" && $("#Shitei_Month").val() =="99" && $("#Shitei_Day").val() == "99")){
	        //指定日が選択されている場合→チェックボックスの活性化
	        asEnableShiyoukikan();
	    }else{
	        //指定日が選択されていない場合→チェックボックスの非活性化
	        asClearShiyoukikan();
	    }
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function afGetYoubi(){
		cfSetWeekdayName_ById("Shitei_Year","Shitei_Month","Shitei_Day","Shitei_Youbi");
}

<%
'************************************************************************
'*	JS関数名    : asClearShiyoukikan
'*	機能概要    : 使用期間・指定なしボタン押下時の処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asClearShiyoukikan(){
    
    //日付をクリア
    $("#Shitei_Year").val('');
    $("#Shitei_Month").val(99);
    $("#Shitei_Day").val(99);
    $("#Shitei_Youbi").html('');
    //チェックボックスをチェック
    $("#chkUse_End").attr("checked", true);
    $("#chkUse_Now").attr("checked", true);
    $("#chkUse_Before").attr("checked", true);
    //チェックボックスを非活性化
    $("#chkUse_End").attr("disabled", "disabled");
    $("#chkUse_Now").attr("disabled", "disabled");
    $("#chkUse_Before").attr("disabled", "disabled");
		
}

<%
'************************************************************************
'*	JS関数名    : asEnableShiyoukikan
'*	機能概要    : 使用期間・チェックボックスの活性化
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asEnableShiyoukikan(){
    //チェックボックスを活性化
    $("#chkUse_End").attr("disabled", false);
    $("#chkUse_Now").attr("disabled", false);
    $("#chkUse_Before").attr("disabled", false);

}
<%
'************************************************************************
'*	JS関数名    : asDispSelectbox
'*	機能概要    : 店舗セレクトの表示切替
'*	引数        : 0:店舗セレクト非表示　0以外:店舗セレクト表示
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asDispSelectbox(vFlg) {
	
	if (vFlg == 0){	    
	    //業態セレクトのみを表示
	   	$(".Class_TenpoSelect").hide();
	   	$("#Td_GyotaiSelect").width(650) 	   	   	
    }else{
        //業態セレクトと店舗セレクトを表示
      	$("#Td_GyotaiSelect").width(250)
      	$(".Class_TenpoSelect").show();    
    }
}





<%
'************************************************************************
'*	JS関数名    : asChangeHacchuBunruiTextbox
'*	機能概要    : 発注分類コード指定テキストボックスの切り替え
'*	引数        : 0:値指定 1:複数指定 2:前方一致 3:範囲指定
'*	備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asChangeHacchuBunruiTextbox(vFlg) {
    switch (vFlg) {
    
    //【値指定】【前方一致】
    case "<%=P_CON_INPUT_SHITEI_VALUE %>":
    case "<%=P_CON_INPUT_SHITEI_FRONTMATCH %>":

        $("#idtxtHacchuBunruiCD_T").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD_T").addClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_T").val('');
	
		$("#idtxtHacchuBunruiCD_F").show();
		$("#idtxtHacchuBunruiCD").hide();
	
		break;
	
	//【範囲指定】	
	case "<%= P_CON_INPUT_SHITEI_RANGE %>": 

		$("#idtxtHacchuBunruiCD_T").removeAttr("disabled");
		$("#idtxtHacchuBunruiCD_T").removeClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_T").val('');


		$("#idtxtHacchuBunruiCD_F").show();
		$("#idtxtHacchuBunruiCD").hide();
	
		break;
		
	//【複数指定】
	case "<%= P_CON_INPUT_SHITEI_MULTI %>": 

		$("#idtxtHacchuBunruiCD_T").attr("disabled", "disabled");
		$("#idtxtHacchuBunruiCD_T").addClass("txtDisabled");
		$("#idtxtHacchuBunruiCD_T").val('');

		$("#idtxtHacchuBunruiCD_F").hide();
		$("#idtxtHacchuBunruiCD").show();
	
		break;
	}       
}
// -->
</script>
<%
End Sub
%>
