<!-- copy_js.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Copy()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Copy() 
'*  機能概要    : 複写のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.10.23 発注分類設定単位変更時の不具合対応 by 森川
'************************************************************************

	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	Dim objBASP
	Dim xKigyo
    Dim xUnit
    Dim xGyotaiTenpo
    Dim xHacchu    
    
	'引継値を取得 
    Set objBASP  = Server.CreateObject("BASP21")
    xKigyo       = cfRequestToCStrWithBASP("hidCopyKigyo", objBASP)
    xUnit        = cfRequestToCStrWithBASP("hidCopyUnit", objBASP)
    xGyotaiTenpo = cfRequestToCStrWithBASP("hidCopyGyotaiTenpo", objBASP)
    xHacchu      = cfRequestToCStrWithBASP("hidCopyHacchu", objBASP)    
    Set objBASP  = Nothing
    
	'【レイヤーの読込】
	'■ログインユーザが「仕入先」以外の場合
    If Not apstrComType = CON_SIIRE Then
        Call csCreateTenpoSearchLayerHtml_Param(False)          '店舗検索レイヤー利用   
    '■ログインユーザが「仕入先」の場合
    Else
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)     '店舗検索レイヤー利用
    End If
    
    '【セレクト・検索用インクルードの読込】
	'■ログインユーザが「仕入先」以外の場合
	If apstrComType <> CON_SIIRE Then
	    '■ログインユーザが「店舗」以外の場合
	    If Not apstrComType = CON_TENPO Then	
	        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)                            '業態セレクト利用       
            Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)                              '店舗セレクト利用                       
            Call csIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiGyotaiSelector", apblnConst_DebugMode)    '発注分類セレクト（業態）利用
            Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)                                          '店舗検索レイヤー利用 
        End If
             
        Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiTenpoSelector", apblnConst_DebugMode)          '発注分類セレクト（店舗）利用               
                  
    '■ログインユーザが「仕入先」の場合
	Else
	    Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)                             '企業セレクト利用   
	    Call csIncludeHacchuBunruiGyotaiSelectHeader_Shiiresaki("idHacchuBunruiGyotaiSelector", apblnConst_DebugMode)   '発注分類セレクト（業態）利用
	    Call csIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki("idHacchuBunruiTenpoSelector", apblnConst_DebugMode)     '発注分類セレクト（店舗）利用
	    Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)                           '業態セレクト利用
	    Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)                             '店舗セレクト利用
	    Call csIncludeTenpoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                                        '店舗検索レイヤー利用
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
			
		    case "imgAllCheck": // 全選択
		        asMeisaiAllCheck(true);
		        break;
		        
		    case "imgNoAllCheck": // 全選択解除
		        asMeisaiAllCheck(false);
		        break;
		            
		    case "imgCmdCheck": // 確認
		        //複写先選択チェック
                if(!afCheckCopy()){ break;}
                // ステップ３へ
                asStep3();                
		        break; 
		    
		    case "imgCmdUpdate": //更新
    		    if (confirm('更新しますか？')==true){
		            asCopyUpdate();
		        }
		        break; 
		        
		    case "imgCmdSearch":	// 『検索実行』（コマンド）
                // 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asjSetCookie();
							
				// 入力検索条件をチェック
				if (afCheckInput() == false) {break;};
			
				// 検索実行
				asCopySearch();

				break;
			
			case "imgReset":    //リセット				
				if (confirm(MSG_COMF016)) {
					asReset(true);
				}
				break;
		    
		    case "imgCmdStop":    //複写中止
		        if (confirm('複写登録を終了しますか？')==true){
				    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				    frmReload.submit();
				}
				break;
		    
		    case "imgCmdBack":    //複写画面から戻る
		        frmReload.submit();
				break;
				
		    case "img_StepPrev":    //前のステップに戻る
				asStepPrev();
				break;   
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
	
    // コマンドボタンの表示制御
	$("img[name=imgCmdShohin]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
    
    // 食材コードのラジオボタン変更時処理
	$("input[name=rdoHacchuRange]").click(asChangeHacchuCodeShiteiMethod);
    
    //使用期間・ラベルの設定
	asSet_ShiyouKikan();
    
    // コマンドボタンの表示制御
    $("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdStop]").css("display", "block");
	
	// ステップ画像の表示制御
	asStepImageChange(1);
	
    // divJyoken内要素の表示制御
	asReset(false);
})
	
<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  関数名　　  : asSet_ShiyouKikan() 
'*  機能概要　  : 検索条件の使用期間データセット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 13.10.4 新規作成 by原田
'************************************************************************
%>
function asSet_ShiyouKikan(){
var xString
xString = $("#idRecordYear").val() + "/" + $("#idRecordMonth").val() + "/" + $("#idRecordDay").val();

$("#labUse_<%=P_CON_DATE_FIN %>").html(xString + "時点で使用終了");
$("#labUse_<%=P_CON_DATE_NOW %>").html(xString + "時点で使用中");
$("#labUse_<%=P_CON_DATE_BEFORE %>").html(xString + "時点で使用開始前");
afGetYoubi_R(); 

}
<%
'***********************************************************************
'*	JS関数名    : asMeisaiAllCheck
'*	機能概要    : 明細のチェックボックスを全てON　or 全てOFF
'*	引数        : vFlg(true:全選択　false:全選択解除）
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'***********************************************************************
%>
function asMeisaiAllCheck(vFlg){
    if(vFlg == true){
        for(i=0; i <= $("input[name=hidToCount]").val(); i++){
            $("#chkCopy_" + i).attr("checked", true);
        }
    }
    else{
        for(i=0; i <= $("input[name=hidToCount]").val(); i++){
            $("#chkCopy_" + i).attr("checked", false);
        }
    }
}

<%
'***********************************************************************
'*	JS関数名    : afCheckCopy
'*	機能概要    : 複写先が選択されているか否かチェック
'*	引数        : 無し
'*	戻り値      : チェックOK:True　チェック不備:False
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'***********************************************************************
%>
function afCheckCopy(){

	var i;
	var to = $("#hidToCount").val();
	for(i=0; i<=to; i++){
	    if($("#chkCopy_" + i).attr("checked") == true){
			return true;
		}
	}
	alert("複写先を選択してください");
	return false;
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_R
'*	機能概要		: 曜日名表示(基準日)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi_R() {
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeBunrui
'*	機能概要    : 発注分類の切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 14.10.23 発注分類設定単位変更時の不具合対応 by 森川
'************************************************************************
%>
function asChangeBunrui() {
   
	if ($("input[name=rdoUnitFrom]:checked").val() == "<%=P_CON_UNIT_FROM_GYOTAI %>"){
	    //業態名セレクトボックス表示
	    $("#id_cell_Gyotai").show();
	    $("#id_cell_Tenpo").hide();
	    $("#idHacchuBunrui_Gyotai").show();
	    $("#idHacchuBunrui_Tenpo").hide();
	    
	}else{
	    //店舗名セレクトボックス表示
	    $("#id_cell_Gyotai").hide();
        $("#id_cell_Tenpo").show();
        $("#idHacchuBunrui_Gyotai").hide();
	    $("#idHacchuBunrui_Tenpo").show();
	    
	}
	
	<%'発注分類の選択値のリセット' %>
	$('#idHacchuBunruiGyotaiSelector option:eq(0)').attr('selected','selected')
	$('#idHacchuBunruiTenpoSelector option:eq(0)').attr('selected','selected')
	<%'店舗セレクト・業態セレクトのリセット' %>
	<% If apstrComType = CON_SIIRE Then %>
        <%'--親セレクト読み込み中の場合は親セレクトによって初期化されるので処理を行わない--%>
        if (!$("#idKigyoSelector").attr("disabled")){
            cfLoadSelect_idGyotaiSelector();
            cfLoadSelect_idTenpoSelector();
        }
    <%Else %>
	    cfLoadSelect_idGyotaiSelector();
        cfLoadSelect_idTenpoSelector();
    <%End If %>
}

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asjSetCookie() {
	csSetCookie("rdoUnitTo", $("input[name=rdoUnitTo]:checked").val());
	csSetCookie("rdoHacchuRange", $("input[name=rdoHacchuRange]:checked").val());
	csSetCookie("chkUse_<%=P_CON_DATE_FIN %>", $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked"));
	csSetCookie("chkUse_<%=P_CON_DATE_NOW %>", $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked"));
	csSetCookie("chkUse_<%=P_CON_DATE_BEFORE %>", $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked"));
	csSetCookie("chkGyomu_<%=P_CON_GYOMU_OR %>", $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));
	csSetCookie("chkGyomu_<%=P_CON_GYOMU_ZAIKO %>", $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));
	csSetCookie("chkGyomu_<%=P_CON_GYOMU_HACCHU %>", $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));
}

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asReset(vResetFlg) {

	if (vResetFlg) {
		frmJCopyFrom.reset();
	}
	
	//●引き継ぎ値で初期化(複写元）	
    $("input[name=rdoUnitFrom]").val(["<% = xUnit %>"]);
    
    if($("input[name=rdoUnitFrom]:checked").val() == 1){
        $("#idGyotaiSelector").val("<% = xGyotaiTenpo %>");
        $("#idHacchuBunruiGyotaiSelector").val("<% = xHacchu %>");   
    }
    else{
        $("#idTenpoSelector").val("<% = xGyotaiTenpo %>");
        $("#idHacchuBunruiTenpoSelector").val("<% = xHacchu %>");   
    }
    
	//●Cookie値で初期化（複写先）
	// 発注分類設定単位
	xValue = asGetCookieWithDefault("rdoUnitTo", "<% = P_CON_RAD_UNIT_TO_DEFAULT %>");
	$("input[name=rdoUnitTo]").val([xValue]);
	asChangeBunrui();
	
	// 発注分類コード
	xValue = asGetCookieWithDefault("rdoHacchuRange", "<% = P_CON_RAD_HACCHURANGE_DEFAULT %>");
	$("input[name=rdoHacchuRange]").val([xValue]);
	asChangeHacchuCodeShiteiMethod();


	// 基準日(使用終了)
	xValue = asGetCookieWithDefault("chkUse_<%=P_CON_DATE_FIN %>", "<% = P_CON_CHK_DATE_DEFAULT %>");
	if(xValue == "true"){
	    $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked", true);
	}
	else{
	    $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked", false);
	}

	// 基準日(使用中)
	xValue = asGetCookieWithDefault("chkUse_<%=P_CON_DATE_NOW %>", "<% = P_CON_CHK_DATE_DEFAULT %>");
    if(xValue == "true"){
	    $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked", true);
	}
	else{
	    $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked", false);
	}

	// 基準日(使用前)
	xValue = asGetCookieWithDefault("chkUse_<%=P_CON_DATE_BEFORE %>", "<% = P_CON_CHK_DATE_DEFAULT %>");
    if(xValue == "true"){
	    $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked", true);
	}
	else{
	    $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked", false);
	}
    
    // 使用業務区分(発注・在庫)
	xValue = asGetCookieWithDefault("chkGyomu_<%=P_CON_GYOMU_OR %>", "<% = P_CON_CHK_GYOMU_DEFAULT %>");
    if(xValue == "true"){
	    $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked", true);
	}
	else{
	    $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked", false);
	}
	
	// 使用業務区分(発注)
	xValue = asGetCookieWithDefault("chkGyomu_<%=P_CON_GYOMU_HACCHU %>", "true");
    if(xValue == "true"){
	    $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked", true);
	}
	else{
	    $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked", false);
	}
	
    // 使用業務区分(在庫)
	xValue = asGetCookieWithDefault("chkGyomu_<%=P_CON_GYOMU_ZAIKO %>", "false");
    if(xValue == "true"){
	    $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked", true);
	}
	else{
	    $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked", false);
	}
	
	//基準日の曜日
	afGetYoubi_R();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asChangeHacchuCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeHacchuCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoHacchuRange]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_HACCHURANGE_VALUE %>":
	case "<%= P_CON_HACCHURANGE_FRONTMATCH %>":

		$("#idHacchuCode_To").attr("disabled", "disabled");
		$("#idHacchuCode_To").addClass("txtDisabled");
		$("#idHacchuCode_To").val('');
        $("#idHacchuCode_Multi").val('');
        
	
		$("#idHacchuCode_From").show();
		$("#idHacchuCode_Multi").hide();
		
		
		break;
		
	//【範囲指定】
	case "<%= P_CON_HACCHURANGE_FANGE %>": 

		$("#idHacchuCode_To").removeAttr("disabled");
		$("#idHacchuCode_To").removeClass("txtDisabled");
		$("#idHacchuCode_To").val('');
        $("#idHacchuCode_Multi").val('');

		$("#idHacchuCode_From").show();
		$("#idHacchuCode_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_HACCHURANGE_MULTI %>": 

		$("#idHacchuCode_To").attr("disabled", "disabled");
		$("#idHacchuCode_To").addClass("txtDisabled");
		$("#idHacchuCode_From").val('');
		$("#idHacchuCode_To").val('');

		$("#idHacchuCode_From").hide();
		$("#idHacchuCode_Multi").show();
		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeSelect
'*	機能概要    : 業態or店舗変更時処理
'*	引数        : vType     1:業態　2:店舗
'*	備考        : 発注分類の選択値、および仕入先の選択値を隠し要素にセット
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeSelect(vType){
    if (vType == <%= P_CON_UNIT_GYOTAI %>){
        $("#idhidHacchuBunruiGyotai").val($("#idHacchuBunruiGyotaiSelector").val());
    }
    else{
        $("#idhidHacchuBunruiTenpo").val($("#idHacchuBunruiTenpoSelector").val());
    }
    $("#idhidShiiresaki").val($("#idShiiresakiSelector").val());
}

<%
'************************************************************************
'*	JS関数名    : asChangeHacchuBunrui
'*	機能概要    : 発注分類変更時処理
'*	引数        : vType     1:業態　2:店舗
'*	備考        : 隠し項目と一致する店舗を選択
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asChangeHacchuBunrui(vType){   
    if (vType == <%= P_CON_UNIT_GYOTAI %>){
        if ($("#idhidHacchuBunruiGyotai").val() != "") {
            $('#idHacchuBunruiGyotaiSelector').val($("#idhidHacchuBunruiGyotai").val());
            $("#idhidHacchuBunruiGyotai").val("");
        }
    }
    else{
        if ($("#idhidHacchuBunruiTenpo").val() != "") {
            $('#idHacchuBunruiTenpoSelector').val($("#idhidHacchuBunruiTenpo").val());
            $("#idhidHacchuBunruiTenpo").val("");
        }
    }  
}

<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afCheckInput(){

	// 発注分類・必須チェック
	//■「業態」選択時
    if ($("input[name=rdoUnitFrom]:checked").val() == <%= P_CON_UNIT_FROM_GYOTAI %>){
        if ($("#idHacchuBunruiGyotaiSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
            $("#idHacchuBunruiGyotaiSelector").focus();
        	return(false);
        }
    }
    //■「店舗」選択時
    else{
        if ($("#idHacchuBunruiTenpoSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
            $("#idHacchuBunruiTenpoSelector").focus();
	        return(false);
        }
    }
         
	if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_MULTI %>) {
	// 発注分類コード（複数指定）
	    
	    //SQLチェック
        cfValidateSQL_ById('idHacchuCode_Multi');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idHacchuCode_Multi');
        
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xHacchuF =  $("#idHacchuCode_Multi").val()		
		xHacchuF = xHacchuF.replace(/\r\n/g, ",");
		xHacchuF = xHacchuF.replace(/\r/g, ",");
		xHacchuF = xHacchuF.replace(/\n/g, ",");
		xHacchuF = xHacchuF .replace(",,", ",");	

		var xTempArray = xHacchuF.split(",");
		
		for (var i in xTempArray) {	    
			if (xTempArray[i] != "") {
			    $("#hidHacchuCodeTmp").val( $.trim(xTempArray[i]) );
	            
	            // SQLチェック
                cfValidateSQL_ById('hidHacchuCodeTmp');
			    
			    //--全角⇒半角
                cfConvertToHankaku_ById('hidHacchuCodeTmp');
        
			    // 数値チェックTo
			    if (!cfValidateIsNumeric_ById("hidHacchuCodeTmp")){ 
			        $("#idHacchuCode_Multi").focus();
			        return false; 
			    }

				// 桁数チェック
				if (!cfValidateLength_ById("hidHacchuCodeTmp", '4')) {
				    $("#idHacchuCode_Multi").focus();
					return false;
				}
				
			} else {
				xTempArray.splice(i, 1);
			}
		}
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			return false;
		}		
	} else {
	// 発注分類コード（複数指定以外）
	    
	    // SQLチェック
        cfValidateSQL_ById('idHacchuCode_From');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idHacchuCode_From');
        
	    // 数値チェックFrom
        if (!cfValidateIsNumeric_ById("idHacchuCode_From")){ 
            return false; 
        }

	    // 桁数チェックFrom
		if (!cfValidateLength_ById("idHacchuCode_From", '4')) {
			return false;
		}

		if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_FANGE %>) {
		    // SQLチェック
            cfValidateSQL_ById('idHacchuCode_To');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idHacchuCode_To');
        
			// 数値チェックTo
			if (!cfValidateIsNumeric_ById("idHacchuCode_To")){ 
			    return false; 
			}
			
			// 桁数チェックTo
		    if (!cfValidateLength_ById("idHacchuCode_To", '4')) {
			    $("#idHacchuCode_To").focus();
			    return false;
		    }
		    
		    //大小比較
			if (!(cfValidateNumCompare_ById('idHacchuCode_From', 'idHacchuCode_To'))) {
				return false;
			}	
		}
	}

	// 発注分類名称：SQLチェック、桁数チェック
	cfValidateSQL_ById('idHacchuName');
	
	if (cfValidateZenkakuLength_ById('idHacchuName', '20')==false){
		return false;
	}	
    
	//基準日チェック（管理者ﾛｸﾞｲﾝ時）
    <% If apstrComType_sub = CON_ASPIT Then %>
        if (($("#idRecordYear").val() == "" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == ""){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idRecordYear');
            
            //--基準日数値
            if (!cfValidateIsNumeric_ById("idRecordYear")){ 
                return false; 
            }
            
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){
                if (!cfValidateYearRange_ById("idRecordYear")){ 
                    return false; 
                }
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            } 	
         }   
	<% End If %>
	
    //基準日チェック（管理者以外ﾛｸﾞｲﾝ）
	<% If Not apstrComType_sub = CON_ASPIT Then %>
	    // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "0" && $("#idRecordMonth").val() == "0" && $("#idRecordDay").val() == "0") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "0" || $("#idRecordMonth").val() == "0" || $("#idRecordDay").val() == "0"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == "0"){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
                return false;
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
         } 	
    <% End If %>
    
    //取扱期間の未選択チェック
	if( ($("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked") == false) &&
        ($("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked") == false) &&
	    ($("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked") == false)){
	        alert("基準日を選択してください。");
	        $("#chkUse_<%=P_CON_DATE_FIN %>").focus();
	        return false;
    }
    
	//使用業務区分の未選択チェック
	if( ($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == false) &&
        ($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == false) &&
	    ($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == false)){
	        alert("使用業務区分を選択してください。");
	        $("#chkGyomu_<%=P_CON_GYOMU_OR %>").focus();
	        return false;
    }
    
	return　true;
}


<%
'************************************************************************
'*	JS関数名    : afCheck_Table
'*	機能概要    : 明細のチェック処理＆登録用の変更フラグの設定
'*	引数        : vFlag 　True:検索時 False:ページ切替時
'*	引数        : vUpdateFlag 　1:更新ボタン押下 0:更新ボタン以外
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function afCheck_Table(vFlag,vUpdateFlag){
	if ($('input[name=chkSelection]').length){
		var jMaxLen = $('input[name=chkSelection]').length;
		var jIdx;
		var jCheckChangeFlag = false;
		var jChangeText = '';	//変更フラグの値(カンマ編集)
		var jChangeVal  = '';	//変更フラグの値
		var jCheckSelectionText  = '';	//選択状況の値(カンマ編集)
		var jCheckPriorityText  = '';	//優先順位状況の値(カンマ編集)
		var jCheckColor  = '';	        //色設定状況の値(カンマ編集)
		var jUpdate = 0;                //更新フラグ
		
		for (jIdx=0; jIdx<jMaxLen; jIdx++){
		    //登録用の値をセット
			jChangeVal = 0;

			//画面のチェックに変更がある場合、変更フラグを立てる
			if (( $('#hidDispSelection_' + jIdx).val()!=(($('#chkSelection_' + jIdx).attr('checked')) ? 1: 0) )
			    || ( $('#hidDispPriority_' + jIdx).val()!=($('#txtPriority_' + jIdx).val()))) {
			    
				jCheckChangeFlag = true;
				jChangeVal = 1;
			}
			
			//カンマ区切り
			if (jIdx > 0){
				jChangeText += ',';
				jCheckSelectionText  += ',';
				jCheckPriorityText  += ',';
				jCheckColor  += ',';
			}
			
			//現在の値を取得
			jChangeText += jChangeVal;
			jCheckSelectionText  += (($('#chkSelection_' + jIdx).attr('checked')) ? 1: 0);
			if($('#txtPriority_' + jIdx).val() == "" ){
			    jCheckPriorityText += null;
			}
			else{
			    jCheckPriorityText   += ($('#txtPriority_' + jIdx).val());
			}
		}
		
		if (jCheckChangeFlag==true){
			if (vFlag == false){
			    if(vUpdateFlag == 0){
			        if (confirm('確認情報を保持しますか？')==false){
				        //変更フラグをリセット(ワークに更新させない)
				        jChangeText = '';
				        jCheckSelectionText  = '';
				        jCheckPriorityText  = '';
				        jCheckColor         = '';
				        jUpdate　　　　　　 = 0;
			        }
			     }
			     else{
			        //マスタ更新フラグ付ける
					jUpdate　　　　　　 = 1;
				}
			}
			else{
			    if (confirm('更新後検索実行しますが、よろしいですか？')==true){
					//マスタ更新フラグ付ける
					jUpdate　　　　　　 = 1;
				}
		    }
		}else{
			//変更フラグをリセット(ワークに更新させない)
			jChangeText = '';
			jCheckSelectionText  = '';
			jCheckPriorityText  = '';
			jCheckColor         = '';
			jUpdate　　　　　　 = 0;
		}
		$('#hidChangeKubun').val(jChangeText);
		$('#hidChkSelection').val(jCheckSelectionText);
		$('#hidTxtPriority').val(jCheckPriorityText);
		$('#hidIntColor').val(jCheckColor);		
		$('#hidIntUpdate').val(jUpdate);
	}
}

<%
'************************************************************************
'*	JS関数名    : asCopySearch
'*	機能概要    : 複写元、複写先検索(ajax)
'*	引数        : なし
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asCopySearch() {  
    var lngKigyoCd;
    var xHacchuCd_From;
    var xGyomu_Or       //在庫・発注で使用
    var xGyomu_Hacchu   //発注での未使用
    var xGyomu_Zaiko    //在庫でのみ使用
    
    //使用業務区分の表示制御により場合分け
    if($("#idhidShowFlg").val() == "True"){
        xGyomu_Or     = $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")       //使用業務区分（発注・在庫）[chk]
	    xGyomu_Hacchu = $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")   //使用業務区分（発注）[chk]
	    xGyomu_Zaiko  = $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")    //使用業務区分（在庫）[chk]
    }else{
        xGyomu_Or     = "true"
	    xGyomu_Hacchu = "true"
	    xGyomu_Zaiko  = "false"
	}
	
    //■ログインユーザが「仕入先」の場合
	if (<%= apstrComType %> == <%= CON_SIIRE %>){
	    lngKigyoCd = "<%= xKigyo %>"; 
	}
	else{
	    lngKigyoCd = "<% = aplngLogonKigyoCd %>";
	}
	
    //発注分類コード取得
    if($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_MULTI %>){
		// 複数選択時
		xHacchuCd_From = $("#idHacchuCode_Multi").val();
		xHacchuCd_From = xHacchuCd_From.replace(/\r\n/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(/\r/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(/\n/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(",,", ",");
        xTempArray = xHacchuCd_From.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xHacchuCd_From = xTempArray.join(",");
	}else{
		// 複数選択以外
		xHacchuCd_From = $("#idHacchuCode_From" ).val()
	}    

    var vModeFrom;  //複写元が業態か店舗か
    if($("input[name=rdoUnitFrom]:checked").val() == "<%= P_CON_UNIT_GYOTAI %>"){
        vModeFrom = "<%= P_CON_UNIT_GYOTAI %>";
    }else{
        vModeFrom = "<%= P_CON_UNIT_TENPO %>";
    }
    
    var vModeTo;  //複写先が業態か店舗か
    if($("input[name=rdoUnitTo]:checked").val() == "<%= P_CON_UNIT_GYOTAI %>"){
        vModeTo = "<%= P_CON_UNIT_GYOTAI %>";
    }else{
        vModeTo = "<%= P_CON_UNIT_TENPO %>";
    }
    
	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    //■複写元「業態」の場合
	if (vModeFrom == "<%= P_CON_UNIT_FROM_GYOTAI %>"){
        var xDataMap = {
              strLogName            : "<% = apstrLogName %>"
            , lngKigyoCd            : lngKigyoCd                                                //企業CD
	        
	        //複写元
	        , intUnitFrom           : $("input[name=rdoUnitFrom]:checked").val()                //発注分類設定単位[rdo]
	        , intGyotaiTenpo        : $("#idGyotaiSelector" ).val()                             //業態コード
	        , intHacchu             : $("#idHacchuBunruiGyotaiSelector" ).val()                 //業態発注分類コード
	        	        
	        //複写先
	        , intUnitTo             : $("input[name=rdoUnitTo]:checked").val()                  //発注分類設定単位[rdo]
	        , intHacchuCode_From    : xHacchuCd_From                                            //発注分類コード(FROM)
	        , intHacchuCode_To      : $("#idHacchuCode_To" ).val()                              //発注分類コード(TO)
	        , intHacchuRange        : $("input[name=rdoHacchuRange]:checked").val()             //発注分類指定範囲[rdo]
	        , strHacchuName         : afAjaxSearch_EscapeSJIS($("#idHacchuName").val())         //発注分類名称
	        , intRecordYear         : $("#idRecordYear" ).val()                                 //基準日（年）
		    , intRecordMonth        : $("#idRecordMonth" ).val()                                //基準日（月）
		    , intRecordDay          : $("#idRecordDay" ).val()                                  //基準日（日）
	        , blnUse_Fin            : $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked")         //基準日時点で使用終了[chk]
	        , blnUse_Now            : $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked")         //基準日時点で使用中[chk]
	        , blnUse_Before         : $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked")      //基準日時点で使用開始前[chk]
	        , blnGyomuOr            : xGyomu_Or       //使用業務区分（発注・在庫）[chk]
	        , blnGyomuHacchu        : xGyomu_Hacchu   //使用業務区分（発注）[chk]
	        , blnGyomuZaiko         : xGyomu_Zaiko    //使用業務区分（在庫）[chk]
        }   
    }
	
	//■複写元が「店舗」の場合
	else{
        var xDataMap = {
              strLogName            : "<% = apstrLogName %>"
            , lngKigyoCd            : lngKigyoCd                                                //企業CD
	        
	        //複写元
	        , intUnitFrom           : $("input[name=rdoUnitFrom]:checked").val()                //発注分類設定単位[rdo]
	        , intGyotaiTenpo        : $("#idTenpoSelector" ).val()                              //店舗コード
	        , intHacchu             : $("#idHacchuBunruiTenpoSelector" ).val()                  //店舗発注分類コード
	        	        
	        //複写先
	        , intUnitTo             : $("input[name=rdoUnitTo]:checked").val()                  //発注分類設定単位[rdo]
	        , intHacchuCode_From    : xHacchuCd_From                                            //発注分類コード(FROM)
	        , intHacchuCode_To      : $("#idHacchuCode_To" ).val()                              //発注分類コード(TO)
	        , intHacchuRange        : $("input[name=rdoHacchuRange]:checked").val()             //発注分類指定範囲[rdo]
	        , strHacchuName         : afAjaxSearch_EscapeSJIS($("#idHacchuName").val())         //発注分類名称
	        , intRecordYear         : $("#idRecordYear" ).val()                                 //基準日（年）
		    , intRecordMonth        : $("#idRecordMonth" ).val()                                //基準日（月）
		    , intRecordDay          : $("#idRecordDay" ).val()                                  //基準日（日）
	        , blnUse_Fin            : $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked")         //基準日時点で使用終了[chk]
	        , blnUse_Now            : $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked")         //基準日時点で使用中[chk]
	        , blnUse_Before         : $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked")      //基準日時点で使用開始前[chk]
	        , blnGyomuOr            : xGyomu_Or      //使用業務区分（発注・在庫）[chk]
	        , blnGyomuHacchu        : xGyomu_Hacchu  //使用業務区分（発注）[chk]
	        , blnGyomuZaiko         : xGyomu_Zaiko   //使用業務区分（在庫）[chk]
        }   
    }
	
	asDebugShowMap(xDataMap)
	
	$("#divCopyResult").load
		(  "copy_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asCopySearch_CallBack(text, status);}
		);  	
}

<%
'************************************************************************
'*	JS関数名    : asCopySearch_CallBack
'*	機能概要    : コールバック(明細)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asCopySearch_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細表示切替
	    $("img[name=imgCmdSearch]").css("display", "none");
	    asStepImageChange(2);
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divCopyResult").html(text);
		$("#divCopyResult").show();
		<%End If%>
	}
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCopyUpdate
'*	機能概要    : 複写登録(ajax)
'*	引数        : なし
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asCopyUpdate() {  

    var lngKigyoCd;
    var intToCount = 0;
    var intArrCd_To = "";       //店舗・業態コード（カンマ区切り）
	var intArrHachuCd_To = "";  //発注分類コード（カンマ区切り）
	
	// 明細Divをクリア
	$("#divCopyResult").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});  
		
	for(i=0; i<=$("#hidToCount").val(); i++){
	    
	    //複写元と複写先が同じならば処理をしない
	    if(($("#hidGyotaiTenpo_From" ).val() != $("#hidGyotaiTenpo_To_" + i ).val()) || 
	        ($("#hidHacchu_From" ).val() != $("#hidHacchu_To_" + i ).val()) ||
	        ($("#hidUnit_From" ).val() != $("#hidUnit_To").val()))
	        {
	            //チェックが付いていなければ処理をしない
                if($("#chkCopy_" + i).attr("checked") != false){     
	                intArrCd_To      += $("#hidGyotaiTenpo_To_" + i ).val();
	                intArrHachuCd_To += $("#hidHacchu_To_" + i ).val();
            	    
	                intArrCd_To += ',';
	                intArrHachuCd_To  += ',';
        	        
	                intToCount ++;
	            }
	        }
	}
	
	//■ログインユーザが「仕入先」の場合
	<% If apstrComType = CON_SIIRE Then %>
	    lngKigyoCd = "<%= xKigyo %>"
	<% Else %>
	    lngKigyoCd = "<% = aplngLogonKigyoCd %>"
	<% End If %>
	
	var xDataMap = {
	                  strLogName            : "<% = apstrLogName %>"
                    , lngKigyoCd            : lngKigyoCd                                    //企業CD
        	        
	                //複写元
	                , intUnit_From          : $("input[name=rdoUnitFrom]:checked").val()    //発注分類設定単位[rdo]
	                , intGyotaiTenpo_From   : $("#hidGyotaiTenpo_From" ).val()              //業態コード
	                , intHacchu_From        : $("#hidHacchu_From" ).val()                   //業態発注分類コード
        	        	        
	                //複写先
	                , intUnit_To            : $("input[name=rdoUnitTo]:checked").val()      //発注分類設定単位[rdo]
	                , intArrCd_To           : intArrCd_To                                   //業態コード
	                , intArrHachuCd_To      : intArrHachuCd_To                              //業態発注分類コード
	                , intToCount            : intToCount                                    //複写先件数
            }
            
	        asDebugShowMap(xDataMap)
        	
	        $("#divCopyResult").load
		        (  "copy_ajax_Update.asp"
		          , xDataMap
		          , function(text, status) {asCopyUpdate_CallBack(text, status);}
		        );
}

<%
'************************************************************************
'*	JS関数名    : asCopyUpdate_CallBack
'*	機能概要    : コールバック(更新)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
function asCopyUpdate_CallBack(text, status) {
    
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// 明細Divを表示化
	    $("#divCopyResult").show();		
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divCopyResult").html(text);
		$("#divCopyResult").show();
		<%End If%>
	}
    
    asStepImageChange(4)
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asStepImageChange
'*	機能概要    : ステップ画像・ボタン表示非表示を切り替え
'*	引数        : vFlg      ：ステップ数
'*	備考        : 無し
'*  更新履歴    : Rev 14.01.28 新規作成 by 原田
'************************************************************************
%>
function asStepImageChange(vFlg) {
    switch(vFlg) {
        case 1:     //ステップ1
            //ステップ画像
            $("img[name=imgStep1_off]").css("display", "none");
            $("img[name=imgStep1_on]").css("display", "block");
            $("img[name=imgStep2_off]").css("display", "block");
            $("img[name=imgStep2_on]").css("display", "none");
            $("img[name=imgStep3_off]").css("display", "block");
            $("img[name=imgStep3_on]").css("display", "none");
            $("img[name=img_StepPrev]").css("display", "none");
            $("img[name=imgCmdCheck]").css("display", "none");
            $("img[name=imgCmdSearch]").css("display", "block");
            $("#divCopy").show();		
		    $("#divCopyResult").hide();		
            break;
        case 2:     //ステップ2
            //ステップ画像
            $("img[name=imgStep1_off]").css("display", "block");
            $("img[name=imgStep1_on]").css("display", "none");
            $("img[name=imgStep2_off]").css("display", "none");
            $("img[name=imgStep2_on]").css("display", "block");
            $("img[name=imgStep3_off]").css("display", "block");
            $("img[name=imgStep3_on]").css("display", "none");
            $("img[name=img_StepPrev]").css("display", "block");  
            $("img[name=imgCmdUpdate]").css("display", "none");          
            if($("#hidToCount_sub").val() >0){
                $("img[name=imgCmdCheck]").css("display", "block");         	    
                $("img[name=imgAllCheck]").css("display", "block");
                $("img[name=imgNoAllCheck]").css("display", "block");
            }else{
                $("img[name=imgCmdCheck]").css("display", "none");         	    
                $("img[name=imgAllCheck]").css("display", "none");
                $("img[name=imgNoAllCheck]").css("display", "none");
            }
		    $("#divCopy").hide();		
		    $("#divCopyResult").show();
            break;
        case 3:     //ステップ3
            //ステップ画像
            $("img[name=imgStep1_off]").css("display", "block");
            $("img[name=imgStep1_on]").css("display", "none");
            $("img[name=imgStep2_off]").css("display", "block");
            $("img[name=imgStep2_on]").css("display", "none");
            $("img[name=imgStep3_off]").css("display", "none");
            $("img[name=imgStep3_on]").css("display", "block");
            $("img[name=img_StepPrev]").css("display", "block");	
            $("img[name=imgCmdCheck]").css("display", "none");
            $("img[name=imgCmdUpdate]").css("display", "block");
            $("img[name=imgAllCheck]").css("display", "none");
            $("img[name=imgNoAllCheck]").css("display", "none");
            break;
        case 4:     //更新終了
            $("img[name=imgStep1_off]").css("display", "none");
            $("img[name=imgStep1_on]").css("display", "none");
            $("img[name=imgStep2_off]").css("display", "none");
            $("img[name=imgStep2_on]").css("display", "none");
            $("img[name=imgStep3_off]").css("display", "none");
            $("img[name=imgStep3_on]").css("display", "none");
            $("img[name=img_StepPrev]").css("display", "none");	
            $("img[name=imgCmdCheck]").css("display", "none");
            $("img[name=imgCmdUpdate]").css("display", "none");
            $("img[name=imgCmdStop]").css("display", "none");
            $("img[name=imgCmdBack]").css("display", "block");
            break;
    }    
}

<%
'************************************************************************
'*	JS関数名    : asStepPrev
'*	機能概要    : 前のステップへ戻る
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.01.28 新規作成 by 原田
'************************************************************************
%>
function asStepPrev() {
    
    //ステップ2から戻る
    if($("img[name=imgStep2_on]").css("display") == "block"){
        asStepImageChange(1);
    }
    else{
    //ステップ3から戻る
        asStepImageChange(2);
        $("[name=nameHide]").show();
        $("[name=nameTR]").show();
    }   
}


<%
'************************************************************************
'*	JS関数名    : asStep3
'*	機能概要    : ステップ3へ移行
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.01.28 新規作成 by 原田
'************************************************************************
%>
function asStep3() {

    //複写先編集（step3)
    for(var i=0; i<=$("#hidToCount").val()+1; i++){
        if ($("#chkCopy_" + i).attr("checked") == false) {
            $("#tr_" + i).hide();
        }
    }

    $("[name=nameHide]").hide();
    
    asStepImageChange(3);
}
// -->
</script>
<%  
End Sub
%>
