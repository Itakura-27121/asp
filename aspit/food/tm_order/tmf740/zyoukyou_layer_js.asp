<!-- zyoukyou_layer_js.asp -->
<%
Response.Charset = "Shift_JIS" 
Sub asCreateJavascriptHtml_Zyoukyou()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Zyoukyou() 
'*  機能概要    : 登録状況DL画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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
			case "imgResetZ":	    // 入力リセット
			if (confirm(MSG_COMF016)) {
				asResetZ();
			}
			break;
			
			case "imgDownloadZ":	// ダウンロードボタン
			    //クッキー値保存
			    asSetCookieZ();
			    
			    //入力チェック
			    if (afCheckZ() == false ) break;			    
			    
			    //検索条件を保存
			    asHiddenSet2();
			    
                //ダウンロード状況レイヤー表示
			    asOpenPopupZyoukyouDLLayer(0);			   
			    break;
			    
			case "imgReturnZ":
			    //リロードフラグ無し
			    $("#abc").val(100);			    
			    //登録状況DLレイヤー表示
				asOpenPopupZyoukyouLayer(1);
				$("#idGyotaiSelector_Z").val($("input[name=hidZ_Gyotai]").val());       // 業態CDセット
				break;		
		}
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");		
	})			
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  関数名　　  : asResetZ() 
'*  機能概要　  : 初期値セット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asResetZ(){
    frmZyoukyou.reset();
    <% If apstrComType <> CON_TENPO Then %>
	    asChangeUnitZ();
    <% End If %>
    
    $("#idGyotaiSelector_Z").val("0").click();
    $("#idHacchuBunruiGyotaiSelector").val("0");
    $("#idHacchuBunruiSelector").val("0");
    $("#idTenpoSelector_Z").val("0").click();
    $("#idDLFileName").val("");
}

<%
'************************************************************************
'*	JS関数名    : asChangeUnitZ
'*	機能概要    : 表示条件の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asChangeUnitZ() {    
    // 業態選択時
    if($("#rdoUnitZ_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){        
        $("#idTenpoSelector_Z").val("0").click();         
        $("#idGyotaiHacchuBunrui").show();
        $("#idHacchuBunrui").hide();
        $("#idUnitTenpoZLab").prop("disabled",true);
        $("#idUnitTenpoZSel").prop("disabled",true);
    }else{ 
    // 店舗選択時
        $("#idUnitTenpoZLab").prop("disabled", false);
        $("#idUnitTenpoZSel").prop("disabled", false);
        $("#idGyotaiHacchuBunrui").hide();
        $("#idHacchuBunrui").show();    
    }
       
        
}

<%
'************************************************************************
'*	関数名      : asSetCookieZ
'*	機能概要	: クッキー生成
'*	引数		: なし
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asSetCookieZ() {
    <% If apstrComType <> CON_TENPO Then %>
	csSetCookie("C_rdoUnitZ", $("input[name=rdoUnitZ]:checked").val());     //表示対象[rdo]
	<% End IF %>
	csSetCookie("C_rdoNoneZ", $("input[name=rdoNoneZ]:checked").val());     //未設定食材[rdo]
	csSetCookie("C_rdoAssyuku", $("input[name=rdoAssyuku]:checked").val()); //圧縮形式[rdo]	
}

<%
'************************************************************************
'*  関数名　　  : afCheckZ() 
'*  機能概要　  : 入力チェック
'*  引数　　　  : 無し
'*  戻り値　　  : true/false
'*  備考　　　  : ダウンロード押下時
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function afCheckZ(){
   //必須チェック
   <% If apstrComType = CON_TENPO Then %>
   if ($("#idHacchuBunruiSelector").val() == null) {
            alert("発注分類名を選択してください");
            $("#idHacchuBunruiSelector").focus();
            return false;
        }
   <% Else %>   
   //【発注分類名】
   if($("#rdoUnitZ_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){
       if ($("#idHacchuBunruiGyotaiSelector").val() == null) {
            alert("発注分類名を選択してください");
            $("#idHacchuBunruiGyotaiSelector").focus();
            return false;
        }
    }else{
        //【店舗名】
        if ($("#idTenpoSelector_Z").val() == null) {
            alert("店舗名を選択してください");
            $("#idTenpoSelector_Z").focus();
            return false;
        }
        //【発注分類名】
        if ($("#idHacchuBunruiSelector").val() == null) {
            alert("発注分類名を選択してください");
            $("#idHacchuBunruiSelector").focus();
            return false;
        }
    }
    <% End If %>
    
    //【DLファイル名】３０Byteチェック、SQLチェック
    //--SQLチェック
    cfValidateSQL_ById("idDLFileName");
        
    //--全角⇒半角
    cfConvertToHankaku_ById("idDLFileName");
    
    //--桁数チェック
    if (!cfValidateLength_ById("idDLFileName", "30")) {        
		return false;
	}
    
    return true;
}

<%
'************************************************************************
'*	関数名      : asHiddenSet2
'*	機能概要	: 検索条件保存(登録状況)
'*	引数		: なし
'*  備考        : クッキー保存されていない分だけ登録
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asHiddenSet2() {

$("input[name=hidZ_Gyotai]").val($("#idGyotaiSelector_Z").val());       // 業態CDセット
$("input[name=hidZ_Tenpo]").val($("#idTenpoSelector_Z").val());         // 店舗CDセット

if($("input[name=rdoUnitZ]:checked").val() == <%= P_CON_UNIT_GYOTAI %>){
    $("input[name=hidZ_Hacchu]").val($("#idHacchuBunruiGyotaiSelector").val());   // 発注分類CDセット
}else{
    $("input[name=hidZ_Hacchu]").val($("#idHacchuBunruiSelector").val());   // 発注分類CDセット
}
$("input[name=hidZ_DLFileName]").val($("#idDLFileName").val());         // DLファイル名
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupZyoukyouDLLayer
'*  機能概要    : 登録状況ダウンロードのボタン押下後レイヤー表示(ajax)
'*  引数        : vMode 0:初期表示　1:再表示
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asOpenPopupZyoukyouDLLayer(vMode) {        
    //var xTenpoCd
    
    if(vMode == 0){
        var xTenpoNm=""
        var xHacchuNm=""
        var xHacchuCd=""
        var xCount
        
        <% If apstrComType <> CON_TENPO Then %>    
        //店舗名の取得
        if($('#idTenpoSelector_Z option:selected').val() != 0){
            xCount=0;
            $('#idTenpoSelector_Z option:selected').each(function() {
                xCount += 1;
                if (xTenpoNm == ""){
                    xTenpoNm = $(this).text();
                }    
            });
            xCount -= 1;
            if(xCount != 0){
                xTenpoNm = xTenpoNm + "、他" + xCount + "店舗"
            }
        }else{
            xTenpoNm = "選択無し"
        }
        
        //発注分類名の取得
        //〓表示条件により分岐
        if($("input[name=rdoUnitZ]:checked").val() == <%= P_CON_UNIT_GYOTAI %>){
            if($('#idHacchuBunruiGyotaiSelector option:selected').val() != 0){
                xCount=0;
                $('#idHacchuBunruiGyotaiSelector option:selected').each(function() {
                    xCount += 1;
                    if (xHacchuNm == ""){
                        xHacchuNm = $(this).text();                    
                        xHacchuCd = ("0000" + $(this).val()).slice(-5);                    
                    }else{
                        xHacchuCd = xHacchuCd + "," + ("0000" + $(this).val()).slice(-5);                    
                    }                
                });
                xCount -= 1;
                if(xCount != 0){
                    xHacchuNm = xHacchuNm + "、他" + xCount + "発注分類";                
                }
            }else{

                xHacchuNm = "選択無し"
            }      
        }else{
            if($('#idHacchuBunruiSelector option:selected').val() != 0){
                xCount=0;
                $('#idHacchuBunruiSelector option:selected').each(function() {
                    xCount += 1;
                    if (xHacchuNm == ""){
                        xHacchuNm = $(this).text();
                    }    
                });
                xCount -= 1;
                if(xCount != 0){
                    xHacchuNm = xHacchuNm + "、他" + xCount + "発注分類";
                }
            }else{
                xHacchuNm = "選択無し"
            }
            xHacchuCd= $("#idHacchuBunruiSelector").val().join();
        }
        <% Else %>
        if($('#idHacchuBunruiSelector option:selected').val() != 0){
            xCount=0;
            $('#idHacchuBunruiSelector option:selected').each(function() {
                xCount += 1;
                if (xHacchuNm == ""){
                    xHacchuNm = $(this).text();                    
                    xHacchuCd = ("0000" + $(this).val()).slice(-5);                    
                }else{
                    xHacchuCd = xHacchuCd + "," + ("0000" + $(this).val()).slice(-5);                    
                }                
            });
            xCount -= 1;
            if(xCount != 0){
                xHacchuNm = xHacchuNm + "、他" + xCount + "発注分類";                
            }
        }else{
            xHacchuNm = "選択無し"
        }

        <% End If %>
    }
    
	// 明細Divをクリア
	$("#idZyoukyouLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()	
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    <% If apstrComType <> CON_TENPO Then %>
        //hiddenに保存
        if(vMode == 0 ){            
            $("#hidZ_Unit").val($("input[name=rdoUnitZ]:checked").val());
            $("#hidZ_GyotaiNm").val($("#idGyotaiSelector_Z option:selected").text());
            $("#hidZ_TenpoNm").val(xTenpoNm);
            $("#hidZ_HacchuNm").val(xHacchuNm);
            $("#hidZ_Misettei").val($("input[name=rdoNoneZ]:checked").val());
            $("#hidZ_Asshuku").val($("input[name=rdoAssyuku]:checked").val());
	        var xDataMap = {
	              strLogName    : "<% = apstrLogName %>"                    //ログ名
	             ,strKitenDay   : "<% = apstrKitenDay %>"                   //基点日	         
	             ,intUnit       : $("input[name=rdoUnitZ]:checked").val()   //表示条件
	             ,intGyotaiCd   : $("#idGyotaiSelector_Z").val()            //業態コード（単一選択分）
	             ,strGyotaiNm   : afAjaxSearch_EscapeSJIS($("#idGyotaiSelector_Z option:selected").text())  //業態名		 
	             ,strTenpoCd    : $("#idTenpoSelector_Z").val().join()      //店舗コード（マルチ選択分）
	             ,strTenpoNm    : afAjaxSearch_EscapeSJIS(xTenpoNm)         //店舗名	         
	             ,strHacchuCd   : xHacchuCd                                 //発注分類コード（マルチ選択分）
	             ,strHacchuNm   : afAjaxSearch_EscapeSJIS(xHacchuNm)        //発注分類名
	             ,intMisettei   : $("input[name=rdoNoneZ]:checked").val()   //未設定食材（区分値）
	             ,strDLFileNm   : afAjaxSearch_EscapeSJIS($("#idDLFileName").val()) //DLファイル名
	             ,intAsshuku    : $("input[name=rdoAssyuku]:checked").val() //圧縮形式（区分値）
	             ,intInitFlg    : vMode                                     //初期表示ﾌﾗｸﾞ（0:初期表示)
	             ,strKizyunbi   : $("#idSelect_Common_Kizyunbi").val()
	             ,strAfter      : $("#idSelect_Common_After").val()
	             ,strNow        : $("#idSelect_Common_Now").val()
	             ,strBefore     : $("#idSelect_Common_Before").val()
	             ,strOr         : $("#idSelect_Common_Or").val()
	             ,strHacchu     : $("#idSelect_Common_Hacchu").val()
	             ,strZaiko      : $("#idSelect_Common_Zaiko").val()
            }
	    }else{
	        var xDataMap = {
	              strLogName    : "<% = apstrLogName %>"                            //ログ名
	             ,strKitenDay   : "<% = apstrKitenDay %>"                           //基点日
	             ,intUnit       : $("#hidZ_Unit").val()                             //表示条件
	             ,intGyotaiCd   : $("#hidZ_Gyotai").val()                           //業態コード（単一選択分）
	             ,strGyotaiNm   : afAjaxSearch_EscapeSJIS($("#hidZ_GyotaiNm").val())//業態名		 
	             ,strTenpoCd    : $("#hidZ_Tenpo").val()                            //店舗コード（マルチ選択分）
	             ,strTenpoNm    : afAjaxSearch_EscapeSJIS($("#hidZ_TenpoNm").val()) //店舗名
	             ,strHacchuCd   : $("#hidZ_Hacchu").val()                           //発注分類コード（マルチ選択分）
	             ,strHacchuNm   : afAjaxSearch_EscapeSJIS($("#hidZ_HacchuNm").val())//発注分類名
	             ,intMisettei   : $("#hidZ_Misettei").val()                         //未設定食材（区分値）
	             ,strDLFileNm   : afAjaxSearch_EscapeSJIS($("#hidZ_DLFileName").val()) //DLファイル名
	             ,intAsshuku    : $("#hidZ_Asshuku").val()                          //圧縮形式（区分値）
	             ,intInitFlg    : vMode                                             //初期表示ﾌﾗｸﾞ（0:初期表示)
	             ,strKizyunbi   : $("#idSelect_Common_Kizyunbi").val()
	             ,strAfter      : $("#idSelect_Common_After").val()
	             ,strNow        : $("#idSelect_Common_Now").val()
	             ,strBefore     : $("#idSelect_Common_Before").val()
	             ,strOr         : $("#idSelect_Common_Or").val()
	             ,strHacchu     : $("#idSelect_Common_Hacchu").val()
	             ,strZaiko      : $("#idSelect_Common_Zaiko").val()
            }
	    }
	<% else %>
	    //hiddenに保存
        if(vMode == 0 ){                    
            $("#hidZ_HacchuNm").val(xHacchuNm);
            $("#hidZ_Misettei").val($("input[name=rdoNoneZ]:checked").val());
            $("#hidZ_Asshuku").val($("input[name=rdoAssyuku]:checked").val());
            
	        var xDataMap = {
	              strLogName    : "<% = apstrLogName %>"                    //ログ名
	             ,strKitenDay   : "<% = apstrKitenDay %>"                   //基点日	         
	             ,intUnit       : "<% = P_CON_UNIT_TENPO %>"               //表示条件		          
	             ,strHacchuCd   : xHacchuCd                                 //発注分類コード（マルチ選択分）
	             ,strHacchuNm   : afAjaxSearch_EscapeSJIS(xHacchuNm)        //発注分類名
	             ,intMisettei   : $("input[name=rdoNoneZ]:checked").val()   //未設定食材（区分値）
	             ,strDLFileNm   : afAjaxSearch_EscapeSJIS($("#idDLFileName").val()) //DLファイル名
	             ,intAsshuku    : $("input[name=rdoAssyuku]:checked").val() //圧縮形式（区分値）
	             ,intInitFlg    : vMode                                     //初期表示ﾌﾗｸﾞ（0:初期表示)
	             ,strKizyunbi   : $("#idSelect_Common_Kizyunbi").val()
	             ,strAfter      : $("#idSelect_Common_After").val()
	             ,strNow        : $("#idSelect_Common_Now").val()
	             ,strBefore     : $("#idSelect_Common_Before").val()
	             ,strOr         : $("#idSelect_Common_Or").val()
	             ,strHacchu     : $("#idSelect_Common_Hacchu").val()
	             ,strZaiko      : $("#idSelect_Common_Zaiko").val()
            }
	    }else{
	        var xDataMap = {
	              strLogName    : "<% = apstrLogName %>"                            //ログ名
	             ,strKitenDay   : "<% = apstrKitenDay %>"                           //基点日
	             ,intUnit       : $("#hidZ_Unit").val()                             //表示条件
	             ,intUnit       : "<% = P_CON_UNIT_TENPO %>"                       //表示条件		 
	             ,strHacchuCd   : $("#hidZ_Hacchu").val()                           //発注分類コード（マルチ選択分）
	             ,strHacchuNm   : afAjaxSearch_EscapeSJIS($("#hidZ_HacchuNm").val())//発注分類名
	             ,intMisettei   : $("#hidZ_Misettei").val()                         //未設定食材（区分値）
	             ,strDLFileNm   : afAjaxSearch_EscapeSJIS($("#hidZ_DLFileName").val()) //DLファイル名
	             ,intAsshuku    : $("#hidZ_Asshuku").val()                          //圧縮形式（区分値）
	             ,intInitFlg    : vMode                                             //初期表示ﾌﾗｸﾞ（0:初期表示)
	             ,strKizyunbi   : $("#idSelect_Common_Kizyunbi").val()
	             ,strAfter      : $("#idSelect_Common_After").val()
	             ,strNow        : $("#idSelect_Common_Now").val()
	             ,strBefore     : $("#idSelect_Common_Before").val()
	             ,strOr         : $("#idSelect_Common_Or").val()
	             ,strHacchu     : $("#idSelect_Common_Hacchu").val()
	             ,strZaiko      : $("#idSelect_Common_Zaiko").val()
            }
	    }
	<% End If %>
	asDebugShowMap(xDataMap, "asOpenPopupZyoukyouDLLayer")	    
	$("#idZyoukyouLayerMeisai").load
		(  "../tmf740/zyoukyouDL_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupZyoukyouDLLayer_CallBack(text, status);}
		);
}

function asOpenPopupZyoukyouDLLayer_CallBack(text, status) {
	// セッション切れチェック	
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示		
		afShowLayer("idZyoukyouLayer");
		
		// 5秒後に画面更新
		if($("#abc").val() < 100){
		    setTimeout("asRelo()", 5000);	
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

function asRelo(){
    if ($("#abc").val() < 100){
        asOpenPopupZyoukyouDLLayer(1);
    }
}

// -->
</script>
<%
End Sub
%>
