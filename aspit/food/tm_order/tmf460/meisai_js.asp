<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 店舗営業所設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)	
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)			
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").attr("disabled", "true");
				
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 %>
				csSetCookie("C_sel_MaxCount", $("#selDisplayCount").val());                                 //表示件数[sel]
				csSetCookie("C_chk_None", $("#chkSettei_<%=P_CON_SETTEI_NASI %>").attr("checked"));         //設定状況（未設定）[chk]	
	            csSetCookie("C_chk_ZiEigyo", $("#chkSettei_<%=P_CON_SETTEI_ZUMI %>").attr("checked"));      //設定状況（設定済：自営業）[chk]
	            csSetCookie("C_chk_TaEigyo", $("#chkSettei_<%=P_CON_SETTEI_EIGYOU %>").attr("checked"));    //設定状況（設定済：他営業）[chk]
	            csSetCookie("C_chk_Tanni", $("#chkHyozi").attr("checked"));                                 //表示単位[chk]
	            	            
				<%'入力検索条件を検証する %>
				if (!afValidateInput()) {
					break;
				}
				
				<%'再検索確認 %>
				if($("#hidWkFlg").val() == "True"){
				    if(!confirm("設定が更新されていません。よろしいですか？")){
			            break;
			        }
			    }
				
				<%'hidden項目に件数/方向をセット %>
				$("#hidMaxCount").val($("#selDisplayCount").val());
				$("#hidPageHoukou").val(0);																							
				
				//警告表示制御
				$("#hidChangeFlg").val("false");
				
				<%'検索実行 %>
				asMeisaiSearch(0);
								
				break;
			
			case "imgCmdUpdate":	<%'『更新』（コマンド） %>			    			    
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);								
				
				//警告表示制御
				$("#hidChangeFlg").val("false");
				
				<%'更新実行 %>
				asMeisaiUpdate();
				break;
							
			case "imgReset":	<%'『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
				    asInitialize(true);
				}
				break;
					
			
			//--------明細部のボタン関連--------------------------
			case "imgKensaku":  <%' 営業所コード検索 %>
			    asSetEigyousyoCd();
			    break;
			
			case "imgAllHanei":  <%' 全反映 %>
			    $('#hidChangeFlg').val('false');
    			asSetTenpoCdAll(); 
    			asMeisaiSearch(2);
			    break;
			
			case "imgAllClear":  <%' 全クリア %>
			    $('#hidChangeFlg').val('false');		    
    			asSetTenpoCdAll(); 
    			asMeisaiSearch(3);
			    break;
			    
			//--------ページ切替関連------------------------------
			case "imgFirstPage":    <%' 先頭ページに戻る %>			    
				$("#hidChangeFlg").val("false");
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(4);
				break;

		    case "imgPrevPage":     <%' 前ページに戻る %>
		        $("#hidChangeFlg").val("false");
		        $("#hidPageHoukou").val(2);
		        $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(4);
				break;

			case "imgNextPage":     <%' 次ページに進む %>
			    $("#hidChangeFlg").val("false");
			    $("#hidPageHoukou").val(1);
			    $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(4);
				break;
		    
		    case "imgLastPage":     <%' 最終ページに進む %>
		        $("#hidChangeFlg").val("false");
				$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $('#selKensu').val());
                $("#hidPageHoukou").val(1);
                $("#hidMaxCount").val($('#selKensu').val());
                asMeisaiSearch(4);                                
				break;
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").removeAttr("disabled");
		
	})        
    
	<%'表示初期化処理 %>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	frmKensaku.reset();	
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
		$("img[name=imgCmdSearch]").show();		
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();
	}
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}


<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 %>
	if (vFlg) {
		$("#idSearchLayer").attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}

<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#selKensu').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(4);
}
<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(4);
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function afValidateInput(){	
	<%'店舗必須チェック %>
	if ($("#idTenpoSelector").val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, '店舗'));
        $("#idTenpoSelector").focus();
        return false;
    }
	
	<%'設定状況必須チェック %>
	<% If apintLogonEigyoshoCd <> 0 Then %>
	if( ($("#chkSettei_<%=P_CON_SETTEI_NASI %>").attr("checked") == false) &&
        ($("#chkSettei_<%=P_CON_SETTEI_ZUMI %>").attr("checked") == false) &&
	    ($("#chkSettei_<%=P_CON_SETTEI_EIGYOU %>").attr("checked") == false)){
	        alert("設定状況を選択してください。");
	        $("#chkSettei_<%=P_CON_SETTEI_NASI %>").focus();
	        return false;
    }
    <% Else %>
    if( ($("#chkSettei_<%=P_CON_SETTEI_NASI %>").attr("checked") == false) &&
	    ($("#chkSettei_<%=P_CON_SETTEI_EIGYOU %>").attr("checked") == false)){
	        alert("設定状況を選択してください。");
	        $("#chkSettei_<%=P_CON_SETTEI_NASI %>").focus();
	        return false;
    }
    <% End If %>
	return true;
}


<%
'************************************************************************
'*  JS関数名    : asSetTenpoCd
'*  機能概要    : 選択店舗CDをAjax受け渡しhidden項目にセット(行番号も保存）
'*  引数        : vIdx :行
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asSetTenpoCd(vIdx) {    
    $("#hidSelectTenpo").val($("#hidSelectTenpo_" + vIdx).val());
    $("#hidSelectGyou").val(vIdx);
    //全てﾌﾗｸﾞOFF
    $("#hidSelectAll").val(false);
}

<%
'************************************************************************
'*  JS関数名    : asSetTenpoCdAll
'*  機能概要    : 選択店舗CDをAjax受け渡しhidden項目にセット(行番号も保存）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asSetTenpoCdAll() {
var i
var vStr = "";

    for(i=0; i<$("#hidViewRcd").val(); i++){
        if(vStr == ""){
            vStr = $("#hidSelectTenpo_" + i).val();
        }else{
            vStr = vStr + "," + $("#hidSelectTenpo_" + i).val();
        }
        $("#hidSelectTenpo").val(vStr);
    }
    //全てﾌﾗｸﾞON
    $("#hidSelectAll").val(true);
}

<%
'************************************************************************
'*  JS関数名    : asSetEigyousyoCd
'*  機能概要    : テキストボックスに入力された営業所コードをセレクトにセット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asSetEigyousyoCd() {
    if($("#idEigyousyoCd").val() == ""){
        $("#idEigyousyoCd").focus();
        alert("営業所コードを入力してください。")
    }else{
        // 全角⇒半角
        cfConvertToHankaku_ById("idEigyousyoCd");
        // 数値チェック
        if (!cfValidateIsCode_ById("idEigyousyoCd", 1)) {
		    return;
	    }
	    
        $("#idEigyoshoSelectorM").val($("#idEigyousyoCd").val());
        if($("#idEigyoshoSelectorM").val() != $("#idEigyousyoCd").val()){
            alert("入力された営業所コードは存在しません。")
            return;
        }
        //警告  
        if(<%=apstrComType%> == <%=CON_SIIRE%> && <%=apintLogonEigyoshoCd%> != 0 && <%=apintLogonEigyoshoCd%> != $("#idEigyoshoSelectorM").val()){
            alert("自営業所と異なる営業所を選択しています。")
            return;
        }        
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeEigyousyoCd
'*  機能概要    : 営業所コードのセレクト内容変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asChangeEigyousyoCd() {    
    //処理を通る条件    
    if($("#hidChangeFlg").val() == "ture"){    
        //警告
        if(<%=apstrComType%> == <%=CON_SIIRE%> && <%=apintLogonEigyoshoCd%> != 0 && <%=apintLogonEigyoshoCd%> != $("#idEigyoshoSelectorM").val()){
            alert("自営業所と異なる営業所を選択しています。")
        }  
    }else{        
        $("#hidChangeFlg").val("ture");
    }
}

<%
'************************************************************************
'*  JS関数名    : afCheckMeisai
'*  機能概要    : ワーク更新前チェック
'*  引数        : vMode 0:通常検索 1:解除ボタン 2:反映ボタン 3:クリアボタン 4:ページ切替
'*  引数        : vAllFlg true:全て false:個別
'*  戻り値      : true/false　成功/失敗
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function afCheckMeisai(vMode,vAllFlg) { 
var xCount = 0;
var xNum = 0;   
var xFlg1 = false;
var xFlg2 = false;

var i;

    switch(vMode){
        case 0 : //通常検索
            //店舗名称        
            $('#idTenpoSelector option:selected').each(function() {
                xCount += 1;
            });
            
            $('#idTenpoSelector option:selected').each(function() {
                $('#hidTenpoNm').val($(this).text());
                xNum = $(this).val();                
                return false;
            });
            
            if(xNum == 0){                
                $('#hidTenpoNm').val('選択無し');                
            }else if(xCount > 1){
                $('#hidTenpoNm').val($('#hidTenpoNm').val() + ' 他' + (xCount-1) + '項目');
            }
            break;
        case 1 : //解除
            if(!confirm("営業所設定が無くなります。\n現在発注しているデータを受けることが出来なくなります。\nまた今後発注することも出来なくなります。よろしいですか？")){
                return false;
            }
            if($("#hidMikakutei_"+$("#hidSelectGyou").val()).val() == 1){
                if(!confirm("出荷未確定の伝票が存在します。よろしいですか？")){
                    return false;
                }
            }
            break;
        case 2 : //反映
            //個別
            if (vAllFlg == "false") {
                if($("#hidEigyousyo_"+$("#hidSelectGyou").val()).val() != $("#idEigyoshoSelectorM").val() && $("#hidEigyousyo_"+$("#hidSelectGyou").val()).val() != 0){
                    if(!confirm("他営業所が設定済みの店舗に対して変更を行います。\nよろしいですか？")){
                        return false;
                    }
                }
                if($("#hidMikakutei_"+$("#hidSelectGyou").val()).val() == 1){
                    if(!confirm("出荷未確定の伝票が存在します。よろしいですか？")){
                        return false;
                    }
                }
            }else{
            //全て
                for(i=0; i<$("#hidViewRcd").val(); i++){              
                   if($("#hidEigyousyo_"+i).val() != $("#idEigyoshoSelectorM").val() && $("#hidEigyousyo_"+i).val() != 0){                        
                        xFlg1 = true;
                    }
                    if($("#hidMikakutei_"+i).val() == 1){
                        xFlg2 = true;
                    }    			
    			}
    			
    			if(xFlg1){
    			    if(!confirm("他営業所が設定済みの店舗に対して変更を行います。\nよろしいですか？")){
                        return false;
                    }
                }
                if(xFlg2){
                    if(!confirm("出荷未確定の伝票が存在します。よろしいですか？")){
                        return false;
                    }
                }
            }
            break;
        case 3 : //クリア
            break;
        case 4 : //ページ切替
            break;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afCheckMeisaiUpdate
'*  機能概要    : マスタ更新前チェック
'*  引数        : 無し
'*  戻り値      : true/false　成功/失敗
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function afCheckMeisaiUpdate() {
    //【解除ﾃﾞｰﾀ件数】>0の場合、以下の警告ﾀﾞｲｱﾛｸﾞを出力する
    if($("#hidReleaseCnt").val() > 0 ){
        if(!confirm("営業所設定がなくなった店舗が存在します。\n現在発注しているデータを受けることが出来なくなります。\nまた今後発注することも出来なくなります。よろしいですか？")){
            return false;
        }
    }
    
    //【未設定ﾃﾞｰﾀ件数】>0の場合、以下の警告ﾀﾞｲｱﾛｸﾞを出力する
    if($("#hidNoneCnt").val() > 0 ){
        if(!confirm("企業側で取引が完了している店舗に対して\n未設定の店舗が存在します。よろしいですか？")){
            return false;
        }
    }
    
    <%'最終確認 %>
    if(!confirm("更新します。よろしいですか？")){
        return false;
    }
    
    return true;
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vMode 0:通常検索 1:解除ボタン 2:反映ボタン 3:クリアボタン 4:ページ切替
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch(vMode) {    
    var xEigyo
    var xEigyoNm
    var xKigyo
    var xKigyoNm
    var xTenpo
    var xTenpoNm
    var xSetNone
    var xSetZumi
    var xSetEigyo
    var xTanni   
    
    //入力チェック（警告）
    if (afCheckMeisai(vMode,$("#hidSelectAll").val()) == false){
        return ;
    }  
    
    //通常検索時：画面の表示条件で検索＆hidden項目にセット
    if(vMode == 0){
        xEigyo    = $("#idEigyoshoSelector").val();
        xEigyoNm  = afAjaxSearch_EscapeSJIS($("#idEigyoshoSelector option:selected").text());
        xKigyo    = $("#idKigyoSelector").val();
        xKigyoNm  = afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text());
        xTenpo    = $("#idTenpoSelector").val().join();
        xTenpoNm  = afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val());
        xSetNone  = $("#chkSettei_<%=P_CON_SETTEI_NASI %>").attr("checked");
        xSetZumi  = $("#chkSettei_<%=P_CON_SETTEI_ZUMI %>").attr("checked");
        xSetEigyo = $("#chkSettei_<%=P_CON_SETTEI_EIGYOU %>").attr("checked");
        xTanni    = $("#chkHyozi").attr("checked");
        
        $("#hidEigyo_J").val(xEigyo);
        $("#hidEigyoNm_J").val(xEigyoNm);
        $("#hidKigyo_J").val(xKigyo);
        $("#hidKigyoNm_J").val(xKigyoNm);
        $("#hidTenpo_J").val(xTenpo);
        $("#hidTenpoNm_J").val(xTenpoNm);
        $("#hidSettei_None_J").val(xSetNone);
        $("#hidSettei_Zumi_J").val(xSetZumi);
        $("#hidSettei_Eigyo_J").val(xSetEigyo);
        $("#hidTanni_J").val(xTanni);
        
    }else{
    //ワーク更新時:hiddenの条件で検索
        xEigyo    = $("#hidEigyo_J").val();
        xEigyoNm  = $("#hidEigyoNm_J").val();
        xKigyo    = $("#hidKigyo_J").val();
        xKigyoNm  = $("#hidKigyoNm_J").val();
        xTenpo    = $("#hidTenpo_J").val();
        xTenpoNm  = $("#hidTenpoNm_J").val();
        xSetNone  = $("#hidSettei_None_J").val();
        xSetZumi  = $("#hidSettei_Zumi_J").val();
        xSetEigyo = $("#hidSettei_Eigyo_J").val();
        xTanni    = $("#hidTanni_J").val();        
    }        
 
 	<%' 明細Divをクリア・非表示 %>
	//$("#divMeisai").html("");
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 %>	
	afAjaxWaitShow()
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
    

	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"                //ログ名
		, intMaxCount       : $("#hidMaxCount").val()               //表示件数
		, intPageHoukou     : $("#hidPageHoukou").val()             //ページ方向
		, strTime           : $("#hidTime").val()                   //実行日時
		, lngRcdNum         : $("#hidRcdNum").val()                 //レコード数 
		, lngEigyousho      : xEigyo                                //設定営業所CD
		, strEigyoushoNm    : xEigyoNm                              //営業所名
		, lngKigyo          : xKigyo                                //企業CD
		, strKigyoNm        : xKigyoNm                              //企業名
		, intTenpo          : xTenpo                                //店舗CD
		, strTenpoNm        : xTenpoNm                              //店舗名称
		, blnSettei_Nasi    : xSetNone                              //未設定
        , blnSettei_Zumi    : xSetZumi                              //設定済
        , blnSettei_Eigyou  : xSetEigyo                             //設定済（他営業所）
        , blnHyozi          : xTanni                                //表示単位
        , intMode           : vMode                                 //実行モード
        , strSelectTenpo    : $("#hidSelectTenpo").val()            //選択店舗CD
        , intSelectEigyousyoCd  : $("#idEigyoshoSelectorM").val()   //選択営業所CD
        , strSelectEigyousyoNm  : afAjaxSearch_EscapeSJIS($("#idEigyoshoSelectorM").children(':selected').text()) //選択営業所名
        , blnWkFlg          : $("#hidWkFlg").val()                  //ワーク更新フラグ
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch")	
	
	$("#divMeisai").load
		(  "../tmf460/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	
	<%'コマンドボタンの表示制御 %>
	$("img[name=imgCmdUpdate]").hide();		
	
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
		    <%'コマンドボタンの表示制御 %>
		    $("img[name=imgCmdUpdate]").show();			    		    
		    
			<%' 明細Divを表示 %>
			$("#divMeisai").show();
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}    
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiUpdate
'*  機能概要    : 更新実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asMeisaiUpdate(vMode) {    
    //入力チェック（警告）
    if (afCheckMeisaiUpdate() == false){
        return ;
    }  
    
	<%' 明細Divをクリア・非表示 %>
	//$("#divMeisai").html("");
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 %>	
	afAjaxWaitShow()
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
    

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"    //ログ名
		, strTime       : $("#hidTime").val()       //実行日時
	}
	asDebugShowMap(xDataMap, "asMeisaiUpdate")
	$("#divMeisai").load
		(  "../tmf460/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	
	<%'コマンドボタンの表示制御 %>
	$("img[name=imgCmdUpdate]").hide();
		    
	<%' 処理結果確認 %>
	if (status === "success") {
		switch (text) {
		case "err":
			afShowMessage("<%= MSG_ERR001%>");
			break;	
		default:			
			afShowMessage("<%= MSG_INF003%>");
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
