<!-- h_meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai_H()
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
	'仕入先セレクトを使用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)	
	'地区セレクトを使用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)	
	'店舗セレクトを使用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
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
				csSetCookie("C_sel_MaxCount", $("#selDisplayCount").val());                     //表示件数[sel]
				csSetCookie("C_rdoTenpoRange", $("input[name=rdoTenpoRange]:checked").val());   //店舗範囲指定[rdo]				
				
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
    
    //■店舗コードのラジオボタン変更時処理
	$("input[name=rdoTenpoRange]").click(asChangeRange);
		
	<%'表示初期化処理 %>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asHaneiClear
'*	機能概要    : 反映/クリアボタン押下時処理
'*	引数        : xMode:　2:反映 3:クリア
'*	引数        : xValue:選択行の店舗コード
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asHanei(xMode, xValue) {
    $('#hidChangeFlg').val('false'); 
    asSetTenpoCd(xValue);     
    asMeisaiSearch(xMode);
}


<%
'************************************************************************
'*	JS関数名    : asChangeRange
'*	機能概要    : 店舗コードの指定方法の変更時処理
'*	引数        : 無し
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************
%>
function asChangeRange() {
	var xRange = $("input[name=rdoTenpoRange]:checked").val();
	
	switch (xRange) {
	//【値指定】【前方一致】
	case "<%= P_CON_TENPORANGE_VALUE %>":
	case "<%= P_CON_TENPORANGE_FRONTMATCH %>":
		$("#idTenpoCode_To").attr("disabled", "disabled");
		$("#idTenpoCode_To").addClass("txtDisabled");
		$("#idTenpoCode_To").val('');
        $("#idTenpoCode_Multi").val('');
		$("#idTenpoCode_From").show();
		$("#idTenpoCode_Multi").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_TENPORANGE_FANGE %>": 
		$("#idTenpoCode_To").removeAttr("disabled");
		$("#idTenpoCode_To").removeClass("txtDisabled");
		$("#idTenpoCode_To").val('');
        $("#idTenpoCode_Multi").val('');
		$("#idTenpoCode_From").show();
		$("#idTenpoCode_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_TENPORANGE_MULTI %>": 
		$("#idTenpoCode_To").attr("disabled", "disabled");
		$("#idTenpoCode_To").addClass("txtDisabled");
		$("#idTenpoCode_From").val('');
		$("#idTenpoCode_To").val('');
		$("#idTenpoCode_From").hide();
		$("#idTenpoCode_Multi").show();
		break;
	}
}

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
	asChangeRange();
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
		$("#idSearchLayer").attr("alt","出力条件を非表示にします")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("alt","出力条件を表示します")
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
    
	<%'店舗分類コード（複数指定）%>
	if ($("input[name=rdoTenpoRange]:checked").val() == <%= P_CON_TENPORANGE_MULTI %>) {
	// 改行ごとに配列化して各要素に対してチェックを行う
		var xTenpoF =  $("#idTenpoCode_Multi").val()		
		xTenpoF = xTenpoF.replace(/\r\n/g, ",");
		xTenpoF = xTenpoF.replace(/\r/g, ",");
		xTenpoF = xTenpoF.replace(/\n/g, ",");
		xTenpoF = xTenpoF .replace(",,", ",");	

		var xTempArray = xTenpoF.split(",");
		
		for (var i in xTempArray) {	    
			if (xTempArray[i] != "") {
			    $("#hidTenpoCodeTmp").val( $.trim(xTempArray[i]) );
                // SQLチェック
                cfValidateSQL_ById('hidTenpoCodeTmp');
                //--全角⇒半角
                cfConvertToHankaku_ById('hidTenpoCodeTmp');        
			    // 数値チェックTo
			    if (!cfValidateIsNumeric_ById("hidTenpoCodeTmp")){ 
			        $("#idTenpoCode_Multi").focus();
			        return false; 
			    }
				// 桁数チェック
				if (!cfValidateLength_ById("hidTenpoCodeTmp", '4')) {
				    $("#idTenpoCode_Multi").focus();
					return false;
				}				
			} else {
				xTempArray.splice(i, 1);
			}
		}
        //件数チェック
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			return false;
		}		
	} else {
	<%'店舗分類コード（複数指定以外）%>	    
	    // SQLチェック
        cfValidateSQL_ById('idTenpoCode_From');        
        //--全角⇒半角
        cfConvertToHankaku_ById('idTenpoCode_From');        
	    // 数値チェックFrom
        if (!cfValidateIsNumeric_ById("idTenpoCode_From")){ 
            return false; 
        }
	    // 桁数チェックFrom
		if (!cfValidateLength_ById("idTenpoCode_From", '4')) {
			return false;
		}
        //〓If 範囲指定の場合 〓
		if ($("input[name=rdoTenpoRange]:checked").val() == <%= P_CON_TENPORANGE_FANGE %>) {
		    // SQLチェック
            cfValidateSQL_ById('idTenpoCode_To');            
            //--全角⇒半角
            cfConvertToHankaku_ById('idTenpoCode_To');        
			// 数値チェックTo
			if (!cfValidateIsNumeric_ById("idTenpoCode_To")){ 
			    return false; 
			}			
			// 桁数チェックTo
		    if (!cfValidateLength_ById("idTenpoCode_To", '4')) {
			    $("#idTenpoCode_To").focus();
			    return false;
		    }		    
		    //大小比較
			if (!(cfValidateNumCompare_ById('idTenpoCode_From', 'idTenpoCode_To'))) {
				return false;
			}	
		}
	}
	
	<%'店舗名称：SQLチェック、桁数チェック%>
	cfValidateSQL_ById('idTenpoName');
	
	if (cfValidateZenkakuLength_ById('idTenpoName', '30')==false){
		return false;
	}
	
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
var xLoopFlg = true;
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
                        if(!confirm("他営業所が設定済みの店舗に対して変更を行います。\nよろしいですか？")){
                            return false;
                        }
                        xLoopFlg = false;
                    }
                    if($("#hidMikakutei_"+i).val() == 1){
                        if(!confirm("出荷未確定の伝票が存在します。よろしいですか？")){
                            return false;
                        }
                        xLoopFlg = false;
                    } 
    			    if (xLoopFlg == false){
                        break;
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
    var xChiku
    var xChikuNm
    var xShiire
    var xShiireNm
    var xTenpoFrom
    var xTenpoTo    
    var xTenpoRange
    var xTenpo
    var xTenpoNm
    var xSettei 
    
    //入力チェック（警告）
    if (afCheckMeisai(vMode,$("#hidSelectAll").val()) == false){
        return ;
    }  

    //通常検索時：画面の表示条件で検索＆hidden項目にセット
    if(vMode == 0){
        xShiire     = $("#idShiiresakiSelector").val();
        xShiireNm   = afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected").text());
        xChiku      = $("#idChikuSelector").val();
        xChikuNm    = afAjaxSearch_EscapeSJIS($("#idChikuSelector option:selected").text());
        if($("input[name=rdoTenpoRange]:checked").val() == <%= P_CON_TENPORANGE_MULTI %>){
            xTenpoFrom = $("#idTenpoCode_Multi").val();
		    xTenpoFrom = xTenpoFrom.replace(/\r\n/g, ",");
		    xTenpoFrom = xTenpoFrom.replace(/\r/g, ",");
		    xTenpoFrom = xTenpoFrom.replace(/\n/g, ",");
		    xTenpoFrom = xTenpoFrom.replace(",,", ",");
            xTempArray = xTenpoFrom.split(",");
		    for (var i in xTempArray) {
		        if (xTempArray[i] != "") {
			    } else {
				    xTempArray.splice(i, 1);
			    }
		    }
		    xTenpoFrom = xTempArray.join(",");
	    }else{
		    // 複数選択以外
		    xTenpoFrom = $("#idTenpoCode_From" ).val()
	    }
	    
        xTenpoTo    = $("#idTenpoCode_To").val();
        xTenpoRange = $("input[name=rdoTenpoRange]:checked").val();
        xTenpoMeisyo= afAjaxSearch_EscapeSJIS($("#idTenpoName").val());
        xTenpoCd    = $("#idTenpoSelector").val().join();
        xTenpoNm    = afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val());
        xSettei     = $("input[name=rdoSettei]:checked").val();
      
        $("#hidChiku_J").val(xChiku);
        $("#hidChikuNm_J").val(xChikuNm);
        $("#hidShiire_J").val(xShiire);
        $("#hidShiireNm_J").val(xShiireNm);
        $("#hidTenpoFrom_J").val(xTenpoFrom);
        $("#hidTenpoTo_J").val(xTenpoTo);
        $("#hidTenpoRange_J").val(xTenpoRange);
        $("#hidTenpoMeisyo_J").val(xTenpoMeisyo);
        $("#hidTenpoCd_J").val(xTenpoCd);
        $("#hidTenpoNm_J").val(xTenpoNm);
        $("#hidSettei_J").val(xSettei);        
    }else{
    //ワーク更新時:hiddenの条件で検索
        xChiku      = $("#hidChiku_J").val();
        xChikuNm    = $("#hidChikuNm_J").val();
        xShiire     = $("#hidShiire_J").val();
        xShiireNm   = $("#hidShiireNm_J").val();
        xTenpoFrom  = $("#hidTenpoFrom_J").val();
        xTenpoTo    = $("#hidTenpoTo_J").val();
        xTenpoRange = $("#hidTenpoRange_J").val();
        xTenpoMeisyo= $("#hidTenpoMeisyo_J").val();
        xTenpoCd    = $("#hidTenpoCd_J").val();
        xTenpoNm    = $("#hidTenpoNm_J").val();
        xSettei     = $("#hidSettei_J").val();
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
		, strKitenDay       : $("#idSelect_Common_KitenDay").val()  //基点日
		, intMode           : vMode                                 //実行モード
		, intMaxCount       : $("#hidMaxCount").val()               //表示件数
		, intPageHoukou     : $("#hidPageHoukou").val()             //ページ方向
		, strTime           : $("#hidTime").val()                   //実行日時
		, lngRcdNum         : $("#hidRcdNum").val()                 //レコード数 
		, lngChiku          : xChiku                                //地区CD
		, strChikuNm        : xChikuNm                              //地区名
		, lngShiire         : xShiire                               //仕入先CD
		, strShiireNm       : xShiireNm                             //仕入先名
		, strTenpo_From     : xTenpoFrom                            //店舗CD（From）
		, strTenpo_To       : xTenpoTo                              //店舗CD（To）
		, intTenpo_Range    : xTenpoRange                           //店舗CD検索方法
		, strTenpoMeisyo    : xTenpoMeisyo                          //店舗名称
		, strTenpoCd        : xTenpoCd                              //店舗CD
		, strTenpoNm        : xTenpoNm                              //店舗名
		, intSettei         : xSettei                               //設定方法
		, strSelectTenpo    : $("#hidSelectTenpo").val()            //選択店舗CD
        , intSelectEigyousyoCd  : $("#idEigyoshoSelectorM").val()   //選択営業所CD
        , strSelectEigyousyoNm  : afAjaxSearch_EscapeSJIS($("#idEigyoshoSelectorM").children(':selected').text()) //選択営業所名
        , blnWkFlg          : $("#hidWkFlg").val()                  //ワーク更新フラグ
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	
	$("#divMeisai").load
		(  "../tmf460/h_meisai_ajax_search.asp"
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
		case "eigyosho_none":
			afShowMessage("仕入先の営業所がありません。");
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
	      lngShiire     : $("#hidShiire_J").val()   //選択仕入先コード
	    , strLogName    : "<% = apstrLogName %>"    //ログ名
		, strTime       : $("#hidTime").val()       //実行日時
	}
	asDebugShowMap(xDataMap, "asMeisaiUpdate")
	$("#divMeisai").load
		(  "../tmf460/h_meisai_ajax_update.asp"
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
