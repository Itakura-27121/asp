<!-- koumoku_DL_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_KoumokuDL()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_KoumokuDL() 
'*  機能概要    : ﾀﾞｳﾝﾛｰﾄﾞ項目設定のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
    Dim xIdx
    Dim xKoumokuId
%>

<script type="text/javascript">
<!--
    //更新状況
    var apCheked2
    //画面遷移ﾌﾗｸﾞ(0:なし 1:検索画面へ 2:再表示 3:新規登録ﾎﾟｯﾌﾟｱｯﾌﾟ 4:ﾀﾞｳﾝﾛｰﾄﾞ表示設定画面へ)
    var apCheked3 = 0;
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
		    case "imgCmdInsertGamen":	// 『検索画面』（コマンド）
			    apCheked3 = 1;
		        asKakunin()
				break;

            case "imgCmdKoumoku":	    // 『表示項目設定』（コマンド）
			    apCheked3 = 2;
		        asKakunin()
				break;
			
			case "imgCmdKoumoku_DL":	// 『表示項目設定(ダウンロード）』（コマンド）
			    apCheked3 = 4;
		        asKakunin()
				break;
									
		    case "imgCmdInsert":        // 『新規作成』（コマンド）
		        apCheked3 = 3;
		        asKakunin()
		        break;

		    case "imgCmdUpdate":        // 『更新』コマンドボタン
                //入力チェック
                if(!afCheckInput()){ break; }
                
                //更新確認
                if(confirm("更新します。よろしいですか？")){
                    //更新Ajax処理
                    asUpdate();
                }
                break;		    
                
            case "imgBtnSubAdd":	    // 追加ボタン
                // 編集可チェック
                if(afAlert() == false){break;};
                
                //表示順更新(hidden項目)
                asKousin();
                asAdd($(this).attr("value"));
				break;
				
			 case "imgBtnAddAll":	    // 全て追加ボタン
			    // 編集可チェック
                if(afAlert() == false){break;};
                
			    //表示順更新(hidden項目)
                asKousin();
                asAddAll();
				break;	
		    
		    case "imgBtnSubRemove":	    // 解除ボタン
		        // 編集可チェック
                if(afAlert() == false){break;};
                
                asRemove($(this).attr("value"),0);
				break;
			
			case "imgBtnRemoveAll":	    // 全て解除ボタン
			    // 編集可チェック
                if(afAlert() == false){break;};
                
                asRemoveAll();
				break;
		    
		    case "imgBtnHyojunKoumoku": // 標準表示項目に戻す
		        if(confirm("設定が全て解除されますがよろしいですか？")){
    		        asDefault();
    		    };
		        break;
		        
		    case "imgBtnDokujiKoumoku": // 表示項目設定を行う
		        asDokuji();
		        break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
  
	// コマンドボタンの表示制御
	$("img[name=imgCmdInsertGamen]").css("display", "block");
	$("img[name=imgCmdKoumoku]").css("display", "block");
	$("img[name=imgCmdKoumoku_DL]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdUpdate]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	Javascript関数名: asKakunin
'*	機能概要		: 更新確認処理
'*	引数			: なし
'*	備考			: 『はい』選択時、更新処理を行う
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asKakunin() {
    var xUpdateFlg = false;
    var xStr;
    var xOrderList = new Array();
    var xKoumokuId
    var xKoteiFlg
    
    // 更新完了画面の場合は抜ける
    if(apCheked2 == "ok"){ 
        switch(apCheked3){
        // 検索画面へ
        case 1:
            frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_MEISAI%>;
			frmReload.submit();
			break;
		// 再表示
	    case 2:
		    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU%>;
			frmReload.submit();
			break;
	    // 新規登録ﾎﾟｯﾌﾟｱｯﾌﾟ
        case 3: 
	        asSinkiSubmit();
			break;        
        // ﾀﾞｳﾝﾛｰﾄﾞ表示設定画面へ
	    case 4:
		    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
			frmReload.submit();
			break;
        }
        return;
    }
     
    //初期表示時に設定があったか 
    switch ("<%=apDefaultFlg%>"){    
    //◆設定無し
    case "True":
        // 現在がﾃﾞﾌｫﾙﾄ設定か（「設定を行う」ﾎﾞﾀﾝが表示されているか）
        if($("img[name=imgBtnDokujiKoumoku]").css("display") == "inline"){
            xUpdateFlg = false;
        }else{
            xUpdateFlg = true;
        }
        break;   
              
    //◆設定有り 
    case "False":
        // 現在がﾃﾞﾌｫﾙﾄ設定か（「設定を行う」ﾎﾞﾀﾝがあるか）
        if($("img[name=imgBtnDokujiKoumoku]").css("display") != "inline"){
            xUpdateFlg = true;
            break;
        }

        //表示順をテーブルに格納（ソート）
	    afGamenSyutoku(xOrderList);
    	
        //■表示データをカンマ区切り
        for(var i=0; i<xOrderList.length; i++){
            //項目IDをソートされたリストから取り出す
            if(xOrderList[i].slice(-2,-1) == ","){
                xKoumokuId = xOrderList[i].slice(-1);
            }else if(xOrderList[i].slice(-3,-2) == ","){
                xKoumokuId = xOrderList[i].slice(-2);
            }else{
                xKoumokuId = xOrderList[i].slice(-3); 
            }
                        
            if(i == 0){xStr = $("input:radio[name='RadHeader']:checked").val() + "," + xKoumokuId + "," + (i+1) + "," + $("#idSel_" + xKoumokuId).val()}
            else{
                xStr = xStr + "," + xKoumokuId + "," + (i+1) + "," + $("#idSel_" + xKoumokuId).val()
            }
        }
        if($("#hidData").val() == xStr){
            xUpdateFlg = false;
        }else{
            xUpdateFlg = true;
        }  
        break;
    }
        
    if(xUpdateFlg == true){
        if(!confirm("設定が更新されていません、よろしいですか？")){
            return;
        }else{
            switch(apCheked3){
            // 検索画面へ
            case 1:
                frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_MEISAI%>;
			    frmReload.submit();
			    break;
		    // 再表示
	        case 2:
		        frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU%>;
			    frmReload.submit();
			    break;
	        // 新規登録ﾎﾟｯﾌﾟｱｯﾌﾟ
            case 3: 
	            asSinkiSubmit();
			    break;
			// ﾀﾞｳﾝﾛｰﾄﾞ表示設定画面へ
	        case 4:
		        frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
			    frmReload.submit();
			    break;
            }
        }
    }else{
    switch(apCheked3){
            // 検索画面へ
            case 1:
                frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_MEISAI%>;
			    frmReload.submit();
			    break;
		    // 再表示
	        case 2:
		        frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU%>;
			    frmReload.submit();
			    break;
	        // 新規登録ﾎﾟｯﾌﾟｱｯﾌﾟ
            case 3: 
	            asSinkiSubmit();
			    break;
			// ﾀﾞｳﾝﾛｰﾄﾞ表示設定画面へ
	        case 4:
		        frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
			    frmReload.submit();
			    break;
            }
    }
}

<%
'************************************************************************
'*	Javascript関数名: afAlert
'*	機能概要		: デフォルト設定時の警告文表示
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function afAlert() {

	if($("#hidDisabled").val() == "True"){
        alert("「表示項目設定を行う」ボタンを押した後、編集を行ってください。");
        return false;
    }
    return true;
}


<%
'************************************************************************
'*	Javascript関数名: asSinkiSubmit
'*	機能概要		: 『新規登録』押下
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asSinkiSubmit() {
	var apWindowTMF430;
	
    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
        apWindowTMF430.close();
    }
    apWindowTMF430
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTMF430"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF430_Sinki.hidStartMode.value = 2;
    frmOpenTMF430_Sinki.submit();
}

<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 表示順の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function afCheckInput(){
    if($("#hidDisabled").val() == 'True'){return true;}
	//■項目順
	<% For xIdx = 0 To apLeft_Default_Cnt-1 
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       if($("#idTextSubAdd_<%= xKoumokuId %>").css("display") != "none"){
            // ブランクチェック
            if(!cfValidateIsBlank_ById("idOrderTxt_<%= xKoumokuId %>","項目順")){
                return false;
            }
	        // SQL文字削除
	        cfValidateSQL_ById("idOrderTxt_<%= xKoumokuId %>");
	        // 全角⇒半角
            cfConvertToHankaku_ById("idOrderTxt_<%= xKoumokuId %>");
            
            // 数値チェック
            if (!cfValidateIsCode_ById("idOrderTxt_<%= xKoumokuId %>", 1)) {
		        return false;
	        }
	    }
	<% Next %>
    return true;
}

<%
'************************************************************************
'*	JS関数名    : asKousin
'*	機能概要    : 表示順更新
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asKousin() {
    var xNum =0;
    
    //■Hiddenの表示順を更新(全追加前の最大表示順+1に設定)
	<% For xIdx = 0 To apLeft_Default_Cnt-1 
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       if($("#idTextSubAdd_<%= xKoumokuId %>").css("display") != "none"){
            if(parseInt(xNum) < $("#idOrderTxt_" + <%= xKoumokuId %>).val()){
                xNum = $("#idOrderTxt_" + <%= xKoumokuId %>).val();
            }
        }
    <% Next %>
    $("#hidKoumokuNum").val(xNum);
}

<%
'************************************************************************
'*	JS関数名    : asAdd
'*	機能概要    : 項目追加処理
'*	引数        : vIdx : 選択元項目ID
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asAdd(vIdx) {
    var xHtml;
    var xOrder;
    var xSel;
    var xHissu;
    
    //■値取得
    //--表示順
    xOrder = Math.floor(parseInt($("#hidKoumokuNum").val())/10)*10 + 10;
    //--出力フォーマット
    xSel = $("#idKoumokuFormat_" + vIdx).val();
    //--必須項目
    xHissu = parseInt($("#idKoumokuHissu_" + vIdx).val());
        
	//■選択行のボタン・ラベル変更
	$("#idBtnSubAdd_" + vIdx).css("display","none");
	$("#idTextSubAdd_" + vIdx).css("display","block");

	//■追加する行の生成
	xHtml = ''
	xHtml +=' <tr id="idCol_' + vIdx + '">'
	//【項目順】
	xHtml +='   <td class="cell_field cell_center">'
	xHtml +='       <input type="text" id="idOrderTxt_' + vIdx + '" class="txtNum4" style="text-align:right;" maxlength="4" value="' + xOrder + '">'
	xHtml +='   </td>'
	//【項目名】
	xHtml +='   <td class="cell_field cell_left">'
	xHtml +=	    $("#idKoumokuName_" + vIdx).val();
	xHtml +='   </td>'
	//【出力ﾌｫｰﾏｯﾄ】
	xHtml +='   <td class="cell_field cell_center">'
	xHtml +='       <select id="idSel_' + vIdx + '" name="OutSel">'
	xHtml +='       <option value="0"></option>'
	xHtml +='       <option value="1">" "で括る</option>'
	xHtml +='       <option value="2">"[ ]"で括る</option>'
	xHtml +='       </select>'
    xHtml +='   </td>'
	//【選択】
	xHtml +='   <td class="cell_field cell_center">'
	if(xHissu == 0){
    	xHtml +='       <img class="img_center img_button" name="imgBtnSubRemove" alt="解除" src="<%= G_CON_IMG_BTN_SUB_REMOVE %>" value="' + vIdx + '"style="vertical-align: middle;">'
    }else{
        xHtml +='必須'
    }
	xHtml +='   </td>'
	xHtml +=' </tr>'

	//■行追加
	$("#idSetTbody").append(xHtml);
    
    //■出力ﾌｫｰﾏｯﾄの値設定
    $("#idSel_" + vIdx).val(xSel);

	//■Hiddenの表示順を更新
	$("#hidKoumokuNum").val(xOrder);
}


<%
'************************************************************************
'*	JS関数名    : asAddAll
'*	機能概要    : 全項目追加処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asAddAll() { 
    
    //全項目を見て追加されてないものを追加
    <% For xIdx = 0 To apLeft_Default_Cnt-1 
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
        if($("#idTextSubAdd_<%= xKoumokuId %>").css("display") == "none"){
            asAdd(<%= xKoumokuId %>);
        }
    <% Next %>
}


<%
'************************************************************************
'*	JS関数名    : asRemove
'*	機能概要    : 項目解除処理
'*	引数        : vIdx : 選択元項目ID
'*	引数        : vFlg : 0:単一解除 1:全て解除
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asRemove(vIdx,vFlg) {
    
    //押下された解除ボタン行削除
    $("#idCol_" + vIdx).remove();
    
    //追加ボタン表示
    $("#idBtnSubAdd_" + vIdx).css("display","block");
	$("#idTextSubAdd_" + vIdx).css("display","none");    
}

<%
'************************************************************************
'*	JS関数名    : asRemoveAll
'*	機能概要    : 全項目解除処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asRemoveAll() {
var xNum =0;

    ///全項目を見て追加されているものを解除
    <% For xIdx = 0 To apLeft_Default_Cnt-1 
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx)
        If cint(apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_HISSU ,xIdx)) <> 1 Then %>
            asRemove(<%= xKoumokuId %>,1);
        <% End If %>
    <% Next %> 
}

<%
'************************************************************************
'*	Javascript関数名: asDefault
'*	機能概要		: 標準に戻すボタン押下
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'*                  : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
%>
function asDefault() {
	//◆表示テーブルの切替
    $("#idRigtDefault").css("display","block");
    $("#idRigtSetting").css("display","none");
    
    // ﾍｯﾀﾞ出力区分
    $("[name='HeaderLbl']").css("display","block");
    $("[name='HeaderDiv']").css("display","none");
    
    // ﾃﾞﾌｫﾙﾄﾌﾗｸﾞを立てる
	$("#hidDisabled").val("True");
    
    // ボタン表示切替
    $("[name='imgBtnDokujiKoumoku']").css("display","block");
	$("[name='imgBtnHyojunKoumoku']").css("display","none"); 
    document.getElementById("label_Message").style.display="block";
    
    // 全項目解除（必須含む）
    <% For xIdx = 0 To apLeft_Default_Cnt-1 
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       asRemove(<%= xKoumokuId %>,1);
    <% Next %>
    
    // ﾃﾞﾌｫﾙﾄ項目追加
    <% For xIdx = 0 To apRight_Default_Cnt-1 
       xKoumokuId = apRight_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       asAdd(<%= xKoumokuId %>);
    <% Next %>
}

<%
'************************************************************************
'*	Javascript関数名: asDokuji
'*	機能概要		: 表示項目設定を行うボタン押下
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asDokuji() {
    // 表示順リセット
    $("#hidKoumokuNum").val(0);
    
    // 全項目解除（必須含む）
    <% For xIdx = 0 To apLeft_Default_Cnt-1
       xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       asRemove(<%= xKoumokuId %>,1);
    <% Next %>
    
    // ﾃﾞﾌｫﾙﾄ項目追加
    <% For xIdx = 0 To apRight_Default_Cnt-1
       xKoumokuId = apRight_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %>
       asAdd(<%= xKoumokuId %>);
    <% Next %>
    
    //◆表示テーブルの切替
    $("#idRigtDefault").css("display","none");
    $("#idRigtSetting").css("display","block");
    
    // ﾍｯﾀﾞ出力区分
    $("[name='HeaderLbl']").css("display","none");
    $("[name='HeaderDiv']").css("display","block");
    $("#idRadHeader_True").attr("checked", "checked");
    
        
    // 全解除ﾎﾞﾀﾝ表示
    $("[name='imgBtnRemoveAll']").css("display","block");
        
    // ﾃﾞﾌｫﾙﾄﾌﾗｸﾞをfalseにする
	$("#hidDisabled").val("False");

    // ボタン表示切替
    $("[name='imgBtnDokujiKoumoku']").css("display","none");
	$("[name='imgBtnHyojunKoumoku']").css("display","block"); 
    document.getElementById("label_Message").style.display="none";	
}

<%
'************************************************************************
'*	JS関数名    : asUpdate
'*	機能概要    : 更新処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
function asUpdate() {
    //■変数宣言
    var xstrId          //項目ID
    var xstrOrder       //項目順
    var xstrFormat      //出力フォーマット
    var xKoumokuId      //項目ID
    xKoteiFlg = true;
    
    // 明細Divをクリア
    $("#divMeisai").hide();
    // ajaxWait画像を表示
    afAjaxWaitShow()
	        
    if ($("#hidDisabled").val() == "False"){
        xstrId      = "0";
        xstrOrder   = $("input:radio[name='RadHeader']:checked").val();
        xstrFormat  = "0"; 

	    //表示順をテーブルに格納（ソート）
	    var xOrderList = new Array();
	    afGamenSyutoku(xOrderList);
    	
        //■表示データをカンマ区切り
        for(var i=0; i<xOrderList.length; i++){
            //項目IDをソートされたリストから取り出す
            if(xOrderList[i].slice(-2,-1) == ","){
                xKoumokuId = xOrderList[i].slice(-1);
            }else if(xOrderList[i].slice(-3,-2) == ","){
                xKoumokuId = xOrderList[i].slice(-2);
            }else{
                xKoumokuId = xOrderList[i].slice(-3); 
            }
            
            xstrId = xstrId + "," + xKoumokuId;
            xstrOrder = xstrOrder + "," + (i+1);
            xstrFormat = xstrFormat + "," + $("#idSel_" + xKoumokuId).val();           
        }
    }
               
	// Ajax実行
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, strDateTime   : "<% = apstrDateTime %>"
		, strId         : xstrId
		, strOrder      : xstrOrder
        , strFormat		: xstrFormat
        , strMode       : $("#hidDisabled").val()
        , intMode2      : 2
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asUpdate"
        ,url        : "../tmf480/koumoku_ajax_update.asp"
        ,data       : xDataMap
	    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asUpdate_success
        ,error      : asUpdate_error
        ,complete   : asUpdate_complete
	});
}
function asUpdate_success(responseText, textStatus, jqXHR) {
    switch (responseText) {
		case 'err':	// エラー
            afShowMessage("<%= MSG_ERR057%>");
            break;
        case 'timeout': // エラー（リトライ可能）
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
		    apCheked2 = "ok";
		    switch(apCheked3){
            // 検索画面へ
            case 1:
                frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_MEISAI%>;
				frmReload.submit();
				break;
			// 再表示
		    case 2:     
			    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU%>;
				frmReload.submit();
				break;
		    // 新規登録ﾎﾟｯﾌﾟｱｯﾌﾟ
            case 3: 
                afShowMessage("更新が終了しました。");
		        asSinkiSubmit();
				break;
			// ﾀﾞｳﾝﾛｰﾄﾞ表示設定画面へ
	        case 4:
		        frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
			    frmReload.submit();
			    break;
		    default:
    			afShowMessage("更新が終了しました。");
	    		break;
		    }
		}
}
function asUpdate_error(responseText, textStatus, jqXHR) {
		// ajaxエラー
	afShowMessage("<%= MSG_ERR057%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
	$("#divMeisai").html(responseText);
		$("#divMeisai").show();
		<%End If%>
	}
function asUpdate_complete(responseText, textStatus, jqXHR) {
	// 更新ボタン非表示
	$("img[name=imgCmdUpdate]").css("display", "none");
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


// ==========================================
// 機能概要: 画面に表示されている値の取得
// ==========================================
function afGamenSyutoku(xOrderList){
	var xOrder;
	
	//全項目ループ
    <% For xIdx = 0 To apLeft_Default_Cnt-1
        xKoumokuId = apLeft_Default_Tbl(P_CON_KOUMOKU_DEFAULT_ID ,xIdx) %> 
        //追加されているデータのみ参照(済表示があるかないかで判断）
        if($("#idTextSubAdd_<%= xKoumokuId %>").css("display") != "none"){
            //表示順を取得
            xOrder = $("#idOrderTxt_<%= xKoumokuId %>").val();

            //テーブルに表示順と項目IDを格納
            xOrderList.push(xOrder + ',' + <%= xKoumokuId %>);
        }	
    <% Next %>
        
	//配列をソート
	xOrderList.sort(
		function(a,b){
    		if( parseInt(a) < parseInt(b) ) return -1;
        	if( parseInt(a) > parseInt(b) ) return 1;
        	return 0;
    	}
	);
}
// -->
</script>
<%
End Sub
%>
