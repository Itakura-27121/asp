<!-- layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub asCreateJavascriptHtml_SearchLayer()
'************************************************************************
'*  関数名		: Sub asCreateJavascriptHtml_SearchLayer() 
'*  機能概要	: レイヤーのJavascriptを出力する(食材・メニュー検索)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*            　: Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'*              : Rev 22.5.9   V2A9-369 振替伝票0更新対応(help-7763) by 吉村
'************************************************************************
%>

<script type="text/javascript">
<!--
	var xMenuAddArray = new Array();
	
$(function(){

	// 検索条件-ﾒﾆｭｰ検索実行処理
	$("img[name=MenuSearch]").click(
	    function(){
	        <%' 店舗ログイン時のチェック%>
	        if ("<%=apstrComType %>" == "4"){
                if ($("#idFurikaeMotoTenpoSelector").val() != "<%= apintTenpoIndex %>"){
                    if ($("#idFurikaeSakiTenpoSelector").val() != "<%= apintTenpoIndex %>"){
                        alert("振替元または振替先にログインした店舗コードを選択して下さい");
                        return false;
                    }
                }  
	        }
	        afAjaxWaitShow();
	        afAjax_ReloadMenuSearchMeisai();
	    });
	    
    // 検索条件-ﾒﾆｭｰｺｰﾄﾞのラジオボタン変更時処理
	$("input[name=rdoMenuSearch]").click(
	    function(){
	        //レイヤー表示直後にﾒﾆｭｰｺｰﾄﾞ選択要素の初期化
        	var xParam = "MenuSearch";
	        asChangeCodeShiteiMethod(xParam)
	        });

	// 食材検索条件-入力クリア処理
	$("img[name=MenuSearchClear]").click(
	    function(){
	        asMenuKensakuJoukenReset();
	        });
	
	// 振替数量-数値変更時（入力方法：メニュー）
    $(".MeisaiMenuShokuzaiInput").live('change',function(event){
    
        afMenuFurikaeSuryoChange($(this));

    });
    
    //食材別表示更新時処理
    $("#imgMenuSyokuzaiChange").live("click",function(){
        
        var xflag = 0;
        
        if(Number($('#idExistFubi').val()) == 1){
            alert('入力内容に不備があります。'); return false;
        }
        
        <%' 単価の必須ﾁｪｯｸ %>
	    $("[id^='idInputShokuzaibetsu']").each(function() {
		    if( $(this).val().replace(/(^\s+)|(\s+$)/g, "") == "" ){
		        alert("振替単価を入力してください。");
                $(this).focus();
                xflag = 1;
                return false;
		    }

		    if( $(this).val() < 0 ){
		        alert("振替単価がマイナスの値になっています。");
		        $(this).focus();
		        xflag = 1;
		        return false;
		    }
	    });
	    
	    if(xflag == 1){
            return false;
        }else{
            afMenuShokuzaiWtUpdateMethod();
        }
        
    });
});
<%
'************************************************************************
'*  関数名		: afMenuShokuzaiSentakuMethod() 
'*  機能概要	: ﾒﾆｭｰ検索ﾚｲﾔｰでﾒﾆｭｰ選択ボタンを押下した際の処理
'*  引数		: vObj:idオブジェクト
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 22.5.9   V2A9-369 振替伝票0更新対応(help-7763) by 吉村
'************************************************************************
%>
function afMenuShokuzaiSentakuMethod(vObj){
	
	// 件数チェック
	if(xMenuAddArray.length + Number($("#idhidMenuShokuzaiCount").val()) >= 99){
		alert("最大数99件既に追加しています");
		return false;
	}
	
	// 必要データを取得
	var xIdx = vObj.closest('tr').children('td:eq(0)').attr('name');
	var xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xMenuCd       = $("#idMenuSearch_MenuCd_" + xIdx ).text();
	var xMenuNm       = $("#idMenuSearch_MenuNm_" + xIdx ).text();
	var xMenuBaika    = $("#idMenuSearch_MenuBaika_" + xIdx ).val();
	var xMotoTenpoCD  = $("#hideMenuTenpoCD").val();
	var xMotoBumonCD  = $("#hideMenuBumonCD").val();

	$('#idSyokuzaiSearchLayerMeisai').hide();
    
	// ajaxに渡す情報を生成
	var xDataMap =
			{  
				strFurikaebi         : xstrFurikaebi
				, strMenuCd          : $("#idMenuSearch_MenuCd_" + xIdx).text()
				, strStartUpDateTime : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
				, intMenuBaika       : xMenuBaika
				, lngMotoTenpoCD     : xMotoTenpoCD
				, lngMotoBumonCD     : xMotoBumonCD
				, strLogName         : "<% = apstrLogName %>"
			}
	
    // 選択したメニューを構成する食材をワークテーブルに追加する(ajax)
	csAspitAjax({
	    name       : "afMenuShokuzaiSentakuMethod"
        ,url        : "../tgf430/ajax_Insert_MenuShokuzaiWork.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
            if (text == "SQL_DATA_NONE") {
                alert("レシピ登録されている全食材が振替元店舗では使用できません");
            } else if (text == "NON_ACTION") {
                alert("既に追加されています");
            } else if (text == "ERROR") {
                $("#idMenuSearchLayerMeisai").html("");
                $("#idMenuSearchLayerMeisai").hide();
                $("#divMenuSearchBox").hide();
                afDisplayMessage_MenuSearchLayer("<%= MSG_ERR057%>");
            } else if (text == "TIMEOUT") {
                $("#idMenuSearchLayerMeisai").html("");
                $("#idMenuSearchLayerMeisai").hide();
                $("#divMenuSearchBox").hide();
                afDisplayMessage_MenuSearchLayer("<%= MSG_ERR001%>");
            } else {
                var xReturnArray = text.split(',');
                if (xReturnArray[0] == 'SUCCESS') {
                    //追加ボタン削除
                    vObj.attr("src","<%= G_CON_IMG_BTN_SUB_NOADDTION %>");
                    xMenuAddArray.push(xMenuCd);
                    $("[name='rdoNyuryokuHouhou']").attr("disabled", "disabled");
                    // 最新の明細行数を取得
                    var xlen = $("#idFurikaeDenpyouMeisai_MenuTbl tbody").children("tr.meisai").length;
                    xIdx = xlen;
                    var xGyouBangou = xlen + 1;
                    //追加行のHTMLを生成
                    var xHtml = "<tr class='meisai'>";
                    xHtml = xHtml + "<td class='cell_field'"                            + " id='MeisaiMenuCode_"          + xIdx + "' name='" + xIdx + "'>" + xMenuCd + "</td>";
                    xHtml = xHtml + "<td class='cell_field'"                            + " id='MeisaiMenuMei_"           + xIdx + "' name='" + xIdx + "'>" + xMenuNm + "</td>";
                    xHtml = xHtml + "<td class='cell_field cell_right MeisaiMenuInput'" + " id='MeisaiMenuFurikaeSuryou_" + xIdx + "' name='" + xIdx + "'><input class='MeisaiMenuShokuzaiInput' type='text' name='txtMeisaiMenuFurikaeSuryou_" + xIdx + "' id='idMeisaiMenuFurikaeSuryou_" + xIdx + "' value='' maxlength='11' size='12' style='ime-mode:disabled;width:100%;text-align:right'></td>";
                    xHtml = xHtml + "<td class='cell_field cell_right'"                 + " id='MeisaiMenuBaika_"         + xIdx + "' name='" + xIdx + "'>" + xMenuBaika +  "</td>";
                    xHtml = xHtml + "<td class='cell_field cell_right'"                 + " id='MeisaiMenuBaikaKingaku_"  + xIdx + "' name='" + xIdx + "'>0</td>";
                    xHtml = xHtml + "<td class='cell_field cell_right'"                 + " id='MeisaiMenuGenka_"         + xIdx + "' name='" + xIdx + "'>" + parseFloat(xReturnArray[1]).toFixed(2) + "</td>";
                    xHtml = xHtml + "<td class='cell_field cell_right'"                 + " id='MeisaiMenuGenkaKingaku_"  + xIdx + "' name='" + xIdx + "'>0</td>";
                    xHtml = xHtml + "<td class='cell_field cell_center'"                + " id='MeisaiMenuSyokuzaHyouji_" + xIdx + "' name='" + xIdx + "'><img src='<%= G_CON_IMG_DISP_SYOKUZAI %>' alt='食材表示' class='img_button img_center MeisaiMenuSyokuzaibetuHyouji' style='margin-top:5px;' name='imgMeisaiMenuSyokuzaibetuHyouji_" + xIdx + "' id='idMeisaiMenuSyokuzaibetuHyouji_" + xIdx + "'/></td>";
                    xHtml = xHtml + "<input type='hidden'"                              + " id='MeisaiMenuGyouBangou_"    + xIdx + "' name='" + xIdx + "' value='"+ xGyouBangou+"' />";
                    xHtml = xHtml + "</tr>";
                    // 振替伝票画面の明細TBLにレコードを追加する
                    $('#idFurikaeDenpyouMeisai_MenuTbl').append(xHtml)
                    $(".MeisaiMenuSyokuzaibetuHyouji").bind('click',function(){
                        afAjax_ReloadSyokuzaibetuHyoujiSearchLayer();
                        var xId = $(this).attr("id").replace("idMeisaiMenuSyokuzaibetuHyouji","idMeisaiMenuFurikaeSuryou");
                        var xFurikaeSuryo = $("#"+xId).val();
                        var xSyokuzaibetuHyoujiTitle = $(this).closest('tr').children('td:eq(1)').text();
                        $(".SyokuzaibetuHyoujiTitle").text(xSyokuzaibetuHyoujiTitle);
                        var xMenuCd = $(this).closest('tr').children('td:eq(0)').text();
                        // 食材別表示名細部表示ajax呼び出し
                        afReloadShokuzaibetsuHyoujiLayerMeisai(xMenuCd,xFurikaeSuryo);
                    });
                }
            }
        }
        ,error      : function(text) { // 通信タイムアウト時処理
            $("#idMenuSearchLayerMeisai").html("");
            $("#idMenuSearchLayerMeisai").hide();
            $("#divMenuSearchBox").hide();
            afDisplayMessage_MenuSearchLayer("<%= MSG_ERR057%>");
        }
        ,complete   : function(text) { // 共通後処理

        }
	});


}

<%
'************************************************************************
'*  関数名		: afDisplayMessage_MenuSearchLayer() 
'*  機能概要	: メニュー検索レイヤーにメッセージを表示する
'*  引数		: xMsg:メッセージ内容
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afDisplayMessage_MenuSearchLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idMenuSearchLayerMessage").show();
	$("#idMenuSearchLayerMessage").html(xHtml);
	
	$("#idMenuSearchLayerMeisai").hide();
	// Wait画像非表示
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  関数名		: afAjax_ReloadMenuSearchLayer() 
'*  機能概要	: メニュー検索レイヤー表示
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afAjax_ReloadMenuSearchLayer() {

    //$("#idMenuSearchLayerMeisai").show();
    $("#idMenuSearchLayerMeisai").html("");
    $("#idMenuSearchLayerMessage").html("");
    $("#idMenuSearchLayerMessage").hide();
    $("#divMenuSearchBox").show();

    // Wait画像表示
    afAjaxWaitShow();
    // ﾒﾆｭｰ検索レイヤー表示
	afDisplayLayer("idMenuSearchLayer");

    //レイヤー表示直後にﾒﾆｭｰｺｰﾄﾞ選択要素の初期化
	asMenuKensakuJoukenReset();

    // Wait画像非表示
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  関数名		: afAjax_ReloadMenuSearchMeisai() 
'*  機能概要	: Menu検索実行
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afAjax_ReloadMenuSearchMeisai() {

    $("#idMenuSearchLayerMeisai").html("");
    $("#idMenuSearchLayerMeisai").hide();
    $("#idMenuSearchLayerMeisaiMessage").hide();

    // 振替日
	var xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xstrFurikaeYM = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val();
    
    
    //-- ﾒﾆｭｰｺｰﾄﾞ
	var xMenuCd_From
	if($("input[name=rdoMenuSearch]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		
		xMenuCd_From = $("#txtMenuSearchCode").val();
		xMenuCd_From = xMenuCd_From.replace(/\r\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\r/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(",,", ",");
		xMenuCd_From = xMenuCd_From.replace(/\,/g,"'\,'");
		if (xMenuCd_From != ""){
		    xMenuCd_From = "'" + xMenuCd_From + "'"
		}

	}else{
		// 複数選択以外
		xMenuCd_From = $("#txtMenuSearchCode_From").val();
	}
	
	//hidden
	$("#idSearchMenuCD_From").val(xMenuCd_From);
	$("#idSearchMenuCD_To").val($("#txtMenuSearchCode_To").val());
	$("#idSearchMenuCDKubun").val($("input[name=rdoMenuSearch]:checked").val());
	$("#idSearchMenuName").val($("#txtMenuNm").val());
	$("#idSearchMenuKensu").val($("#idSelMenuKensu").val());
	csSetCookie("TGF430MenuKensu", $("#idSelMenuKensu").val());

    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {  
                      strFurikaeMotoTenpoCd  : $("#idFurikaeMotoTenpoSelector").val()
                    , strFurikaeMotoBumonCd  : $("#idFurikaeMotoBumonSelector").val()
                    , strFurikaebi           : xstrFurikaebi
                    , strFurikaeYM           : xstrFurikaeYM
                    
                    , MenuCd_kbn         : $("input[name=rdoMenuSearch]:checked").val()
                    , strMenuCode_From   : xMenuCd_From
                    , strMenuCode_To     : $("#txtMenuSearchCode_To").val()
                    , strMenuNm          : afAjaxSearch_EscapeSJIS($("#txtMenuNm").val())
                    , strStartUpDateTime     : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
                    
                    , intPageHoukou       	: 0
		            , intMaxCount     		: $("#idSelMenuKensu").val()
		            , lngRcdNumber        	: 0
		            , strMethod           	: "asPageMove"
		            , strLogName      		: "<% = apstrLogName %>"
                    }

    csAspitLoad({
        selector   : "#idMenuSearchLayerMeisai"
        ,name       : "afAjax_ReloadMenuSearchMeisai"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_reload_layer_MenuSearch.asp"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afDisplayMessage_MenuSearchLayer("<%= MSG_ERR057%>");
                    break;
                case 'timeout': //処理タイムアウト
                    afDisplayMessage_MenuSearchLayer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// データ無し
                    afDisplayMessage_MenuSearchLayer("<%= MSG_INF007%>");
                    break;
                default:
                    $("#idMenuSearchLayerMessage").hide();
                    $("#idMenuSearchLayerMeisai").show();
                    break;
            }
        }
        ,error      : function(text) { // 通信タイムアウト時処理
            afDisplayMessage_MenuSearchLayer("<%= MSG_ERR057%>");
        }
        ,complete   : function(text) { // 共通後処理
            // ﾒﾆｭｰ選択時処理
            $(".MenuSentaku").click(
                function(){

                    // 振替伝票画面-明細テーブルにレコードを追加
                    afMenuShokuzaiSentakuMethod($(this))
                });
        
            // Wait画像非表示
            afAjaxWaitHide();
        }
    });

}

<%
'************************************************************************
'*  関数名		: afDisplayMessage_SyokuzaibetuHyoujiLayer() 
'*  機能概要	: 食材別表示レイヤーにメッセージを表示する
'*  引数		: xMsg：メッセージ内容
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afDisplayMessage_SyokuzaibetuHyoujiLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idSyokuzaibetuHyoujiLayerMessage").show();
	$("#idSyokuzaibetuHyoujiLayerMessage").html(xHtml);
	
	$("#idSyokuzaibetuHyoujiLayerMeisai").hide();
	// Wait画像非表示
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  関数名		: afAjax_ReloadSyokuzaibetuHyoujiSearchLayer() 
'*  機能概要	: 食材別表示レイヤー表示
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function afAjax_ReloadSyokuzaibetuHyoujiSearchLayer() {

    $("#idSyokuzaibetuHyoujiLayerMeisai").show();
    $("#idSyokuzaibetuHyoujiLayerMessage").hide();
    // Wait画像表示
    afAjaxWaitShow();

    // メニュー検索レイヤー表示
	afDisplayLayer("idSyokuzaibetuHyouji");

    // Wait画像非表示
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asMenuSearchPageMove
'*  機能概要    : ﾒﾆｭｰ検索レイヤーの検索結果ページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asMenuSearchPageMove(vObj) {


    var xintPageHoukou;
	var xlngRcdNumber = $("#hidRcdNumberMenu").val();

	switch (vObj.id) {
	case "imgPagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCountMenu").val() - 0) * (-1);
		break;
	case "imgPagePrev":
		xintPageHoukou = 2;
		break;
	case "selPage":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCountMenu").val() - 0) * (vObj.value - 2);
		break;
	case "imgPageNext":
		xintPageHoukou = 1;
		break;
	case "imgPageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCountMenu").val() - 0) * ($("#hidPageMaxMenu").val() - 2);
		break;
	}
	
	// 振替日
	var xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xstrFurikaeYM = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val();
    
    //-- ﾒﾆｭｰｺｰﾄﾞ
	var xMenuCd_From
	if($("input[name=rdoMenuSearch]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		
		xMenuCd_From = $("#txtMenuSearchCode").val();
		xMenuCd_From = xMenuCd_From.replace(/\r\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\r/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(",,", ",");
		xMenuCd_From = xMenuCd_From.replace(/\,/g,"'\,'");
		if (xMenuCd_From != ""){
		    xMenuCd_From = "'" + xMenuCd_From + "'"
		}

	}else{
		// 複数選択以外
		xMenuCd_From = $("#txtMenuSearchCode_From").val();
	}
	
    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {  
                      strFurikaeMotoTenpoCd  : $("#idFurikaeMotoTenpoSelector").val()
                    , strFurikaeMotoBumonCd  : $("#idFurikaeMotoBumonSelector").val()
                    , strFurikaebi           : xstrFurikaebi
                    , strFurikaeYM           : xstrFurikaeYM
                    
                    , MenuCd_kbn         : $("#idSearchMenuCDKubun").val()
                    , strMenuCode_From   : $("#idSearchMenuCD_From").val()
                    , strMenuCode_To     : $("#idSearchMenuCD_To").val()
                    , strMenuNm          : afAjaxSearch_EscapeSJIS($("#idSearchMenuName").val())
                    , strStartUpDateTime     : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
                   
                    , intPageHoukou       	: xintPageHoukou
		            , intMaxCount     		: $("#idSearchMenuKensu").val()
		            , lngRcdNumber        	: xlngRcdNumber
		            , strMethod           	: "asPageMove"
		            , strLogName      		: "<% = apstrLogName %>"
                    }

	asMenuSearchReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asMenuSearchReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMenuSearchReDisplay(vDataMap) {

    $("#idMenuSearchLayerMeisai").html("");
    $("#idMenuSearchLayerMeisai").hide();
    $("#idMenuSearchLayerMeisaiMessage").hide();
    
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	asDebugShowMap(vDataMap);
	csAspitLoad({
	    selector   : "#idMenuSearchLayerMeisai"
        ,name       : "asMenuSearchReDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf430/ajax_reload_layer_MenuSearch.asp"
        ,data       : vDataMap
        ,success    : function(text) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afDisplayMessage_MenuSearchLayer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// データ無し
                    afDisplayMessage_MenuSearchLayer("<%= MSG_INF007%>");
                    break;
                default:
                    $("#idMenuSearchLayerMeisai").show();
                    break;
            }
        }
        ,error      : function(text) { // 通信タイムアウト時処理
            afDisplayMessage_MenuSearchLayer("<%= MSG_ERR057%>");
        }
        ,complete   : function(text) { // 共通後処理
            // Wait画像非表示
            afAjaxWaitHide();
            // ﾒﾆｭｰ選択時処理
            $(".MenuSentaku").click(
                function(){

                    // 振替伝票画面-明細テーブルにレコードを追加
                    afMenuShokuzaiSentakuMethod($(this));
                });
        }
	});


}

<%
'************************************************************************
'*  関数名		: afMenuShokuzaiWtUpdateMethod() 
'*  機能概要	: 食材表示ﾚｲﾔｰで更新ボタンを押下した際の処理
'*  引数		: なし
'*  備考		: 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function afMenuShokuzaiWtUpdateMethod(){

    var xintGyouBangou                              // 行番号（条件用）
    var xstrDataList_EdaBangou		= new Array();  // 枝番号(条件用)
    var xstrDataList_Tanka			= new Array();  // 単価（更新用）
    var xstrDataList_FurikaeSuryo	= new Array();  // 振替数量（更新用）
    var xstrDataList_Kingaku		= new Array();  // 金額（更新用）
    var xstrDataList_Tekiyou		= new Array();  // 摘要（更新用）
	var xlngMenuGenka  // 金額集計値
	xlngMenuGenka = 0;
	
	$("#idMenuShokuzaiTable tr.meisai").each(function(i){
		xintGyouBangou = $("#idShokuzaibetsu_GyouBangou_"+ i).val();
		// 1行あたりの処理
		xstrDataList_EdaBangou.push($("#idShokuzaibetsu_EdaBangou_"+ i).val());
		xstrDataList_Tanka.push($("#idInputShokuzaibetsu_Tanka_"+ i).val());
		xstrDataList_FurikaeSuryo.push($("#idInputShokuzaibetsu_FurikaeSuryo_"+ i).val());
		xstrDataList_Kingaku.push($("#idShokuzaibetsu_Kingaku_"+ i).text().replace(/,/g,""));
		xstrDataList_Tekiyou.push($("#idInputSyokuzaibetsuTekiyou_"+ i).val());
		// 原価集計
		var xRecipeSuryo = Number($("#idShokuzaibetsu_RecipeSu_" + i).val());
		var xInputTanka = Number(xstrDataList_Tanka[i]);
		xlngMenuGenka += (xRecipeSuryo * xInputTanka);
	});

    //明細の原価金額表示を更新
	$("#MeisaiMenuGenka_" + (xintGyouBangou-1)).html((Math.round(xlngMenuGenka*100)/100).toFixed(2));
	var xMenuFurikaeSuryo = Number($("#idMeisaiMenuFurikaeSuryou_" + (xintGyouBangou-1)).val());
	var xMenuKingaku = Math.round(xlngMenuGenka*xMenuFurikaeSuryo);
	$("#MeisaiMenuGenkaKingaku_" + (xintGyouBangou-1)).html(cfNumericToCommaString(xMenuKingaku));
		
    // ajaxWait画像を表示
	afAjaxWaitShow();

    var xDataMap = {
	      intGyouBangou             : xintGyouBangou
	    , strDataList_EdaBangou	    : xstrDataList_EdaBangou.join("\n")
	    , strDataList_Tanka         : xstrDataList_Tanka.join("\n")
	    , strDataList_FurikaeSuryo	: xstrDataList_FurikaeSuryo.join("\n")
	    , strDataList_Kingaku	    : xstrDataList_Kingaku.join("\n")
	    , strDataList_Tekiyou	    : afAjaxSearch_EscapeSJIS(xstrDataList_Tekiyou.join("\n"))
	    , strStartUpDateTime        : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
    }

    // 選択したメニューを構成する食材の振替情報をワークテーブルに更新する(ajax)
    csAspitAjax({
        name       : "afMenuShokuzaiWtUpdateMethod"
        ,url        : "../tgf430/ajax_Update_MenuShokuzaiWork.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
            var data = text.split(",")
            switch(data[0]){
                case "SUCCESS":
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("一時保存が終了しました。");
                    break;
                case "timeout":
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR001%>");
                    break;
                case "err":
                    afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
                    break;
            }
        }
        ,error      : function(text) { // 通信タイムアウト時処理
            // ajaxエラー
            afDisplayMessage_SyokuzaibetuHyoujiLayer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
			$("#idMenuSearchLayerMessage").html(text);
            $("#idMenuSearchLayerMessage").show();
            <%End If%>
        }
        ,complete   : function(text) { // 共通後処理

            // Wait画像非表示
            afAjaxWaitHide();	
        }
    });

}

<%
'************************************************************************
'*	JS関数名    : afDisplayLayer
'*	機能概要    : レイヤー表示処理
'*	引数        : xLayerId：表示要素ID
'*	備考        : 無し
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
// レイヤーを表示する
function afDisplayLayer(xLayerId) {
	cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}


<%
'************************************************************************
'*	JS関数名    : asGetCookieWithDefault
'*	機能概要    : クッキー保存された値を取り出し戻す。値がなかった場合はValue値を返却
'*	引数        : クッキー値
'*	備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	//alert("キー：" + vKey + " / 値：" +xValue);
	return ((xValue == "") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asMenuKensakuJoukenReset
'*	機能概要    : 検索条件フォームのリセットを実施
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'************************************************************************
%>
function asMenuKensakuJoukenReset(){
    
    var xValue;
    
	<%' ﾒﾆｭｰ検索ﾚｲﾔｰ %>
	$("#idSelMenuKensu").val(asGetCookieWithDefault("TGF430MenuKensu", "<%= P_CON_SEL_COUNT_DEFAULT_SHOKUZAI_LAYER %>"));
	$("#txtMenuSearchCode").val("");
	$("#txtMenuSearchCode_From").val("");
	$("#txtMenuSearchCode_To").val("");
	$("#txtMenuNm").val("");
	$("input[name=rdoMenuSearch]:eq(0)").attr("checked", true);
	var xParam = "MenuSearch";
	asChangeCodeShiteiMethod(xParam)

}




// -->
</script>

<%
End Sub
%>
