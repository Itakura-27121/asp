<!-- Rev 22.4.8 layer_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub csCreateJavascriptHtml_ShokuzaiSearchLayer(ByVal vMotoTenpo, ByVal vSakiTenpo, ByVal vMotoBumon, ByVal vSakiBumon, _
                                               ByVal vintTenpoIndex, ByVal vintHaisouFurikaeShokuzaiFlg, ByVal vlngLogonTenpoCd)
'************************************************************************
'*  関数名		: Sub csCreateJavascriptHtml_ShokuzaiSearchLayer() 
'*  機能概要	: レイヤーのJavascriptを出力する(食材・メニュー検索)
'*  版数		: 001
'*  引数        : ByVal vMotoTenpo		                : 振替元店舗
'*		        : ByVal vSakiTenpo		                : 振替先店舗
'*		        : ByVal vMotoBumon		                : 振替元部門
'*		        : ByVal vSakiBumon		                : 振替先部門
'*				: ByVal vintTenpoIndex	                : ログイン店舗コード表示順
'*				: ByVal vintHaisouFurikaeShokuzaiFlg	: 配送部門振替食材制御フラグ
'*				: ByVal vlngLogonTenpoCd            	: ログイン店舗コード(食材検索画面で条件に使用)
'*  備考		: 
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'*              : Rev 15.8.5   ページ遷移時、検索条件で指定の値が無効になる不具合対応 by 高木
'*				: Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'*              : Rev 20.10.1  No.191 help-5956 振替伝票のマイナス数量・単価入力を不可とする対応 by 西野
'*				: Rev 22.4.8   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
%>

<script type="text/javascript">
<!--

    var xShokuzaiAddArray = new Array();
    
$(function(){

    // 検索条件-食材検索実行処理
	$("img[name=SyokuzaiSearch]").click(
	    function(){
	        <%' 店舗ログイン時のチェック%>
	        if ("<%=apstrComType %>" == "4"){
                if ($("#" + "<% = vMotoTenpo %>").val() != "<%= vintTenpoIndex %>"){
                    if ($("#" + "<% = vSakiTenpo %>").val() != "<%= vintTenpoIndex %>"){
                        alert("振替元または振替先にログインした店舗コードを選択して下さい");
                        return false;
                    }
                }
	        }
	        <%' 食材コードチェック %>
			var $xShokuzaiCdFrom = $("#txtShokuzaiSearchCode_From");
			var $xShokuzaiCdTo = $("#txtShokuzaiSearchCode_To");
			var $xShokuzaiCd = $("#txtShokuzaiSearchCode");
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xShokuzaiCdFrom,$xShokuzaiCdFrom.text,true)) {
				return false;
			}
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xShokuzaiCdTo,$xShokuzaiCdTo.text,true)) {
				return false;
			}
			if ($xShokuzaiCd.val() != "") {
				cfValidateSQL_jQueryObj($xShokuzaiCd);
			}
			if (!cfValidateIsHankaku_jQueryObj($xShokuzaiCd)) {
				return false;
			}
			var xShokuzaiCode_text = $xShokuzaiCd.val();
			var xShokuzaiCodeList = xShokuzaiCode_text.split(/\r\n|\r|\n/);
			xShokuzaiCodeList.sort();
			xShokuzaiCodeList = jQuery.unique(xShokuzaiCodeList);
			for (var i = 0; i < xShokuzaiCodeList.length; i++) {
				if (xShokuzaiCodeList[i].length > 13) {
					alert("食材コードは半角13文字で入力してください。");
					return false;
				}
			}
			$xShokuzaiCd.val(xShokuzaiCodeList.join("\n"));
			
			<%'食材コード大小チェック'%>
			if ($xShokuzaiCdTo.val() != "") {
				if ($xShokuzaiCdFrom.val() > $xShokuzaiCdTo.val()) {
					alert("<%= MSG_ERR003%>");
					csFocus($xShokuzaiCdFrom);
					return false;
				}
			}	
			<%'食材名称SQLチェック'%>
			var $xShokuzaiName = $("#txtShokuzaiNm");
			if ($xShokuzaiName.val() != "") {
				cfValidateSQL_jQueryObj($xShokuzaiName);	
			}
			<%'食材名称文字数チェック'%>
			if (!cfValidateZenkakuLength_jQueryObj($xShokuzaiName,50)) {
				return false;
			}			        
	        afAjaxWaitShow();

	        //振替機能本部単価表示制御済の単価を表示させるかどうかを判断する　
	        //振替元店舗を基準に単価を表示させていたが、振替元が本部⇒振替先が店舗だった場合に、店舗に本部単価が表示されていた為
			afGetFurikaeHonbuTankaSeigyoFlg();
	    });


	// 検索条件-食材ｺｰﾄﾞのラジオボタン変更時処理
	$("input[name=rdoShokuzaiSearch]").click(
	    function(){
	        var xParam = "ShokuzaiSearch";
	        asChangeCodeShiteiMethod(xParam)
	        });


    // 食材検索条件-入力クリア処理
	$("img[name=SyokuzaiSearchClear]").click(
	    function(){
	        csShokuzaiKensakuJoukenReset();
	        });
	
});



//*************************************************************************************************************
// 食材検索ﾚｲﾔｰで食材選択ボタンを押下した際の処理
//*************************************************************************************************************
function afShokuzaiSentakuMethod(vObj){
	// 件数チェック
    if(Number($("#idShokuzaiMeisaiGyoCount").val()) >= 99){
		alert("最大数99件既に追加しています");
		return false;
	}
	
	// 必要データを取得
	var xIdx = vObj.closest('tr').children('td:eq(0)').attr('name');
	var xShokuzaiCd = $("#idShokuzaiSearch_ShokuzaiCd_" + xIdx ).text();
	var xShokuzaiNm = $("#idShokuzaiSearch_ShokuzaiNm_" + xIdx ).text();
	var xShokuzaiTani = $("#idShokuzaiSearch_ShokuzaiTani_" + xIdx ).val();
	var xShokuzaiTanka = $("#idShokuzaiSearch_ShokuzaiTanka_" + xIdx ).val();
	
	//四捨五入
	var xShokuzaiKingaku = 0;//Math.round(xShokuzaiTanka);
	
	
	// 最新の明細行数を取得
	var xlen = $("#idFurikaeDenpyouMeisai_ShokuzaiTbl tbody").children().length;
	xIdx = xlen - 1;
	
	// ajaxに渡す情報を生成
	var xDataMap =
			{
				strStartUpDateTime  : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
				, strShokuzaiCd     : xShokuzaiCd
				, strShokuzaiNm     : afAjaxSearch_EscapeSJIS(xShokuzaiNm)
				, strShokuzaiTaniNm : afAjaxSearch_EscapeSJIS(xShokuzaiTani)
				, intShokuzaiTanka  : xShokuzaiTanka
				, intMaxGyouBangou  : xlen
			}
	
	// 選択したメニューを構成する食材をワークテーブルに追加する(ajax)
	csAspitAjax({
	    name       : "afShokuzaiSentakuMethod"
        ,url        : "../common/layer_shokuzai/ajax_Insert_ShokuzaiWork.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(rText, textStatus, jqXHR) { // 正常系処理
            var data = rText.split(",")
            if (data[0] == "SUCCESS"){ 
                vObj.attr("src","<%= G_CON_IMG_BTN_SUB_NOADDTION %>");
                xShokuzaiAddArray.push(xShokuzaiCd);
                
   				//食材行数をカウント
                $("#idShokuzaiMeisaiGyoCount").val(Number($("#idShokuzaiMeisaiGyoCount").val()) + Number(1));
                
                $("[name='rdoNyuryokuHouhou']").attr("disabled", "disabled");
                var xHtml = "<tr class='meisai'>";
                xHtml = xHtml + "<td class='cell_field' id='MeisaiSyokuzaiCode_" + xIdx + "'>" + xShokuzaiCd +  "</td>";
                xHtml = xHtml + "<td class='cell_field'  id='MeisaiSyokuzaiMei_" + xIdx + "'>" + xShokuzaiNm +  "</td>";
                xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiFurikaeSuryou_" + xIdx + "'><input class='MeisaiShokuzaiInput' type='text' name='" + xIdx + "' id='idMeisaiSyokuzaiFurikaeSuryou_" + xIdx + "' value='' maxlength='11' size='12' style='ime-mode:disabled;width:100%;text-align:right'></td>";
                xHtml = xHtml + "<td class='cell_field cell_center' id='MeisaiSyokuzaiTani_" + xIdx + "'>" + xShokuzaiTani +  "</td>";
                <%if Cstr(Session("Wk_ComType"))="3" then %> 
                                xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiTanka_" + xIdx + "'><input class='MeisaiShokuzaiInput' type='text' name='" + xIdx + "' id='idMeisaiSyokuzaiTanka_" + xIdx + "' value='" + xShokuzaiTanka + "' maxlength='10' size='11' style='ime-mode:disabled;width:100%;text-align:right'></td>";
                <%else %> 
                                xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiTanka_" + xIdx + "'><input type='hidden' name='" + xIdx + "' id='idMeisaiSyokuzaiTanka_" + xIdx + "' value='" + xShokuzaiTanka + "' >" + cfNumericToCommaString(xShokuzaiTanka) + "</td>";
                <%end if %> 

                xHtml = xHtml + "<td class='cell_field cell_right' id='MeisaiSyokuzaiKingaku_" + xIdx + "'>" + xShokuzaiKingaku + "</td>";
                xHtml = xHtml + "<td class='cell_field' id='MeisaiSyokuzaiTekiyou_" + xIdx + "'><input type='text' class='MeisaiShokuzaiInput' name='txtMeisaiSyokuzaiTekiyou_" + xIdx + "' id='idMeisaiSyokuzaiTekiyou_" + xIdx + "' value='' maxlength='50' style='width:100%;'></td>";
                xHtml = xHtml + "<input type='hidden' id='MeisaiSyokuzaiGyouBangou_" + xIdx+ "' name='" + xIdx + "' value='"+ data[1] +"' />";
                xHtml = xHtml + "</tr>";
					
                // 振替伝票画面の明細TBLにレコードを追加する
                $('#idFurikaeDenpyouMeisai_ShokuzaiTbl').append(xHtml);
					
					
                // 動的に追加された要素にchangeイベントをバインドする
                $("#"+'idMeisaiSyokuzaiFurikaeSuryou_' + xIdx).bind('change',function(){
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
					
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }

                    //振替数量-ﾏｲﾅｽﾁｪｯｸ 
                    if ( Number($("#idMeisaiSyokuzaiFurikaeSuryou_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替数量がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("単価がマイナスの値になっています")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiTanka) > 9999999.99 || (Number(xSyokuzaiTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
					
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xSyokuzaiTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
					
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
					
                    //摘要-桁数チェック
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
                    $("#idExistFubi").val(0);
                    $('#MeisaiSyokuzaiKingaku_' + xSyokuzaiIdx ).text(cfNumericToCommaString(xSyokuzaiKingaku));
                });
				
                // 動的に追加された要素にchangeイベントをバインドする
                $("#"+'idMeisaiSyokuzaiTanka_' + xIdx).bind('change',function(){
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
					
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }

                    //振替数量-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiFurikaeSuryou_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替数量がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("単価がマイナスの値になっています")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiTanka) > 9999999.99 || (Number(xSyokuzaiTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
					
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xSyokuzaiTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
					
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
					
                    //摘要-桁数チェック
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    $("#idExistFubi").val(0);
                    $('#MeisaiSyokuzaiKingaku_' + xSyokuzaiIdx ).text(cfNumericToCommaString(xSyokuzaiKingaku));
                });
				
                // 動的に追加された要素にchangeイベントをバインドする
                $("#"+'idMeisaiSyokuzaiTekiyou_' + xIdx).bind('change',function(){
					
                    var xSyokuzaiIdx  = xIdx;
                    var xSyokuzaiSuryou = $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).val();
                    var xSyokuzaiTanka = $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).val();
					
                    // 振替数量-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }

                    //振替数量-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiFurikaeSuryou_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("振替数量がマイナスの値になっています。")
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiSuryou) > 9999999.999 || (Number(xSyokuzaiSuryou)+'.').match(/\.\d*/)[0].length - 1 > 3){
                        alert("数量桁数が制限を超えています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //必須
                    if(cfValidateIsBlank_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx,"振替単価") == false){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    //単価-ﾏｲﾅｽﾁｪｯｸ
                    if ( Number($("#idMeisaiSyokuzaiTanka_" + xSyokuzaiIdx).val()) < 0 ){
                        alert("単価がマイナスの値になっています")
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    // 単価-数値ﾁｪｯｸ
                    if (!cfValidateIsNumeric_ById('idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx)){
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    if(Number(xSyokuzaiTanka) > 9999999.99 || (Number(xSyokuzaiTanka)+'.').match(/\.\d*/)[0].length - 1 > 2){
                        alert("単価桁数が制限を超えています。");
                        $("#idExistFubi").val(1);
                        $('#idMeisaiSyokuzaiTanka_' + xSyokuzaiIdx).focus();
                        return false;
                    }
					
                    // 金額-桁数ﾁｪｯｸ
                    var xSyokuzaiKingaku = xSyokuzaiSuryou * xSyokuzaiTanka;
                    //四捨五入
                    xSyokuzaiKingaku = Math.round(xSyokuzaiKingaku);
					
                    if (!cfNumChk(xSyokuzaiKingaku,8)){
                        alert("金額が想定以上の数値になっています。");
                        $('#idMeisaiSyokuzaiFurikaeSuryou_' + xSyokuzaiIdx).focus();
                        $("#idExistFubi").val(1);
                        return false;
                    } 
					
                    //摘要-桁数チェック
                    <%' 桁数チェック 50バイト %>
                    if (cfValidateLength_ById('idMeisaiSyokuzaiTekiyou_'+ xSyokuzaiIdx,50)==false){
                        $("#idExistFubi").val(1);
                        return false;
                    }
					
                    $("#idExistFubi").val(0);
                });
				
            }else if(rText == "NON_ACTION"){
                alert("既に追加されています");
            }else if (rText == "ERROR"){
                $("#idSyokuzaiSearchLayerMeisai").html("");
                $("#idSyokuzaiSearchLayerMeisai").hide();
                afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
            }else if(rText == "TIMEOUT"){
                $("#idSyokuzaiSearchLayerMeisai").html("");
                $("#idSyokuzaiSearchLayerMeisai").hide();
                afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR001%>");
            }
	    }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            $("#idSyokuzaiSearchLayerMeisai").html("");
            $("#idSyokuzaiSearchLayerMeisai").hide();
            afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
	    }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
	    }
});

}


//機能概要：指定桁数の数値かチェックし判定を返却
function cfNumChk(vNum,vlen){
    var xlenCnt = vNum.toString().length;

    if (xlenCnt > vlen){
        return false;
    }
    return true;
}


//*************************************************************************************************************
//  食材検索レイヤーにメッセージを表示する
//*************************************************************************************************************
function afDisplayMessage_SyokuzaiSearchLayer(xMsg) {
	var xHtml = "";
	xHtml = xHtml + "<table width='100%' height='80px;'>";
	xHtml = xHtml + "<tr>";
	xHtml = xHtml + "	<td class='cell_center'>";
	xHtml = xHtml + "		<span class='forMessage'>" + xMsg + "</span>";
	xHtml = xHtml + "	</td>";
	xHtml = xHtml + "</tr>";
	xHtml = xHtml + "</table>";
	$("#idSyokuzaiSearchLayerMeisaiMessage").show();
	$("#idSyokuzaiSearchLayerMeisaiMessage").html(xHtml);
	
	$("#idSyokuzaiSearchLayerMeisai").hide();
	// Wait画像非表示
	afAjaxWaitHide();
}

//*************************************************************************************************************
// Ajax:食材検索レイヤー表示
//*************************************************************************************************************
function afAjax_ReloadSyokuzaiSearchLayer() {
    // Wait画像表示
    afAjaxWaitShow();
    $("#idSyokuzaiSearchLayerMeisai").html("");
    $("#idSyokuzaiSearchLayerMeisaiMessage").html("");
    $("#idSyokuzaiSearchLayerMeisaiMessage").hide();
    // 食材検索レイヤー表示
	afDisplayShokuzaiKensakuLayer("idSyokuzaiSearchLayer");
	
	//レイヤー表示直後に食材ｺｰﾄﾞ選択要素の初期化
	csShokuzaiKensakuJoukenReset();

    // Wait画像非表示
    afAjaxWaitHide();
}

//*************************************************************************************************************
// Ajax:食材検索実行
//*************************************************************************************************************
function afAjax_ReloadSyokuzaiSearchMeisai() {

    $("#idSyokuzaiSearchLayerMeisai").html("");
    $("#idSyokuzaiSearchLayerMeisai").hide();
    $("#idSyokuzaiSearchLayerMeisaiMessage").html("");
    $("#idSyokuzaiSearchLayerMeisaiMessage").hide();

    
    // 振替日
	var xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xstrFurikaeYM = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val();
    
    //-- 食材コード
	var xShokuzaiCd_From;
	if($("input[name=rdoShokuzaiSearch]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		
		xShokuzaiCd_From = $("#txtShokuzaiSearchCode").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\,/g,"'\,'");
		if (xShokuzaiCd_From != ""){
		    xShokuzaiCd_From = "'" + xShokuzaiCd_From + "'"
		}

	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#txtShokuzaiSearchCode_From").val();
	}
	
	
	$("#idSearchShokuzaiCD_From").val(xShokuzaiCd_From);
	$("#idSearchShokuzaiCD_To").val($("#txtShokuzaiSearchCode_To").val());
	$("#idSearchShokuzaiKubun").val($("input[name=rdoShokuzaiSearch]:checked").val());
	$("#idSearchShokuzaiName").val($("#txtShokuzaiNm").val());
	$("#idSearchShokuzaiKensu").val($("#idSelKensu").val());
	csSetCookie("TGF430ShokuZaiKensu", $("#idSelKensu").val()); // 食材検索件数
	csSetCookie("TGF430ToriatsukaiShokuzai", $("input[name=rdoToriatsukaiShokuzai]:checked").val()); //発注仕入取扱食材

    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {  
                      strFurikaeMotoTenpoCd		        : $("#" + "<% cwStr(vMotoTenpo) %>").val()
                    , strFurikaeMotoBumonCd		        : $("#" + "<% cwStr(vMotoBumon) %>").val()
                    , strFurikaeSakiTenpoCd		        : $("#" + "<% cwStr(vSakiTenpo) %>").val()
                    , strFurikaeSakiBumonCd		        : $("#" + "<% cwStr(vSakiBumon) %>").val()
                    , strFurikaebi				        : xstrFurikaebi
                    , strFurikaeYM				        : xstrFurikaeYM
                    
                    , shokuzaiCd_kbn			        : $("input[name=rdoShokuzaiSearch]:checked").val()
                    , strShokuzaiCode_From		        : xShokuzaiCd_From
                    , strShokuzaiCode_To		        : $("#txtShokuzaiSearchCode_To").val()
                    , strshokuzaiNm				        : afAjaxSearch_EscapeSJIS($("#txtShokuzaiNm").val())
                    , strHanseihinKbn			        : $("input[name=rdoHanseihin]:checked").val()
                    , strToriatsukaiShokuzaiKbn         : $("input[name=rdoToriatsukaiShokuzai]:checked").val()
                    , strKikaku					        : afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
                    , strStartUpDateTime		        : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
                    , intHaisouFurikaeShokuzaiFlg		: "<% cwStr(vintHaisouFurikaeShokuzaiFlg) %>"
                    , lngLogonTenpoCd           		: "<% cwStr(vlngLogonTenpoCd) %>"
                   
                    , intPageHoukou       		        : 0
		            , intMaxCount     			        : $("#idSelKensu").val()
		            , lngRcdNumber        		        : 0
		            , strMethod           		        : "asPageMove"
                    }


    //M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ= 0 制御しない
    if($("#idFurikaeHonbuTankaFlg").val() == "0"){
        var xUrl= "../common/layer_shokuzai/ajax_reload_layer_ShokuzaiSearch.asp"
    }
    //M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ= 1 制御する
    else{
        var xUrl= "../common/layer_shokuzai/ajax_reload_layer_TenpoShokuzaiSearch.asp"
    }


    csAspitLoad({
        selector   : "#idSyokuzaiSearchLayerMeisai"
        ,name       : "afAjax_ReloadSyokuzaiSearchMeisai"
        ,url        : xUrl
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(text, status) { // 正常系処理
            switch (text) {
                case 'err':	// エラー
                    afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
                    break;
                case 'timeout': //タイムアウト
                    afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// データ無し
                    afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_INF007%>");
                    break;
                default:
                    $("#idSyokuzaiSearchLayerMeisai").show();

                    break;
            }
        }
        ,error      : function(text, status) { // Ajaxエラー時処理
            afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idSyokuzaiSearchLayerMeisai").html(text);
            $("#idSyokuzaiSearchLayerMeisai").show();
            <%End If%>
        }
        ,complete   : function(text, status) { // 共通後処理
            // 食材選択時処理
            $("img[name=ShokuzaiSentaku]").click(
                function(){

                    // 振替伝票画面-明細テーブルにレコードを追加
                    afShokuzaiSentakuMethod($(this))
                });
        
            // Wait画像非表示
            afAjaxWaitHide();
        }
    });


}

<%
'************************************************************************
'*	JS関数名    : afGetFurikaeHonbuTankaSeigyoFlg
'*	機能概要    : 振替機能本部単価表示制御ﾌﾗｸﾞ取得(ajax)
'*	備考        : 無し
'*  更新履歴	: Rev 22.4.11 新規作成 by 横尾
'************************************************************************
 %>
    function afGetFurikaeHonbuTankaSeigyoFlg() {

        var xDataMap = {  }

        csAspitLoad({
            selector   : "#idDivFurikaeHonbuTankaFlg"
            ,name       : "afGetFurikaeHonbuTankaSeigyoFlg"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,url        : "../common/layer_shokuzai/ajax_Get_FurikaeHonbuTankaSeigyoInfo.asp"
            ,success    : function(text, status) { // 正常系処理
                switch (text) {
                    case 'err':	// エラー
                        afShowMessage("<%= MSG_ERR057%>");
                        break;
                    case 'timeout':	// タイムアウト
                        afShowMessage("<%= MSG_ERR001%>");
                        break;
                    case 'data_none':	// 検索データ無し
                        afShowMessage("<%= MSG_INF007%>");
                        break;
                    default:	// 正常終了
              
                }
            }
            ,error      : function(text, status) { // 通信タイムアウト時処理
                // ajaxエラー
                afShowMessage("<%= MSG_ERR057%>");
            }
            ,complete   : function(text, status) { // 共通後処理
                afAjax_ReloadSyokuzaiSearchMeisai();

            }
    });

    }
<%
'************************************************************************
'*	JS関数名    : afDisplayShokuzaiKensakuLayer
'*	機能概要    : レイヤー表示処理
'*	引数        : xLayerId：表示要素ID
'*	備考        : 無し
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'************************************************************************
%>
// レイヤーを表示する
function afDisplayShokuzaiKensakuLayer(xLayerId) {
	cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}


<%
'************************************************************************
'*	JS関数名    : asChangeCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'************************************************************************
%>
var xstrIdName;
function asChangeCodeShiteiMethod(xstrIdName) {
    
	var xMenuCodeShiteiMethod = $("input[name=rdo" + xstrIdName + "]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 
		$("#txt" + xstrIdName + "Code_To").removeAttr("disabled");
		$("#txt" + xstrIdName + "Code_To").removeClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").show();
		$("#txt" + xstrIdName + "Code").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 
		$("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		$("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		$("#txt" + xstrIdName + "Code_To").val('');

		$("#txt" + xstrIdName + "Code_From").hide();
		$("#txt" + xstrIdName + "Code").show();
		
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'*              : Rev 15.8.5   ページ遷移時、検索条件で指定の値が無効になる不具合対応 by 高木
'*				: Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
%>
function asPageMove(vObj) {


    var xintPageHoukou;
	var xlngRcdNumber = $("#hidRcdNumber").val();

	switch (vObj.id) {
	case "imgPagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (-1);
		break;
	case "imgPagePrev":
		xintPageHoukou = 2;
		break;
	case "selPage":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPageNext":
		xintPageHoukou = 1;
		break;
	case "imgPageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMaxCount").val() - 0) * ($("#hidPageMax").val() - 2);
		break;
	}
	
	// 振替日
	var xstrFurikaebi = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
    
    //-- 食材コード
	var xShokuzaiCd_From;
	if($("input[name=rdoShokuzaiSearch]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		xShokuzaiCd_From = $("#txtShokuzaiSearchCode").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#txtShokuzaiSearchCode_From").val();
	}
	
    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {  
                      strFurikaeMotoTenpoCd  : $("#" + "<% = vMotoTenpo %>").val()
                    , strFurikaeMotoBumonCd  : $("#" + "<% = vMotoBumon %>").val() //追加
                    , strFurikaeSakiTenpoCd  : $("#" + "<% = vSakiTenpo %>").val()
                    , strFurikaeSakiBumonCd  : $("#" + "<% = vSakiBumon %>").val()
                    , strFurikaebi           : xstrFurikaebi
                    
                    , shokuzaiCd_kbn         : $("#idSearchShokuzaiKubun").val()
                    , strShokuzaiCode_From   : $("#idSearchShokuzaiCD_From").val()
                    , strShokuzaiCode_To     : $("#idSearchShokuzaiCD_To").val()
                    , strshokuzaiNm          : afAjaxSearch_EscapeSJIS($("#idSearchShokuzaiName").val())
                    , strStartUpDateTime     : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
                   
                    , strHanseihinKbn			      : $("#hidHanseihinKbn").val()
                    , strToriatsukaiShokuzaiKbn       : $("#hidToriatsukaiShokuzaiKbn").val()
                    , strKikaku					      : afAjaxSearch_EscapeSJIS($("#hidKikaku").val())
                    , intHaisouFurikaeShokuzaiFlg	  : afAjaxSearch_EscapeSJIS($("#hidHaisouFurikaeShokuzaiFlg").val())
                    , lngLogonTenpoCd				  : afAjaxSearch_EscapeSJIS($("#hidLogonTenpoCd").val())

                    , intPageHoukou       	: xintPageHoukou
		            , intMaxCount     		: $("#idSearchShokuzaiKensu").val()
		            , lngRcdNumber        	: xlngRcdNumber
		            , strMethod           	: "asPageMove"
		            , strLogName      		: "<% = apstrLogName %>"
                    }

	asReDisplay(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'*          	: Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay(vDataMap) {

    $("#idSyokuzaiSearchLayerMeisai").html("");
    $("#idSyokuzaiSearchLayerMeisai").hide();
    
	// ajaxWait画像を表示
    afAjaxWaitShow()
    asDebugShowMap(vDataMap);

    //M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ= 0 制御しない
    if($("#idFurikaeHonbuTankaFlg").val() == "0"){
        var xUrl= "../common/layer_shokuzai/ajax_reload_layer_ShokuzaiSearch.asp"
    }
        //M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ= 1 制御する
    else{
        var xUrl= "../common/layer_shokuzai/ajax_reload_layer_TenpoShokuzaiSearch.asp"
    }

    csAspitLoad({
        selector   : "#idSyokuzaiSearchLayerMeisai"
        ,name       : "afAjax_ReloadSyokuzaiSearchMeisai"
        ,url        : xUrl
        ,data       : vDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(text, status) { // 正常系処理
        switch (text) {
            case 'err':	// エラー
                afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
                break;
            case 'timeout': //タイムアウト
                afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR001%>");
                break;
            case 'data_none':	// データ無し
                afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_INF007%>");
                break;
            default:
                $("#idSyokuzaiSearchLayerMeisai").show();

                break;
            }
        }
        ,error      : function(text, status) { // Ajaxエラー時処理
            afDisplayMessage_SyokuzaiSearchLayer("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
                // エラー内容をHTML表示
            $("#idSyokuzaiSearchLayerMeisai").html(text);
            $("#idSyokuzaiSearchLayerMeisai").show();
            <%End If%>
        }
        ,complete   : function(text, status) { // 共通後処理
            // 食材選択時処理
            $("img[name=ShokuzaiSentaku]").click(
                function(){

                    // 振替伝票画面-明細テーブルにレコードを追加
                    afShokuzaiSentakuMethod($(this))
                });
        
            // Wait画像非表示
            afAjaxWaitHide();
        }
    });

}


<%
'************************************************************************
'*	JS関数名    : csGetCookieWithDefault_ShokuzaiKensakuLayer
'*	機能概要    : クッキー保存された値を取り出し戻す。値がなかった場合はValue値を返却
'*	引数        : クッキー値
'*	備考        : 
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'************************************************************************
%>
function csGetCookieWithDefault_ShokuzaiKensakuLayer(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	//alert("キー：" + vKey + " / 値：" +xValue);
	return ((xValue == "") ? vDefault : xValue);
}


<%
'************************************************************************
'*	JS関数名    : csShokuzaiKensakuJoukenReset
'*	機能概要    : 検索条件フォームのリセットを実施
'*	引数        : 
'*	備考        : 
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'************************************************************************
%>
function csShokuzaiKensakuJoukenReset(){
    
    var xValue;
    
    <%' 表示件数 %>
    $("#idSelKensu").val(csGetCookieWithDefault_ShokuzaiKensakuLayer("TGF430ShokuZaiKensu", "<%= P_CON_SEL_COUNT_DEFAULT_SHOKUZAI_LAYER %>"));
	
	<%' 食材検索ﾚｲﾔｰ %>
	$("#txtShokuzaiSearchCode").val("");
	$("#txtShokuzaiSearchCode_From").val("");
	$("#txtShokuzaiSearchCode_To").val("");
	$("#txtShokuzaiNm").val("");
	$("#txtKikaku").val("");
	$("input[name=rdoHanseihin]:eq(0)").attr("checked", true);
	$("input[name=rdoShokuzaiSearch]:eq(0)").attr("checked", true);
	$("input[name=rdoToriatsukaiShokuzai]:eq(" + csGetCookieWithDefault_ShokuzaiKensakuLayer("TGF430ToriatsukaiShokuzai", "<%= P_CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU %>") + ")").attr("checked", true);
    var xParam = "ShokuzaiSearch";
    asChangeCodeShiteiMethod(xParam)

}



// -->
</script>

<%
End Sub
%>
