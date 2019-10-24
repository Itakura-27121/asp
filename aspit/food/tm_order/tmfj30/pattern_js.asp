<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by minenaga
'*              : Rev 14.05.30 同一の頭文字、使用コード範囲を設定している先があるかチェック by 内田
'*              : Rev 14.6.16  「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 18.12.3  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************

	
	'--------------------------------------------------
	' パターン設定画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){

    $("img[name='imgCmdSearch']").show();
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "tmfj30LayerClose":    //レイヤーの閉じるボタン
			    cfClosePopup();
			    break;
			case "tmfj30UpdateButton":    //レイヤーの更新ボタン
			    // ajaxWait画像を表示
			    if (asCheckInput_Layer() == false) {
				    break;
				}else{
                    $("#hidInputLayerModify").val("false")
			        $(window).scrollTop(0);
                    afAjaxWaitShow();
                    asINSERT_UPDATE_Method();
			    }
			    break;
			case "tmfj30DeleteButton":    //レイヤーの削除ボタン
			    // ajaxWait画像を表示
                $("#hidInputLayerModify").val("false")
			    $(window).scrollTop(0);
                afAjaxWaitShow();
			    asDELETE_Method();
			    break;
			case "imgCmdSearch":    //検索ボタン
			    // 入力検索条件をチェック
				if (asCheckInput_Detail() == false) {
				    $("#divKensaku").show();
				    break;
				}else{
				    //Cookie保存(件数)
                    csSetCookie('sKenSu',$(".showNum option:selected").val());

			        asSearchDetail(1);
			    }
			    break;

			case "imgSeachDetailReset": //入力リセット(検索条件)
			    if(csGetCookie("sKenSu") == ""){
			        $("#selPattern_SearchMaxCount").val(<%=P_CON_MAX_COUNT_DEFAULT %>);
			    }else{
			        $("#selPattern_SearchMaxCount").val(csGetCookie('sKenSu'));
			    }
			    
			    $("textarea[name='txtShiIreSakiCode']").val("");
			    $("input[name='txtShiIreSakiCode_From']").val("");
			    $("input[name='txtShiIreSakiCode_To']").val("");
			    $("input[name='rdoShiIreSaki'][value='1']").attr("checked", true);
			    asChangeCodeShiteiMethod("ShiIreSaki");
			    $("input[name='txtSName']").val("");
			    $("input[name='rdoKensaku'][value='3']").attr("checked", true);
			    break;
			case "imgPT01Reset":    //入力リセット(レイヤーpt01)
			    $("input[name='rdoKetaSuuKubun'][value='"+$("input[name='sKetaSuuKubun']").val()+"']").attr("checked", true);   //桁数区分
			    if($("input[name='sKetaSuuKubun']").val() == "1"){
			        $("input[name='txtKetaSuu']").attr("disabled", true);
			        $("input[name='txtKetaSuu']").addClass("txtDisabled");
			    }else{
			        $("input[name='txtKetaSuu']").attr("disabled", false);
			        $("input[name='txtKetaSuu']").removeClass("txtDisabled");
			    }
			    
			    $("input[name='rdoKashiraMojiKubun'][value='"+$("input[name='sKashiraMojiKubun']").val()+"']").attr("checked", true);   //頭文字区分
			    if($("input[name='sKashiraMojiKubun']").val() == "1"){
			        $("input[name='txtKashiraMoji']").attr("disabled", true);
			        $("input[name='txtKashiraMoji']").addClass("txtDisabled");
			    }else{
			        $("input[name='txtKashiraMoji']").attr("disabled", false);
			        $("input[name='txtKashiraMoji']").removeClass("txtDisabled");
			    }
			    
			    $("input[name='rdoJidouFuban'][value='"+$("input[name='sJidouFuban']").val()+"']").attr("checked", true);   //自動付番
			    if($("input[name='sCodeHaniKubun']").val() == 1){   //使用コード範囲
			        $("input[name='chkCodeHaniKubun']").attr("checked", false);
			        $("input[name='chkCodeHaniKubun']").val(1);
			        $("input[name='txtCodeHaniStart']").attr("disabled", true).addClass("txtDisabled");
			        $("input[name='txtCodeHaniStop']").attr("disabled", true).addClass("txtDisabled");
			        //$("input[name='rdoJidouFuban']").attr("disabled", true);
			    }else{
			        $("input[name='chkCodeHaniKubun']").attr("checked", true);
			        $("input[name='chkCodeHaniKubun']").val(2);
			        $("input[name='txtCodeHaniStart']").attr("disabled", false).removeClass("txtDisabled");
			        $("input[name='txtCodeHaniStop']").attr("disabled", false).removeClass("txtDisabled");
			        $("input[name='rdoJidouFuban']").attr("disabled", false);
			        
			    }
			    $("input[name='txtKetaSuu']").val($("input[name='sKetaSuu']").val() == 0 ? "" : $("input[name='sKetaSuu']").val());
			    $("input[name='txtKashiraMoji']").val($("input[name='sKashiraMoji']").val());
			    $("input[name='txtCodeHaniStart']").val($("input[name='sCodeHaniStart']").val());
			    $("label[name='labCodeHaniStart']").text($("input[name='sKashiraMoji']").val());
			    $("input[name='txtCodeHaniStop']").val($("input[name='sCodeHaniStop']").val());
			    $("label[name='labCodeHaniStop']").text($("input[name='sKashiraMoji']").val());
			    $("textarea[name='txtMeishoRule']").val($("input[name='sMeishoRule']").val());
			    break;
			case "imgPT02Reset":    //入力リセット(レイヤーpt02)
			    
			    $("input[name='rdoNewTouRoku'][value='"+$("input[name='sNewTouRoku']").val()+"']").attr("checked", true);   //新規登録権限
			    $("input[name='rdoUpdateKigen'][value='"+$("input[name='sUpdateKigen']").val()+"']").attr("checked", true);   //更新期限
			    $("input[name='rdoAttachmentFileEditAuth'][value='"+$("input[name='sAttachmentFileEditAuth']").val()+"']").attr("checked", true);   //添付ファイル編集権限
			    $("input[name='rdoKigyoShokuCode'][value='"+$("input[name='sKigyoShokuCode']").val()+"']").attr("checked", true);   //企業食材コード
			    $("input[name='rdoKigyoShokuName'][value='"+$("input[name='sKigyoShokuName']").val()+"']").attr("checked", true);   //企業食材名称
			    $("input[name='rdoKigyoShokuKanaName'][value='"+$("input[name='sKigyoShokuKanaName']").val()+"']").attr("checked", true);   //企業食材カナ名称
			    $("input[name='rdoShiIreKikaku'][value='"+$("input[name='sShiIreKikaku']").val()+"']").attr("checked", true);   //規格
			    $("input[name='rdoShokuDaiBunrui'][value='"+$("input[name='sShokuDaiBunrui']").val()+"']").attr("checked", true);   //食材大分類
			    $("input[name='rdoShokuChuBunrui'][value='"+$("input[name='sShokuChuBunrui']").val()+"']").attr("checked", true);   //食材中分類
			    $("input[name='rdoKigyoKikaku'][value='"+$("input[name='sKigyoKikaku']").val()+"']").attr("checked", true);   //規格
			    
			    if($("input[name='sShokuDaiBunrui']").val() != 1){
			        $("#chkShokuDaiBunruiShokiKubun").removeAttr("disabled"); 
			    }else{
			        $("#chkShokuDaiBunruiShokiKubun").attr("disabled", true);
			        $("#chkShokuDaiBunruiShokiKubun").val(1);
			    }
			    $("input[name='rdoShokuDaiBunrui']:checked").change();

			    if($("input[name='sShokuChuBunrui']").val() != 1){
			        $("#chkShokuChuBunruiShokiKubun").removeAttr("disabled");
			    }else{
			        $("#chkShokuChuBunruiShokiKubun").attr("disabled", true);
			        $("#chkShokuChuBunruiShokiKubun").val(1);
			    }
			    
			    //大分類
			    $("input[name='chkShokuDaiBunruiShokiKubun']").val($("input[name='sShokuDaiBunruiShokiKubun']").val());
			    if($("input[name='chkShokuDaiBunruiShokiKubun']").val() == 1){
			        $("input[name='chkShokuDaiBunruiShokiKubun']").attr("checked", false);
			        $("#chkShokuDaiBunruiShokiKubun").val(1);
			        //非活性
			        $("select[name='selShokuDaiBunruiShokiValue']").attr("disabled", true);
			    }else{
			        //ﾁｪｯｸ有のときは活性状態にする
			        $("input[name='chkShokuDaiBunruiShokiKubun']").attr("checked", true);
			        $("#chkShokuDaiBunruiShokiKubun").val(2);
			        $("select[name='selShokuDaiBunruiShokiValue']").removeAttr("disabled");
			        $("#chkShokuDaiBunruiShokiKubun").removeAttr("disabled");
			    }
			    
			    //中分類
			    $("input[name='chkShokuChuBunruiShokiKubun']").val($("input[name='sShokuChuBunruiShokiKubun']").val());
			    if($("input[name='chkShokuChuBunruiShokiKubun']").val() == 1){
			        $("input[name='chkShokuChuBunruiShokiKubun']").attr("checked", false);
			        $("#chkShokuChuBunruiShokiKubun").val(1);
			        //非活性
			        $("select[name='selShokuChuBunruiShokiValue']").attr("disabled", true);
			    }else{
			        //ﾁｪｯｸ有のときは活性状態にする
			        $("input[name='chkShokuChuBunruiShokiKubun']").attr("checked", true);
			        $("select[name='selShokuChuBunruiShokiValue']").removeAttr("disabled");
			        $("#chkShokuChuBunruiShokiKubun").val(2);
			        $("#chkShokuChuBunruiShokiKubun").removeAttr("disabled");
			    }
			    
			    <%' 大分類・中分類セレクトの初期化は、フォームごとリセットするわけでは無いため、共通関数の都合上、個別で共通js変数の初期化準備を行いロードし直す関数を呼び出す '%>
                ag_selShokuDaiBunruiShokiValue_SetValue = ag_selShokuDaiBunruiShokiValue_InitValue;
                ag_selShokuChuBunruiShokiValue_SetValue = ag_selShokuChuBunruiShokiValue_InitValue;
                ag_selShokuDaiBunruiShokiValue_InitFlag = true;
                ag_selShokuChuBunruiShokiValue_InitFlag = true;
                cfLoadSelect_selShokuDaiBunruiShokiValue();

			    break;
			case "imgPT03Reset":     //入力リセット(レイヤーpt03)
			    if($("input[name='sGyoshaShokuCode']").val() == 1){   //大分類
			        $("input[name='chkGyoshaShokuCode']").attr("checked", false);
			        $("input[name='chkGyoshaShokuCode']").val(1);
			    }else{
			        $("input[name='chkGyoshaShokuCode']").attr("checked", true);
			        $("input[name='chkGyoshaShokuCode']").val(2);
			    }
			    if($("input[name='sKikakuTsuuti']").val() == 1){   //中分類
			        $("input[name='chkKikakuTsuuti']").attr("checked", false);
			        $("input[name='chkKikakuTsuuti']").val(1);
			    }else{
			        $("input[name='chkKikakuTsuuti']").attr("checked", true);
			        $("input[name='chkKikakuTsuuti']").val(2);
			    }
			    if($("input[name='sHaisou']").val() == 1){   //大分類
			        $("input[name='chkHaisou']").attr("checked", false);
			        $("input[name='chkHaisou']").val(1);
			    }else{
			        $("input[name='chkHaisou']").attr("checked", true);
			        $("input[name='chkHaisou']").val(2);
			    }
			    if($("input[name='sGyoshaShokuName']").val() == 1){   //中分類
			        $("input[name='chkGyoshaShokuName']").attr("checked", false);
			        $("input[name='chkGyoshaShokuName']").val(1);
			    }else{
			        $("input[name='chkGyoshaShokuName']").attr("checked", true);
			        $("input[name='chkGyoshaShokuName']").val(2);
			    }
			    if($("input[name='sKikakuTsuutiKana']").val() == 1){   //大分類
			        $("input[name='chkKikakuTsuutiKana']").attr("checked", false);
			        $("input[name='chkKikakuTsuutiKana']").val(1);
			    }else{
			        $("input[name='chkKikakuTsuutiKana']").attr("checked", true);
			        $("input[name='chkKikakuTsuutiKana']").val(2);
			    }
			    if($("input[name='sSouba']").val() == 1){   //中分類
			        $("input[name='chkSouba']").attr("checked", false);
			        $("input[name='chkSouba']").val(1);
			    }else{
			        $("input[name='chkSouba']").attr("checked", true);
			        $("input[name='chkSouba']").val(2);
			    }
			    if($("input[name='sGyoshaShokuKanaName']").val() == 1){   //大分類
			        $("input[name='chkGyoshaShokuKanaName']").attr("checked", false);
			        $("input[name='chkGyoshaShokuKanaName']").val(1);
			    }else{
			        $("input[name='chkGyoshaShokuKanaName']").attr("checked", true);
			        $("input[name='chkGyoshaShokuKanaName']").val(2);
			    }
			    break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
    
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//件数
	var xRecordCount = <%=P_CON_MAX_COUNT_DEFAULT %>;
	if (csGetCookie("sKenSu")!=""){
	    xRecordCount = csGetCookie("sKenSu");
	}
	$("#selPattern_SearchMaxCount").val(xRecordCount);
	$("#selPattern_MaxCount").val(xRecordCount);
	
	
	$("input[name=rdoShiIreSaki]").live("click",function(){
        var xParam = "ShiIreSaki";
        asChangeCodeShiteiMethod(xParam);
        
    });
    
    
    //検索条件Toggle
    $("img#idSearchDivToggle").live("click",function(){
        if($("#divKensaku").size() > 0){
          $("#divKensaku").toggle();
          if($("#divKensaku").css('display') == "none") {
                $(this).attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
            }else if($("#divKensaku").css('display') == "block") {
                $(this).attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
            }
        }else{
          $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
		  frmReload.submit();
        }
    });
    
    //レイヤー表示
    $("tr.idShiIreSakiCode td a").live("click",function(){
        var shiIreSakiData = $(this).parent().parent().find("input");//$(this).attr("href");
        var sKigyoCode = <% = aplngLogonKigyoCd %>;
        var sCode = shiIreSakiData[0].value;    //仕入先コード
        var sName = shiIreSakiData[1].value;    //仕入先名称
        var sConf = shiIreSakiData[2].value;    //設定
        csSetCookie('sKigyoCode',<% = aplngLogonKigyoCd %>)
        csSetCookie('sCode',shiIreSakiData[0].value)
        csSetCookie('sName',shiIreSakiData[1].value)
        csSetCookie('sConf',shiIreSakiData[2].value)
        asOpenPopupMeisaiTestLayer(sKigyoCode,sCode,sName,sConf);    //レイヤーに仕入先CD.仕入先名称を渡す
        return false;   //遷移処理キャンセル
    });
    
    
    //toggle
    $("#idMeisaiTestLayerMeisai img#pt01ToggleDiv").live("click",function(){
        $("#pt01_01").toggle();
        if($("#pt01_01").css('display') == "none") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_OPEN %>");
        }else if($("#pt01_01").css('display') == "block") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_CLOSE %>");
        }
    });
    $("#idMeisaiTestLayerMeisai img#pt02ToggleDiv").live("click",function(){
        $("#pt02_01").toggle();
        if($("#pt02_01").css('display') == "none") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_OPEN %>");
        }else if($("#pt02_01").css('display') == "block") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_CLOSE %>");
        }
    });
    $("#idMeisaiTestLayerMeisai img#pt03ToggleDiv").live("click",function(){
        $("#pt03_01").toggle();
        if($("#pt03_01").css('display') == "none") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_OPEN %>");
        }else if($("#pt03_01").css('display') == "block") {
            $(this).attr("src","<%=G_CON_IMG_BTN_TOGGLE_CLOSE %>");
        }
    });
    
    //分類処理(select)
    var OptionTempName;
    $("#idMeisaiTestLayerMeisai select").live("change",function(){
        /*OptionTempName = "s" + $(this).attr("name").replace("sel", "");
        $("#idMeisaiTestLayerMeisai select[name='"+ $(this).attr("name") + "'] option:selected").each(function(){
            $("#idMeisaiTestLayerMeisai input[name='" + OptionTempName + "']").val($(this).val());
            alert($(this).val());
        });*/
    });
    
    //ラジオボタン処理
    var rdoTempName;
    $("#idMeisaiTestLayerMeisai input:radio").live("change",function(){
        /*rdoTempName = "s" + $(this).attr("name").replace("rdo", "");
        $("#idMeisaiTestLayerMeisai input[name='" + rdoTempName + "']").val($(this).val()); //通知有*/
        //活性・非活性($(this).attr("name")で場合わけ)
        switch($(this).attr("name")){
          case "rdoKetaSuuKubun":
            if($(this).val() == 2){
            /*if($("#idMeisaiTestLayerMeisai input[name='" + rdoTempName + "']").val() == 2){*/
                $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").removeAttr("disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").val('');
            }else{
                $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").attr("disabled", "disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKetaSuu']").val('');
            }
            break;
          case "rdoKashiraMojiKubun":
            if($(this).val() == 2){
            /*if($("#idMeisaiTestLayerMeisai input[name='" + rdoTempName + "']").val() == 2){*/
                var textWrite = $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").val();
                $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").removeAttr("disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").val('');
		        /*var textWrite = $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").val();*/
	            $("#idMeisaiTestLayerMeisai [name='labCodeHaniStart']").html(textWrite);
	            $("#idMeisaiTestLayerMeisai [name='labCodeHaniStop']").html(textWrite);
            }else{
                $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").attr("disabled", "disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").val('');
	            $("#idMeisaiTestLayerMeisai [name='labCodeHaniStart']").html("");
	            $("#idMeisaiTestLayerMeisai [name='labCodeHaniStop']").html("");
            }
            break;
          /*case "rdoJidouFuban":
            if($(this).val() == 2){
                $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").removeAttr("disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").val('');
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").removeAttr("disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").val('');
            }else{
                $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").attr("disabled", "disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").val('');
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").attr("disabled", "disabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").val('');
            }
            break;*/
          case "rdoShokuDaiBunrui":
            if( $(this).val() == 1 ){
                //大分類
                $("#chkShokuDaiBunruiShokiKubun").attr("disabled", true).val(1);
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai input[name='chkShokuDaiBunruiShokiKubun']").attr("checked", false);
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").val(0);                     
                $("input[name=rdoShokuChuBunrui]").val([1]).change();
                $("input[name=rdoShokuChuBunrui]").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").change();
            }else{
                //大分類            
                $("input[name=rdoShokuChuBunrui]").attr("disabled", false);                
                $("#idMeisaiTestLayerMeisai input[name='chkShokuDaiBunruiShokiKubun']").removeAttr("disabled");
            }
            break;
          case "rdoShokuChuBunrui":
            if( $(this).val() == 1 ){
                //中分類
                $("#chkShokuChuBunruiShokiKubun").attr("disabled", true).val(1);
                //$("#idMeisaiTestLayerMeisai input[name='chkShokuChuBunruiShokiKubun']").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai select[name='selShokuChuBunruiShokiValue']").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai input[name='chkShokuChuBunruiShokiKubun']").attr("checked", false);
                $("#idMeisaiTestLayerMeisai select[name='selShokuChuBunruiShokiValue']").val(0);
            }else{
                //中分類
                $("#idMeisaiTestLayerMeisai input[name='chkShokuChuBunruiShokiKubun']").removeAttr("disabled");
            }
            break;
          default : break;
        }
        
    });
    //チェックボックス処理
    var chkTempName = "";
    $("#idMeisaiTestLayerMeisai input:checkbox").live("change",function(){
        /*chkTempName = "s" + $(this).attr("name").replace("chk", "");
        if($(this).attr("checked")){
            $("#idMeisaiTestLayerMeisai input[name='" + chkTempName + "']").val(2); //通知有
        }else{
            $("#idMeisaiTestLayerMeisai input[name='" + chkTempName + "']").val(1); //通知無
        };*/
        if($(this).attr("checked")){
            $(this).val(2); //通知有
        }else{
            $(this).val(1); //通知無
        };
        //活性・非活性($(this).attr("name")で場合わけ)
        switch($(this).attr("name")){
          case "chkCodeHaniKubun":
            if($(this).val() == "2"){
            /*if($("#idMeisaiTestLayerMeisai input[name='" + chkTempName + "']").val() == "2"){*/
                $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").attr("disabled", false);
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").val('');
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").attr("disabled", false);
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").removeClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").val('');
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='1']").attr("checked", true);
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='2']").attr("disabled", false);
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='3']").attr("disabled", false);
            }else{
                $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").attr("disabled", true);
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStart']").val('');
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").attr("disabled", true);
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").addClass("txtDisabled");
		        $("#idMeisaiTestLayerMeisai input[name='txtCodeHaniStop']").val('');
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='1']").attr("checked", true);
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='2']").attr("disabled", true);
		        //$("#idMeisaiTestLayerMeisai input[name='rdoJidouFuban'][value='3']").attr("disabled", true);
            }
            break;
          case "chkShokuDaiBunruiShokiKubun":
            if($(this).val() == "2"){
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").attr("disabled", false);
            }else{
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").val(0);
                $("#idMeisaiTestLayerMeisai select[name='selShokuDaiBunruiShokiValue']").change();
            }
            break;
          case "chkShokuChuBunruiShokiKubun":
            if($(this).val() == "2"){
                $("#idMeisaiTestLayerMeisai select[name='selShokuChuBunruiShokiValue']").attr("disabled", false);
            }else{
                $("#idMeisaiTestLayerMeisai select[name='selShokuChuBunruiShokiValue']").attr("disabled", true);
                $("#idMeisaiTestLayerMeisai select[name='selShokuChuBunruiShokiValue']").val(0);
            }
            break;
          default : break;
        }
        //alert($("#idMeisaiTestLayerMeisai input[name='" + chkTempName + "']").val())
        
    });
    
    //頭文字入力・表示
    $("#idMeisaiTestLayerMeisai input[name='txtKashiraMoji']").live("click blur keydown keyup keypress change",function(){
        /*chkTempName = "s" + $(this).attr("name").replace("txt", "");*/
        var textWrite = $(this).val();
        /*$("#idMeisaiTestLayerMeisai input[name='" + chkTempName + "']").val(textWrite);*/
	    $("#idMeisaiTestLayerMeisai [name='labCodeHaniStart']").html(textWrite);
	    $("#idMeisaiTestLayerMeisai [name='labCodeHaniStop']").html(textWrite);
    });

	//****************************************
 	//閉じる前にアラート(レイヤー１段目)
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
	cfClosePopup = function() {
        //検索条件のIDが表示か非表示かどうかで確認メッセージの出力を判定
        if ($("#hidInputLayerModify").val() == 'true') {
            if (!confirm("今設定されようとした内容は登録されませんがよろしいですか？")) {
	            return false;
            }            
        }
	    funcOriginal();
	}

    //初期表示検索
    asSearchDetail(0);
	
});


<%
'************************************************************************
'*	JS関数名    : cfPreClosePopup
'*	機能概要    : レイヤークローズ時に再読み込み
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by minenaga
'************************************************************************
%>

<%' cfClosePopupに割り込み %>
var funcOriginal = cfClosePopup;
cfClosePopup = function() {
    //更新画面が非表示かどうかで画面更新か確認
    if($("#pt01").size() == 0 ){
        asSearchDetail(2);
    }
    funcOriginal();
}


<%
'************************************************************************
'*	JS関数名    : asSearchDetail
'*	機能概要    : 詳細検索はここで行う
'*	引数        : vFlg:0→初期表示 1:検索実行 2:更新・削除後処理
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>

function asSearchDetail(vFlg){

    var sCodeTemp;
    var sCodeStart = "";

    afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	
	if($("input[name='rdoShiIreSaki']:checked").val() == "2"){
        sCodeTemp = $("#txtShiIreSakiCode").val();

	    var xTempArray = sCodeTemp.split(",");
        for(var i in xTempArray) {
            if(xTempArray[i] != "") {
                sCodeStart = sCodeStart + xTempArray[i] + ",";
            }
        }
        sCodeStart = sCodeStart.replace(/,+$/g,'');   //最後のコンマは削除する
    }else{
        sCodeStart = $("#txtShiIreSakiCode_From").val();
    }
    
    if(vFlg == 0){
        //初期表示
	    var xDataMap = {
	          sSearchFlag   : "NG"
		    , sDisNumber    : $(".showNum option:selected").val()
		    , sCodeStart    : ""
		    , sCodeStop     : ""
		    , sCodeKubun    : $("input[name='rdoShiIreSaki']:checked").val()
		    , sName         : ""
		    , sConf         : $("input[name='rdoKensaku']:checked").val()
		    , strLogName    : "<% = apstrLogName %>"
		    , intFcMode     : "<% = apintFcMode %>"
	    }
    }else if(vFlg == 1){
        //検索実行
	    var xDataMap = {
	          sSearchFlag   : "OK"
		    , sDisNumber    : $(".showNum option:selected").val()
		    , sCodeStart    : sCodeStart
		    , sCodeStop     : $("#txtShiIreSakiCode_To").val()
		    , sCodeKubun    : $("input[name='rdoShiIreSaki']:checked").val()
		    , sName         : afAjaxSearch_EscapeSJIS($("#txtSName").val())
		    , sConf         : $("input[name='rdoKensaku']:checked").val()
		    , strLogName    : "<% = apstrLogName %>"
		    , intFcMode     : "<% = apintFcMode %>"
	    }
    }else{
        //更新・削除後処理
	    var xDataMap = {
	          sSearchFlag   : "OK"
		    , sDisNumber    : $("#hidPattern_MaxCount").val()   <%'*検索条件部と明細部で表示件数が異なる場合にエラーとなるため、明細部の表示件数で再表示するように変更 %>
		    , sCodeStart    : $("#hidPattern_CodeStart").val()
		    , sCodeStop     : $("#hidPattern_CodeStop").val()
		    , sCodeKubun    : $("#hidPattern_CodeKubun").val()
		    , sName         : afAjaxSearch_EscapeSJIS($("#hidPattern_Name").val())
		    , sConf         : $("#hidPattern_Conf").val()
		    , strLogName    : "<% = apstrLogName %>"
		    , intFcMode     : "<% = apintFcMode %>"
		    , intPageHoukou : 1
		    , intMaxCount   : $("#hidPattern_MaxCount").val()
		    , lngRcdNumber  : $("#hidPattern_RcdNumber").val() - $("#hidPattern_MaxCount").val()
	    }
    }
    
	asDebugShowMap(xDataMap)
	
	// 明細Divをクリア
	$("#divPatternMeisai").html("");
	$("#divPatternMeisai").hide();

	$("#divPatternMeisai").load
		(  "../tmfj30/pattern_search.asp"
		  , xDataMap
		  , function(text, status) {
         asSearchDetail_CallBack(text, status);
         //cfClosePopup();
        }
	);
}
function asSearchDetail_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divPatternMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divPatternMeisai").html(text);
		$("#divPatternMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
    $("#divKensaku").css("display","none");
    $("#idSearchDivToggle").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asINSERT_UPDATE_Method
'*	機能概要    : UPDATE・INSERT処理はここで行う
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 18.12.3  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
%>

function asINSERT_UPDATE_Method(){
    
    var xDataMap = {
         sPushFlag          : "INSERT_UPDATE"
        ,sCode              : csGetCookie("sCode")
        ,sName              : afAjaxSearch_EscapeSJIS(csGetCookie("sName"))
        ,sKigyoCode         : csGetCookie("sKigyoCode")
        ,sConf              : csGetCookie("sConf")
        ,sKetaSuuKubun      : $("input[name='rdoKetaSuuKubun']:checked").val()
        ,sKetaSuu           : $("input[name='txtKetaSuu']").val()
        ,sKashiraMojiKubun  : $("input[name='rdoKashiraMojiKubun']:checked").val()
        ,sKashiraMoji       : $("input[name='txtKashiraMoji']").val()
        ,sCodeHaniKubun     : $("input[name='chkCodeHaniKubun']").val()
        ,sCodeHaniStart     : $("input[name='txtCodeHaniStart']").val()
        ,sCodeHaniStop      : $("input[name='txtCodeHaniStop']").val()
        ,sJidouFuban        : $("input[name='rdoJidouFuban']:checked").val()
        ,sMeishoRule        : afAjaxSearch_EscapeSJIS($("textarea[name='txtMeishoRule']").val())
        ,sNewTouRoku        : $("input[name='rdoNewTouRoku']:checked").val()
        ,sUpdateKigen       : $("input[name='rdoUpdateKigen']:checked").val()
        ,sAttachmentFileEditAuth : $("input[name='rdoAttachmentFileEditAuth']:checked").val()
        ,sKigyoShokuCode    : $("input[name='rdoKigyoShokuCode']:checked").val()
        ,sKigyoShokuName    : $("input[name='rdoKigyoShokuName']:checked").val()
        ,sKigyoShokuKanaName  : $("input[name='rdoKigyoShokuKanaName']:checked").val()
        ,sShiIreKikaku      : $("input[name='rdoShiIreKikaku']:checked").val()
        ,sShokuDaiBunrui    : $("input[name='rdoShokuDaiBunrui']:checked").val()
        ,sShokuDaiBunruiShokiKubun  : $("input[name='chkShokuDaiBunruiShokiKubun']").val()
        ,sShokuDaiBunruiShokiValue  : $("select[name='selShokuDaiBunruiShokiValue']").val()
        ,sShokuChuBunrui    : $("input[name='rdoShokuChuBunrui']:checked").val()
        ,sShokuChuBunruiShokiKubun  : $("input[name='chkShokuChuBunruiShokiKubun']").val()
        ,sShokuChuBunruiShokiValue  : $("select[name='selShokuChuBunruiShokiValue']").val()
        ,sKigyoKikaku       : $("input[name='rdoKigyoKikaku']:checked").val()
        ,sShokuzaiChubunruiHissuKubun : $("input[name='rdoShokuzaiChubunruiHissuKubun']:checked").val()
        ,sGyoshaShokuCode   : $("input[name='chkGyoshaShokuCode']").val()
        ,sGyoshaShokuName   : $("input[name='chkGyoshaShokuName']").val()
        ,sGyoshaShokuKanaName  : $("input[name='chkGyoshaShokuKanaName']").val()
        ,sKikakuTsuuti      : $("input[name='chkKikakuTsuuti']").val()
        ,sKikakuTsuutiKana  : $("input[name='chkKikakuTsuutiKana']").val()
        ,sHaisou            : $("input[name='chkHaisou']").val()
        ,sSouba             : $("input[name='chkSouba']").val()
        ,sShohinInfoKanri   : $("input[name='rdoShohinInfoKanri']:checked").val()
        , strLogName        : "<% = apstrLogName %>"
		, intFcMode         : "<% = apintFcMode %>"
		, sCreatDate        : $("#hidLCreateDate").val()
    }
    
    
    asDebugShowMap(xDataMap)
    
    $.ajax({
       type: "POST",
       url: "../tmfj30/meisai_layer_ajax.asp",
       data: xDataMap,
       success: function(text, status){
         //asPageMove_Pattern(document.getElementById("selPattern_Page"));
         $("#idMeisaiTestLayer").show();
         $("#idMeisaiTestLayerMeisai").html(text);
	     afAjaxWaitHide();
	     $("#divKensaku").css("display","none");
       },
       error: function(text,status){
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divPatternMeisai").html(text);
		$("#divPatternMeisai").show();
		<%End If%>
       }
    });
}


<%
'************************************************************************
'*	JS関数名    : asDELETE_Method
'*	機能概要    : DELETE処理はここで行う
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>

function asDELETE_Method(){
    var xDataMap = {
         sPushFlag          : "DELETE"
        ,sCode              : csGetCookie("sCode")
        ,sName              : afAjaxSearch_EscapeSJIS(csGetCookie("sName"))
        ,sKigyoCode         : csGetCookie("sKigyoCode")
        ,sConf              : csGetCookie("sConf")
        , strLogName          : "<% = apstrLogName %>"
		, intFcMode           : "<% = apintFcMode %>"
		, sCreatDate        : $("#hidLCreateDate").val()
    }
    asDebugShowMap(xDataMap)
    
    $.ajax({
       type: "POST",
       url: "../tmfj30/meisai_layer_ajax.asp",
       data: xDataMap,
       success: function(text, status){
         //asPageMove_Pattern(document.getElementById("selPattern_Page"));
	     afAjaxWaitHide();
	     $("#idMeisaiTestLayerMeisai").html(text);
	     
       },
       error: function(text,status){
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divPatternMeisai").html(text);
		$("#divPatternMeisai").show();
		<%End If%>
       }
    });
    
}


<%
'************************************************************************
'*	JS関数名    : asChangeCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 成尾
'************************************************************************
%>

function asChangeCodeShiteiMethod(xstrIdName) {
    
    var P_CON_ATAI_SITEI = "1";   //値指定
    var P_CON_FUKUSUU_SITEI = "2";    //複数指定
    var P_CON_ZENPO_ICCHI = "3";  //前方一致
    var P_CON_HANI_SITEI = "4";   //範囲指定
    
	var xMenuCodeShiteiMethod = $("input[name=rdo" + xstrIdName + "]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	    //【値指定】【前方一致】
	    case P_CON_ATAI_SITEI:
	    case P_CON_ZENPO_ICCHI:
		    $("#txt" + xstrIdName + "Code_To").attr("disabled", "disabled");
		    $("#txt" + xstrIdName + "Code_To").addClass("txtDisabled");
		    $("#txt" + xstrIdName + "Code_To").val('');

		    $("#txt" + xstrIdName + "Code_From").show();
		    $("#txt" + xstrIdName + "Code").hide();
		    break;
    		
	    //【範囲指定】
	    case P_CON_HANI_SITEI: 
		    $("#txt" + xstrIdName + "Code_To").removeAttr("disabled");
		    $("#txt" + xstrIdName + "Code_To").removeClass("txtDisabled");
		    $("#txt" + xstrIdName + "Code_To").val('');

		    $("#txt" + xstrIdName + "Code_From").show();
		    $("#txt" + xstrIdName + "Code").hide();
		    break;
    		
	    //【複数指定】
	    case P_CON_FUKUSUU_SITEI: 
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
'*	JS関数名    : asOpenPopupMeisaiTestLayer
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>
function asOpenPopupMeisaiTestLayer(sKigyoCode,sCode,sName,sConf) {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	      strLogName : "<% = apstrLogName %>"
	    , sPushFlag  : "NO"
		, sCode      : sCode
		, sName      : afAjaxSearch_EscapeSJIS(sName)
		, sKigyoCode : sKigyoCode
		, sConf      : sConf
		, sCreatDate : $("#hidCreateDateTime").val()
	}
	asDebugShowMap(xDataMap)
	
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmfj30/meisai_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupMeisaiTestLayer_CallBack(text, status);}
		);
}
function asOpenPopupMeisaiTestLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idMeisaiTestLayer");
    }else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	//asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : onChange_Pattern_MaxCount_With_Info
'*  機能概要    : 明細部の表示件数変更時の実行処理(条件設定有)（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>
function onChange_Pattern_MaxCount_With_Info(vintMaxCount) {

	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
	      sSearchFlag         : "OK"
		, sDisNumber          : $("#hidPattern_DisNumber").val()
		, sCodeStart          : $("#hidPattern_CodeStart").val()
		, sCodeStop           : $("#hidPattern_CodeStop").val()
		, sCodeKubun          : $("#hidPattern_CodeKubun").val()
		, sName               : afAjaxSearch_EscapeSJIS($("#hidPattern_Name").val())
		, sConf               : $("#hidPattern_Conf").val()
		, strLogName          : "<% = apstrLogName %>"
		, intFcMode           : "<% = apintFcMode %>"
		, intPageHoukou       : 0
		, intMaxCount         : vintMaxCount
		, lngRcdNumber        : 0
		, strMethod           : "onChange_Pattern_MaxCount_With_Info"
		, strCreateDateTime   : $("#hidCreateDateTime").val()
	}
	
	asReDisplay_Pattern(xDataMap);
	//$("#selPattern_SearchMaxCount").val(vintMaxCount);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_Pattern
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>
function asPageMove_Pattern(vObj) {
	var xintPageHoukou = 1;
	var xlngRcdNumber = $("#hidPattern_RcdNumber").val();
	
	switch (vObj.id) {
	case "imgPattern_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (-1);
		break;
	case "imgPattern_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selPattern_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPattern_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgPattern_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * ($("#hidPattern_PageMax").val() - 2);
		break;
	}
	
	if(parseInt(vObj) >= 0){
	    //更新・削除時にページ移動せずに更新する場合
	    xintPageHoukou = 1;
		xlngRcdNumber = $("#hidPattern_RcdNumber").val() - $("#hidPattern_MaxCount").val();
	}
	
	
	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
	      sSearchFlag         : "OK"
		, sDisNumber          : $(".showNum option:selected").val()
		, sCodeStart          : $("#hidPattern_CodeStart").val()
		, sCodeStop           : $("#hidPattern_CodeStop").val()
		, sCodeKubun          : $("#hidPattern_CodeKubun").val()
		, sName               : afAjaxSearch_EscapeSJIS($("#hidPattern_Name").val())
		, sConf               : $("#hidPattern_Conf").val()
		, strLogName          : "<% = apstrLogName %>"
		, intFcMode           : "<% = apintFcMode %>"
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidPattern_MaxCount").val()
		, lngRcdNumber        : xlngRcdNumber
		, strMethod           : "asPageMove_Pattern"
		, strCreateDateTime   : $("#hidCreateDateTime").val()
	}
	asReDisplay_Pattern(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_Pattern
'*  機能概要    : divPatternMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'************************************************************************
%>
function asReDisplay_Pattern(vDataMap) {

	// 明細Divをクリア
	$("#divPatternMeisai").html("");
	$("#divPatternMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap)
	$("#divPatternMeisai").load
		(  "../tmfj30/pattern_ajax_redisplay.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_Pattern_CallBack(text, status);}
		);
}

function asReDisplay_Pattern_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			$("#divPatternMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divPatternMeisai").html(text);
		$("#divPatternMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
    $("#divKensaku").css("display","none");
    $("#idSearchDivToggle").attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Layer
'*	機能概要    : レイヤーでの入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 14.05.30 同一の頭文字、使用コード範囲を設定している先があるかチェック by 内田
'************************************************************************
%>
function asCheckInput_Layer(){

    var ketaKashiraMoji;
    var ketaCodeHaniStart;
    var ketaCodeHaniStop;
    var shiyoCodeHaniStart;
    var shiyoCodeHaniEnd;
    var ketasu;
    var xIni_CdHani;
    var ArrOtherxIni_CdHani;


	    
    <%'桁数－数値チェック & 必須チェック & 範囲チェック %>
    if($("input[name='rdoKetaSuuKubun']:checked").val() == "2"){
        //必須
        if(cfValidateIsBlank_ById("txtKetaSuu","桁数") == false){
            $("#txtKetaSuu").focus();
            //alert(cfReplaceMessage(MSG_ERR001_1,"桁数",""));
            return false;
        }
        
        //全角→半角
        if(cfConvertToHankaku_ById("txtKetaSuu") == false){
             $("#txtKetaSuu").focus();
            return false;
        }
        
        //数値
        if(cfValidateIsNumeric_ById("txtKetaSuu","数値") == false){
            $("#txtKetaSuu").focus();
            //alert(cfReplaceMessage(MSG_ERR001_1,"数値",""));
            return false;
        }
        //範囲(1-13)
        if(parseInt($("input[name='txtKetaSuu']").val(),10) < 1 || parseInt($("input[name='txtKetaSuu']").val(),10) > 13){
            $("#txtKetaSuu").focus();
            alert("桁数の指定は1～13で入力してください。");
            return false;
        }
        
    }
    
    <%'頭文字－半角英数チェック & 必須チェック & 不正文字チェック & 桁数チェック & 妥当性チェック %>
    if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){

        var xKetaSu;
        
        //必須
        if(cfValidateIsBlank_ById("txtKashiraMoji","頭文字") == false){
            $("#txtKashiraMoji").keydown();     //使用コード範囲の頭文字を削除するためにイベント実行(focusは関数内で実行している)
            return false;
        }
        $("#txtKashiraMoji").focus();   //使用コード範囲の頭文字を削除するためにフォーカスON
        
        //全角→半角
        if(cfConvertToHankaku_ById("txtKashiraMoji") == false){
            $("#txtKashiraMoji").focus();
            return false;
        }
        
        //半角英数
        if(cfValidateIsHankaku_ById("txtKashiraMoji") == false){
            $("#txtKashiraMoji").focus();
            return false;
        }
        //桁数
        ketaKashiraMoji = $("input[name='txtKashiraMoji']").val().length;
        if(cfValidateHankakuLength_ById("txtKashiraMoji",5) == false){
            $("#txtKashiraMoji").focus();
            return false;
        }
        //不正文字
        if(cfValidateSQL_ById("txtKashiraMoji") == false){
            $("#txtKashiraMoji").focus();
            return false;
        }
        
        //桁数初期値13格納処理
        xKetaSu = $("input[name='txtKetaSuu']").val();
        if( xKetaSu == "" ){
            xKetaSu = 13;
        }
        
        //妥当性
        if(Number(xKetaSu) <= $("input[name='txtKashiraMoji']").val().length ){
            alert("指定桁数以上となる頭文字の入力はできません。");
            $("input[name='txtKashiraMoji']").focus();
            return false;
        }
        //食材コードチェック
        if ( cfValidateIsSyokuzaiCd_ById('txtKashiraMoji','頭文字',true)==false ){return false;}
        
    }
    
    var codeHaniMaxNumber;
    //桁数保持
    if($("input[name='chkCodeHaniKubun']").attr("checked")){
        ketaCodeHaniStart = $("input[name='txtCodeHaniStart']").val().length;
        ketaCodeHaniStop = $("input[name='txtCodeHaniStop']").val().length;
    }else{
        ketaCodeHaniStart = 0;
        ketaCodeHaniStop = 0;
    }
    
    <%'使用コード範囲－半角英数チェック & 必須チェック & 不正文字チェック & 桁数チェック & 妥当性チェック & 入力桁数チェック %>
    if($("input[name='rdoJidouFuban']:checked").val() ==1 && $("input[name='chkCodeHaniKubun']").attr("checked")){
        
        //必須
        if(cfValidateIsBlank_ById("txtCodeHaniStart","使用コード範囲開始") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        if(cfValidateIsBlank_ById("txtCodeHaniStop","使用コード範囲終了") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        //全角→半角
        if(cfConvertToHankaku_ById("txtCodeHaniStart") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        
        if(cfConvertToHankaku_ById("txtCodeHaniStop") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        
        //半角英数
        if(cfValidateIsHankaku_ById("txtCodeHaniStart") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        if(cfValidateIsHankaku_ById("txtCodeHaniStop") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        //食材コードチェック
        if ( cfValidateIsSyokuzaiCd_ById('txtCodeHaniStart','使用コード範囲開始',true)==false ){return false;}
        if ( cfValidateIsSyokuzaiCd_ById('txtCodeHaniStop','使用コード範囲終了',true)==false ){return false;}
        
        //入力可能桁数取得
        if($("input[name='rdoKetaSuuKubun']:checked").val() == "2"){
            if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){
                codeHaniMaxNumber = parseInt($("#txtKetaSuu").val(),10) - parseInt($("#txtKashiraMoji").val().length,10);
            }else{
                codeHaniMaxNumber = parseInt($("#txtKetaSuu").val(),10);
            }
        }else{
            if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){
                codeHaniMaxNumber = 13 - parseInt($("#txtKashiraMoji").val().length,10);
            }else{
                codeHaniMaxNumber = 13;
            }
        }

         //妥当性(桁数チェックと内容が被るので桁数チェックは不要)
        if(codeHaniMaxNumber != $("#txtCodeHaniStart").val().length ){
            alert("桁数の指定が不正です。（※桁数=頭文字＋使用コード範囲の桁数）\n使用コード範囲を指定する場合は、必ず桁数も指定してください。\n　（例）使用コード範囲：「001～100」\n　　　　桁数：指定する「3」\n　（例）頭文字+使用コード範囲：「abc0001～abc2000」\n　　　　桁数：指定する「7」");
            $("input[name='txtCodeHaniStart']").focus();
            return false;
        }
        if(codeHaniMaxNumber != $("#txtCodeHaniStop").val().length ){
            alert("桁数の指定が不正です。（※桁数=頭文字＋使用コード範囲の桁数）\n使用コード範囲を指定する場合は、必ず桁数も指定してください。\n　（例）使用コード範囲：「001～100」\n　　　　桁数：指定する「3」\n　（例）頭文字+使用コード範囲：「abc0001～abc2000」\n　　　　桁数：指定する「7」");
            $("input[name='txtCodeHaniStop']").focus();
            return false;
        }
        
        //範囲チェック(桁数一致チェックは妥当性チェックが通れば一致するので不要)
        if( $("#txtCodeHaniStart").val() > $("#txtCodeHaniStop").val()){
            $("#txtCodeHaniStart").focus();
            alert("使用コード範囲の範囲指定が誤っています。")
            return false;
        }
    }
    
    <%'自動付番（使用コード範囲）－数値チェック & 必須チェック & 不正文字チェック & 桁数チェック & 妥当性チェック & 入力桁数チェック %>
    if($("input[name='rdoJidouFuban']:checked").val() == 2 || ($("input[name='rdoJidouFuban']:checked").val() == 3 && $("input[name='chkCodeHaniKubun']").attr("checked")) ){
    
        //必須
        if(cfValidateIsBlank_ById("txtCodeHaniStart","使用コード範囲開始") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        if(cfValidateIsBlank_ById("txtCodeHaniStop","使用コード範囲終了") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        //全角→半角
        if(cfConvertToHankaku_ById("txtCodeHaniStart") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        
        if(cfConvertToHankaku_ById("txtCodeHaniStop") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        //数値
        if (afLocalValidateIsCode_jQueryObj("txtCodeHaniStart") == false || cfValidateHankakuLength_ById("txtCodeHaniStart",13) == false || cfValidateSQL_ById("txtCodeHaniStart") == false){
            $("#txtCodeHaniStart").focus();
            return false;
        }
        if (afLocalValidateIsCode_jQueryObj("txtCodeHaniStop") == false || cfValidateHankakuLength_ById("txtCodeHaniStop",13) == false || cfValidateSQL_ById("txtCodeHaniStop") == false){
            $("#txtCodeHaniStop").focus();
            return false;
        }
        
        //食材コードチェック
        if ( cfValidateIsSyokuzaiCd_ById('txtCodeHaniStart','使用コード範囲開始',true)==false ){return false;}
        if ( cfValidateIsSyokuzaiCd_ById('txtCodeHaniStop','使用コード範囲終了',true)==false ){return false;}
        
        //入力可能桁数取得
        if($("input[name='rdoKetaSuuKubun']:checked").val() == "2"){
            if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){
                codeHaniMaxNumber = parseInt($("#txtKetaSuu").val(),10) - parseInt($("#txtKashiraMoji").val().length,10);
            }else{
                codeHaniMaxNumber = parseInt($("#txtKetaSuu").val(),10);
            }
        }else{
            if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){
                codeHaniMaxNumber = 13 - parseInt($("#txtKashiraMoji").val().length,10);
            }else{
                codeHaniMaxNumber = 13;
            }
        }
        
         //妥当性(桁数チェックと内容が被るので桁数チェックは不要)
        if(codeHaniMaxNumber != $("#txtCodeHaniStart").val().length ){
            alert("桁数の指定が不正です。（※桁数=頭文字＋使用コード範囲の桁数）\n使用コード範囲を指定する場合は、必ず桁数も指定してください。\n　（例）使用コード範囲：「001～100」\n　　　　桁数：指定する「3」\n　（例）頭文字+使用コード範囲：「abc0001～abc2000」\n　　　　桁数：指定する「7」");
            $("input[name='txtCodeHaniStart']").focus();
            return false;
        }

        if(codeHaniMaxNumber != $("#txtCodeHaniStop").val().length ){
            alert("桁数の指定が不正です。（※桁数=頭文字＋使用コード範囲の桁数）\n使用コード範囲を指定する場合は、必ず桁数も指定してください。\n　（例）使用コード範囲：「001～100」\n　　　　桁数：指定する「3」\n　（例）頭文字+使用コード範囲：「abc0001～abc2000」\n　　　　桁数：指定する「7」");
            $("input[name='txtCodeHaniStop']").focus();
            return false;
        }

        
        //範囲チェック(桁数一致チェックは妥当性チェックが通れば一致するので不要)
        if( parseInt($("#txtCodeHaniStart").val(),10) > parseInt($("#txtCodeHaniStop").val(),10)){
            $("#txtCodeHaniStart").focus();
            alert("使用コード範囲の範囲指定が誤っています。")
            return false;
        }
    }
    
    
    <%'仕入先名称－文字数チェック(全角３００文字) & SQL不正文字チェック %>
    if(cfValidateLength_ById("txtMeishoRule",300) == false){
        $("#txtKashiraMoji").focus();
        return false;
    }
    
    //使用コード範囲がチェックオンかつ頭文字指定ありの場合、同一の頭文字が設定、使用コード範囲が被っていないかチェック
//    if($("input[name='chkCodeHaniKubun']").attr("checked") && $("input[name='rdoKashiraMojiKubun']:checked").val() == "2" && $("#hidCheckCdCnt").val() != "0"){
    if($("#hidCheckCdCnt").val() != "0"){
        //他仕入先に設定がある場合のみチェックを行う
        
        //他仕入先の頭文字_使用コード範囲開始_使用コード範囲終了を配列に格納
        if ($("#hidCheckCdList").val() != ""){
            ArrOtherxIni_CdHani =  $("#hidCheckCdList").val().split(",");
        }

        var xKashiramoji;
        var xHaniFrom;
        var xHaniTo;
        var xArrWk;
        var xMaxKeta
        var xSelfHaniFrom
        var xSelfHaniTo

        if($("input[name='rdoKashiraMojiKubun']:checked").val() == "2"){
            //頭文字を指定する場合
            //件数分ループ
            if ($.isArray(ArrOtherxIni_CdHani)){
                for(var i = 0; i < ArrOtherxIni_CdHani.length; i++){
                    //他仕入先の頭文字_使用コード範囲開始_使用コード範囲終了を"_"で区切り配列に格納
                    xArrWk = ArrOtherxIni_CdHani[i].split("_");
                    xKashiramoji = xArrWk[0];
                    xHaniFrom = xArrWk[1];
                    xHaniTo = xArrWk[2];

                    //頭文字CDが一致する場合、範囲チェック
                    if($("#txtKashiraMoji").val() == xKashiramoji){
			            if (confirm("同一の頭文字を設定している仕入先が存在しますが、更新しますか？")) {
                            break;				
			            }else{
			            $("#txtKashiraMoji").focus();
				        return false;
			            }
                    }
                }
            }
        }else{
            //頭文字を指定しない場合
            if($("input[name='chkCodeHaniKubun']").attr("checked")){
                //使用コード範囲を指定する場合
                //件数分ループ
                if ($.isArray(ArrOtherxIni_CdHani)){
                    for(var i = 0; i < ArrOtherxIni_CdHani.length; i++){
                        //他仕入先の頭文字_使用コード範囲開始_使用コード範囲終了を"_"で区切り配列に格納
                        xArrWk = ArrOtherxIni_CdHani[i].split("_");
                        xKashiramoji = xArrWk[0];
                        xHaniFrom = xArrWk[1];
                        xHaniTo = xArrWk[2];
                    
                        if(xKashiramoji == ""){
                            //自身と他仕入先の使用コード桁数で大きいほう取得
                            if($("#txtCodeHaniStart").val().length > xHaniFrom.length){
                                xMaxKeta = $("#txtCodeHaniStart").val().length;
                            }else{
                                xMaxKeta = xHaniFrom.length;
                            }

                            //桁数調整
                            xHaniFrom       = "0000000000000" + xHaniFrom;
                            xHaniTo         = "0000000000000" + xHaniTo;
                            xSelfHaniFrom   = "0000000000000" + $("#txtCodeHaniStart").val();
                            xSelfHaniTo     = "0000000000000" + $("#txtCodeHaniStop").val();
                            //文字列最後尾から最大桁数分取得
                            xHaniFrom       = xHaniFrom.slice(xMaxKeta * -1);
                            xHaniTo         = xHaniTo.slice(xMaxKeta * -1);
                            xSelfHaniFrom   = xSelfHaniFrom.slice(xMaxKeta * -1);
                            xSelfHaniTo     = xSelfHaniTo.slice(xMaxKeta * -1);

                            //使用範囲CDが他仕入先の使用範囲と被っていないかチェック
                            if(((xSelfHaniFrom >= xHaniFrom && xSelfHaniFrom <= xHaniTo) || 
                                (xSelfHaniTo >= xHaniFrom && xSelfHaniTo <= xHaniTo)) ||
                                ((xHaniFrom >= xSelfHaniFrom && xHaniFrom <= xSelfHaniTo) || 
                                (xHaniTo >= xSelfHaniFrom && xHaniTo <= xSelfHaniTo))){
                    
			                    if (confirm("同一の使用コード範囲を設定している仕入先が存在しますが、\n更新しますか？")) {
                                    break;				
			                    }else{
			                        $("#txtCodeHaniStart").focus();
				                    return false;
			                    }
			                }
                        }
                    }
                }
            }        
        }
    }
    
    return true;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput_Detail
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 14.6.16 「複数指定」検索時の不具合対応 by 森川
'************************************************************************
%>
function asCheckInput_Detail(){
	//alert('【tmfj30】検索条件の入力チェックを行います。common_t/js_check.jsの共通チェック処理を利用。');
    var xMethod = $("input[name='rdoShiIreSaki']:checked").val();
    var P_CON_ATAI_SITEI = "1";   //値指定
    var P_CON_FUKUSUU_SITEI = "2";    //複数指定
    var P_CON_ZENPO_ICCHI = "3";  //前方一致
    var P_CON_HANI_SITEI = "4";   //範囲指定
    
    var xObj;
    var xObj2;
    
    
	<%'仕入先CD %>

    switch (xMethod) {
        <%'仕入先コード－数値チェック & 桁数(8byte以下)チェック & SQL不正文字チェック %>
        case P_CON_ATAI_SITEI:
        case P_CON_ZENPO_ICCHI:
        case P_CON_HANI_SITEI: 
            $xObj = $("#txtShiIreSakiCode_From");
	        $xObj2 = $("#txtShiIreSakiCode_To");          
            <%'仕入先コードFrom・SQL不正文字チェック %>
            cfValidateSQL_jQueryObj($xObj);
            
            <%'仕入先コードFrom・コードチェック %>
            if (cfValidateIsCode_jQueryObj($xObj,1) == false){
                return false;
            }
            <%'仕入先コードFrom・桁数チェック %>
            if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
                return false;
            }
            if (xMethod == P_CON_HANI_SITEI) {
		        <%'仕入先コードTo・SQL不正文字チェック %>
                cfValidateSQL_jQueryObj($xObj2);
		        <%'仕入先コードTo・コードチェック %>
                if (cfValidateIsCode_jQueryObj($xObj2,1) == false){
                    return false;
                }
                <%'仕入先コードTo・桁数チェック %>
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                    return false;
                }
		        if ($xObj.val() != "" && $xObj2.val() != "") {
			        if ($xObj.val()-0 > $xObj2.val()-0) {
				        alert("コードの範囲指定が誤っています");
				        $xObj.focus();
				        return false;
			        }
		        }
	        } else {
		        $xObj2.val("");
	        }
            
            break;
        case P_CON_FUKUSUU_SITEI:
            $xObj = $("#txtShiIreSakiCode");
	        $xObj2 = $("#hidShiiresakiCodeTemp");
	        <%'チェックを通った値の保存用配列 %>
	        var xCheckedCdArray = new Array();     
            
            <%'SQL不正文字 %>
            cfValidateSQL_jQueryObj($xObj);

            <%'改行ごとに配列化して各要素に対してチェックを行う%>
            var xTempArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
            var xTempValue;
            
            for (var i in xTempArray) {
	            xTempValue = xTempArray[i].trim();
	            if (xTempValue != "") {
	                $xObj2.val(xTempValue);
	                <%'コードチェック %>
                    if (cfValidateIsCode_jQueryObj($xObj2,1) == false){
                        csFocus($xObj);
                        return false;
                    }
	            
	                <%'桁数チェック %>
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                        csFocus($xObj);
                        return false;
                    }
	                
	                //コードチェックを通った値を保存
			        xCheckedCdArray.push($xObj2.val());
	            }
            }
            //件数チェック
	        if (xTempArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
		        alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
		        csFocus($xObj);
		        return false;
	        }
	        //コードチェックを通った値をセット
	        $xObj.val(xCheckedCdArray.join("\n"));
	        $("#txtShiIreSakiCode_To").val("");
	        break;  
            
    }
	
    <%'仕入先名称－文字数チェック(半角３０文字) & SQL不正文字チェック %>
    $xObj = $("#txtSName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
		return false;
	}

    return true;
}

function afLocalValidateHankakuLength(xObj,maxLength) {
	if (!afLocalValidateIsHankaku(xObj)) {
		return false;
	}
	if (xObj.length > maxLength) {
		//alert("半角"+maxLength + "文字以内で入力してください");
		return false;
	}
	return true;
}

function afLocalValidateIsHankaku(xObj) {
	var xValue=xObj;
	var i;
	for(i=0; i<xValue.length; i++) {
		if (cfGetCharactorLength(xValue.charAt(i)) > 1) {
			alert("半角で入力してください");
			return false;
		}
	}
	return true;
}

//機能概要 半角文字数チェック（全角はエラー・文字数超過はエラー）
function afLocalValidateHankakuLength_ById(xId,maxLength) {
	return afLocalValidateHankakuLength($("#"+xId).get()[0],maxLength)
}
function afLocalValidateHankakuLength(xObj,maxLength) {
	if (!afLocalValidateIsHankaku(xObj)) {
		return false;
	}
	if (xObj.value.length > maxLength) {
		//alert("半角"+maxLength + "文字以内で入力してください");
		if(xObj.disabled == false){
			if (cfEqDeviceType(G_CON_DEVICE_ANDROID)){
				//Android無限ループ対応
				setTimeout(function(){$(xObj).focus();}, 600);
			}else{
				$(xObj).focus();
			}
		}
		return false;
	}
	return true;
}

function afLocalConvertToHankaku(xObj) {
	var xValue = xObj;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－：";
	var hankaku = "0123456789.-:";
	
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	return xValue;
}

//共通関数の本画面用に修正(先頭０を除く処理を削除)
function afLocalValidateIsCode_jQueryObj(xObj,xNum) {
	var xValue = $("#"+xObj).val();
	var i=0;
	var xChkNum;
	
	if (typeof(xNum) == "undefined"){
		xChkNum = 1;
	}else{
		xChkNum = xNum;
	}
	//半角全角スペースを削除
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	//NULLはOK
	if (xValue == ""){
		$("#"+xObj).val(xValue);
	}else{
		for (i=0; i<xValue.length; i++) {
			if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
				alert("正しい数値を入力してください");
				$("#"+xObj).focus;
				return false;
			}
		}
		$("#"+xObj).val(xValue);
	}
	return true;
}

// -->
</script>
<%

End Sub
%>
