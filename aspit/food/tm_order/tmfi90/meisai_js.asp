<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2  部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

// 登録/更新/削除対象のキー
var xMokutekiCd;
var xMokuteki;
var xKamokuSeigyo;
var xKamoku;
var xTenpoBumonSeigyo;
var xTenpo;
var xBumon;
var xShiyouSeigyo;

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
				
			case "imgInsert":   //  『登録』
			    asjEdit('<%=P_CON_LAYER_MODE_INSERT%>');
				break;
			
			case "imgUpdate":   //  『更新』
			    asjEdit('<%=P_CON_LAYER_MODE_UPDATE%>');
				break;
			
			case "imgDelete":   //  『削除』
			    asjEdit('<%=P_CON_LAYER_MODE_DELETE%>');
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asjSetCd
'*	機能概要    : 振替目的CDを隠し項目にセットする
'*	引数        : vKeyCd      ：キーCD
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function asjSetCd(vKeyCd) {
	$("input[name=hidKeyCd]").val(vKeyCd);
}


<%
'************************************************************************
'*	JS関数名    : asjLayerShow
'*	機能概要    : 設定・追加押下時処理
'*	引数        : vMode(0：追加/1：設定)
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2 部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
%>
function asjLayerShow(vMode) {

 
    //既に登録されている場合
    if (vMode == '<%=P_CON_INSERT_ERROR %>') {
	    var xDataMap = {
		      strLogName            : "<% = apstrLogName %>"
		    , hidMode               : vMode
		    , hidKeyCd              : $("input[name=hidKeyCd]").val()
		    , hidStartDay           : "<%= apstrStartDay %>"
		    , hidMokuteki           : afAjaxSearch_EscapeSJIS(xMokuteki)
		    , hidKamokuSeigyo       : xKamokuSeigyo
		    , hidKamoku             : xKamoku
		    , hidTenpoBumonSeigyo   : xTenpoBumonSeigyo
		    , hidTenpo              : xTenpo
		    , hidBumon              : xBumon 
		    , hidShiyouSeigyo       : xShiyouSeigyo
		    , hidTanaoroshiKbn      : "<%= apintTanaoroshiKbn %>"

	    }
    } else {
	    var xDataMap = {
		      strLogName            : "<% = apstrLogName %>"
		    , hidMode               : vMode
		    , hidKeyCd              : $("input[name=hidKeyCd]").val()
		    , hidStartDay           : "<%= apstrStartDay %>"
		    , hidTanaoroshiKbn      : "<%= apintTanaoroshiKbn %>"

	    }
	}
	
	// ajaxWait画像を表示
	afAjaxWaitShow();
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmfi90/meisai_ajax_showLayer.asp"
		 , xDataMap
         , function(text, status) {asjLayerSearch_CallBack(text, status);}
         
        );
       
}

<%
'************************************************************************
'*	JS関数名    : asjLayerSearch_CallBack
'*	機能概要    : コールバック(レイヤー)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function asjLayerSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				$("#idInsertLayerMeisai").html("");
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				$("#idInsertLayerMeisai").html("");
				afShowMessage("<%= MSG_ERR002%>");
				break;
			default:	// 正常終了
				// 明細Divを表示化
				afShowLayer("idInsertLayer");
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idInsertLayerMeisai").html(text);
		$("#idInsertLayerMeisai").show();
		afShowLayer("idInsertLayer");
		<%End If%>
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();

	
}

<%
'************************************************************************
'*	JS関数名    : asRadSeigyo
'*	機能概要    : ラジオボタンによる項目の活性化・非活性化、切り替え
'*	引数        : radID
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 15.4.2  部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
%>

function asRadSeigyo(radID){
    switch (radID){
        case "rdoTenpoBumon":   //店舗部門制御
            if(	$('input[name="rdoTenpoBumon"]:checked').val()=="2"){
                $("#idTenpoSelector").attr("disabled", true);   //店舗セレクトボックスを非活性化
                $("#idBumonSelector").attr("disabled", true);   //部門セレクトボックスを非活性化
                $("#idTenpoSearch").attr("disabled", true);     //店舗検索を非活性化
 
                $("#idTenpoSelector").val(0);
                
                if ('<%= apintTanaoroshiKbn %>' == '1') {
                //部門単位：空白             
                    $("#idBumonSelector").val(0);
                    
                }else{
                //店舗単位：未設定
                    $("#idBumonSelector").val(-1);
                }
                
            }
            
        else{
            $("#idTenpoSelector").attr("disabled", false);  //店舗セレクトボックスを活性化
            $("#idBumonSelector").attr("disabled", false);  //部門セレクトボックスを活性化
            $("#idTenpoSearch").attr("disabled", false);    //店舗検索を活性化
        }
            break;
    }                     
}

<%
'************************************************************************
'*	JS関数名    : asjEdit
'*	機能概要    : 更新処理
'*	引数        : vMode(0：登録/1：更新/ 2:削除)
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function asjEdit(vMode) {
	
	// 入力ﾁｪｯｸ
	if(!asjInputChk(vMode)){
		return false;
	}


	switch (vMode) {
	case '<%=P_CON_LAYER_MODE_INSERT%>':
       
		//登録してよろしいですか？
		if (confirm(MSG_COMF002) == false){
			return false;
		}
		
        // 設定値をセット	
        xMokutekiCd         = $("#idMokutekiCd").val();
        xMokuteki           = $("#idMokuteki").val();
        xKamokuSeigyo       = $("input[name='rdoKamoku']:checked").val();
        xKamoku             = $("#idKamokuSelector option:selected").val();
        xTenpoBumonSeigyo   = $("input[name='rdoTenpoBumon']:checked").val();
        xTenpo              = $("#idTenpoSelector option:selected").val();
        xBumon              = $("#idBumonSelector option:selected").val();
        xShiyouSeigyo       = $("input[name='rdoShiyou']:checked").val();
        
		break;
		
	case '<%=P_CON_LAYER_MODE_UPDATE%>':
		//更新してよろしいですか？？
		if (confirm(MSG_COMF003) == false){
			return false;
		}
		
		// 設定値をセット
		xMokutekiCd         = $("input[name=hidMokutekiCD]").val();
        xMokuteki           = $("#idMokuteki").val();
        xKamokuSeigyo       = $("input[name='rdoKamoku']:checked").val();
        xKamoku             = $("#idKamokuSelector option:selected").val();
        xTenpoBumonSeigyo   = $("input[name='rdoTenpoBumon']:checked").val();
        xTenpo              = $("#idTenpoSelector option:selected").val();
        xBumon              = $("#idBumonSelector option:selected").val();
        xShiyouSeigyo       = $("input[name='rdoShiyou']:checked").val();
       
		break;
		
	case '<%=P_CON_LAYER_MODE_DELETE%>':
		//削除してよろしいですか？？
		if (confirm(MSG_COMF004) == false){
			return false;
		}

		// 設定値をセット
		xMokutekiCd       = $("input[name=hidMokutekiCD]").val();
		xMokuteki         = "0";
		xKamokuSeigyo     = "0";
		xKamoku           = "0";
		xTenpoBumonSeigyo = "0";
		xTenpo            = "0";
		xBumon            = "0";
		xShiyouSeigyo     = "0";
		break;
	default:
	}
	
	// ﾁｪｯｸOK･･･更新処理実行
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	$("#idInsertLayerMeisai").load
		(  "../tmfi90/meisai_ajax_edit.asp"
		 , {  strLogName            : "<% = apstrLogName %>"
		    , hidKeyCd              : $("input[name=hidKeyCd]").val()
		    , hidMokutekiCd         : xMokutekiCd
		    , hidMokuteki           : afAjaxSearch_EscapeSJIS(xMokuteki)
		    , hidKamokuSeigyo       : xKamokuSeigyo
		    , hidKamoku             : xKamoku
		    , hidTenpoBumonSeigyo   : xTenpoBumonSeigyo
		    , hidTenpo              : xTenpo
		    , hidBumon              : xBumon 
		    , hidShiyouSeigyo       : xShiyouSeigyo
		    , hidMode               : vMode
		   }
         , function(text, status) {asjEdit_CallBack(text, status, vMode);}
        );
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asjEdit_CallBack
'*	機能概要    : コールバック(レイヤー)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function asjEdit_CallBack(text, status, vMode) {
var xMessage;
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
	    // 新規登録する振替目的CDが登録済み
	    if (text == 'insert_err') {
		    xMessage = '<%= MSG_ERR042 %>';
		    xMessage = xMessage.replace("{0}", "振替目的");
		    xMessage = xMessage.replace("{1}", xMokutekiCd);
		    asjSetCd(xMokutekiCd);
		    asjLayerShow('<%=P_CON_INSERT_ERROR %>');
	    } else {
		    switch (text) {
			    case 'err':	// エラー
				    xMessage = '<%= MSG_ERR001%>';
				    //フォームリロード
			        $("#hidMessage").val(xMessage);
			        frmReload.submit();
				    break;
		        case 'update_err':	// 更新する振替目的CDが存在しない
				    xMessage = '<%= MSG_ERR002%>';
				    //フォームリロード
			        $("#hidMessage").val(xMessage);
			        frmReload.submit();
				    break;
			    case 'data_none':	// 削除する振替目的CDが存在しない
				    xMessage = '<%= MSG_ERR002%>';
				    //フォームリロード
			        $("#hidMessage").val(xMessage);
			        frmReload.submit();
				    break;
			    case 'insert_err':	// 新規登録する振替目的CDが登録済み
				    break;
    				
			    default:	// 正常終了

				    switch (vMode) {
					    case '<%=P_CON_LAYER_MODE_INSERT%>':
						    xMessage = '<%=MSG_INF001%>';
						    break;
					    case '<%=P_CON_LAYER_MODE_UPDATE%>':
						    xMessage = '<%=MSG_INF003%>';
						    break;
					    case '<%=P_CON_LAYER_MODE_DELETE%>':
						    xMessage = '<%=MSG_INF002%>';
						    break;
					    default:
				        break;
				    }
			    //フォームリロード
			    $("#hidMessage").val(xMessage);
			    frmReload.submit();
    			
		    }
            // レイヤーを閉じる
            $(".PopupCloser").click();
		}

	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idInsertLayer").html(text);
		$("#idInsertLayer").show();
		afShowLayer("idInsertLayer");
		<%End If%>
	}


	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asjInputChk
'*	機能概要    : 更新処理
'*	引数        : vMode(0：登録/1：更新)
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>

function asjInputChk(vMode) {
  
    switch (vMode) {
	case '<%= P_CON_LAYER_MODE_INSERT %>':
        //ブランクチェック
        if (!cfValidateIsBlank_ById("idMokutekiCd", '振替目的CD')){ return false; }
        
        //コードチェック(数字のみ許可)、値チェック(1以上の数字)
        if (!cfValidateIsCode_ById("idMokutekiCd", '1')){ return false; }
    	break;
    		
    case '<%= P_CON_LAYER_MODE_UPDATE %>':
		break;
	
	case '<%= P_CON_LAYER_MODE_DELETE %>':
	    return true;
	    break;
	}
	
	//振替目的桁数チェック(半角50文字まで、全角25文字まで）
    if (!cfValidateZenkakuLength_ById("idMokuteki", '50')){ return false; }
    
	//ブランクチェック
    if (!cfValidateIsBlank_ById("idMokuteki", '振替目的')){ return false; }

    //必須入力チェック
    //振替先店舗部門制御（入力有り（固定））の場合
    if(	$('input[name="rdoTenpoBumon"]:checked').val()==('<%= P_CON_RDO_TENPOBUMON_KOTEI%>')){
        //振替先店舗は必須
        if ($("#idTenpoSelector").val() == 0) {
	        alert(cfReplaceMessage(MSG_ERR001_1, '振替先店舗'));
	        $("#idTenpoSelector").focus();
	        return false;
        }

        //振替先部門も必須（部門単位の場合のみ）
        //※ただし、選択店舗に部門が存在しない場合は、空白はOKとする
        if ($('#idBumonSelector').children().length > 1) {
            if ($("#idBumonSelector").val() == 0) {
	            alert(cfReplaceMessage(MSG_ERR001_1, '振替先部門'));
	            $("#idBumonSelector").focus();
	            return false;
            }       
        }
    }
    
    //振替先店舗が選択なしで、振替先部門が選択済みの場合
    if ($("#idTenpoSelector").val() == 0) {
        if (($("#idBumonSelector").val() != -1) && ($("#idBumonSelector").val() != 0)) {
            alert("振替先店舗が「選択無し」の場合、部門の選択はできません。");
            $("#idBumonSelector").focus();
            return false;           
        }
    }

	return true;
}
// -->
</script>
<%
End Sub
%>
