<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 共通ののJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>

<script type="text/javascript">
<!--
var P_CON_UL = 0;//ダウンロード
var P_CON_DL = 1;//アップロード
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
    $("img.img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdJoken":	<%'『条件設定』（コマンド） '%>
				<%'処理モードをセット ' %>
				document.frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_MEISAI%>";
				document.frmReload.submit();
				break;

		    case "imgCmdDownload":	<%'『ダウンロード』（コマンド） '%>
				<%'出力項目選択レイヤ表示 '%>
		        if (asCheckSearchConfig(P_CON_DL)) {
		            csSetCookie("rdoTani",$("input[name=rdoTani]:checked").val());
		            frmConfig.submit();
                }
			    break;
                
		    case "imgCmdUpload":	<%'『アップロード』（コマンド） '%>
				<%'アップロードレイヤ表示 '%>

		        if (asCheckSearchConfig(P_CON_UL)) {
		            csSetCookie("rdoTani",$("input[name=rdoTani]:checked").val());
		            asOpenPopupUploadLayer();
		        }
		        break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	// コマンド部の横幅調整
	csSetCommandWidth();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%
'************************************************************************
'*	Javascript関数名: asCheckSearchConfig
'*	機能概要		: セレクトボックスの入力チェック
'*	引数			: vLoadFlg:処理フラグ(0:アップロード/1:ダウンロード)
'*	備考			:
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asCheckSearchConfig(vLoadFlg) {
    var $xFromY = $("#dateTargetDateFrom_Y");
    var $xFromM = $("#dateTargetDateFrom_M");
    var $xFromD = $("#dateTargetDateFrom_D");
    var $xObj;

    //ダウンロード時のみチェック
	if (vLoadFlg == P_CON_DL) {

	    //ソート順の数値チェック
	    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {

	        $xObj = $("#txtTenpoCd");
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 1, 0)) {
	            return false;
	        }
	        $xObj = $("#txtMenuBumonCd");
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 1, 0)) {
	            return false;
	        }
	        $xObj = $("#txtMenuCd");
	        if (!cfValidateIsNumeric2_jQueryObj($xObj, 1, 0)) {
	            return false;
	        }
	    }

	    //対象日チェック
	    if ($("input[name=rdoTaishoData]:checked").val()=="<%= P_CON_TAISHO_MENU%>") {
	        if (($xFromY.val() == "" && $xFromM.val() == "NOSELECT" && $xFromD.val() == "NOSELECT") != true) {
	            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
	                return false;
	            }
	        }
	    }

	    if ($("input[name=rdoFileType]:checked").val()=="<%= P_CON_FILETYPE_CSV%>") {
	        if ($("input[name=rdoTenpoInfo]:checked").val()=="<%= P_CON_TENPO_INFO_ARI%>") {
	            alert("アップロードのフォーマットと異なります\nアップロードの際は不要な項目は削除してください");
	        }
	    }

	    <% If apintFcMode = G_CON_FC_MODE_SEE Then %>
	        $("#hidKigyoSelect").val($("#idKigyoSelector option:selected").text());
	        asSetSelectNameList("selTenpo","hidTenpoSelect","店舗");
	    <% Else %>
            if ($("input[name=rdoTani]:checked").val()!="<%= P_CON_TANI_GYOTAI%>") {
                asSetSelectNameList("selTenpo","hidTenpoSelect","店舗");
            }

            asSetSelectNameList("selGyotai","hidGyotaiSelect","業態");
        <% End If %>
	    
	}

	return true;
		
}
<%'
'************************************************************************
'*  JS関数名    : asSetSelectNameList
'*  機能概要    : セレクトボックス内テキスト取得処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asSetSelectNameList(vSelList,vSelValue, vSelName) {

    var xSelectIdList;
    var xCount;
    var xArrayCd;
    var xIdx;
    var xObj;

    xSelectIdList = $("select[name=" + vSelList + "]").val();

    if (xSelectIdList == null) {
        //未選択時

        $("#" + vSelValue).val("指定なし");

        //選択なしの場合は、全件分取得
        if (vSelList == "selGyotai") {
            xObj = jQuery('#idGyotaiSelector').children();

            for( var xIdx=0; xIdx<xObj.length; xIdx++ ){
                if (xIdx == 0) {
                    xArrayCd = xObj.eq(xIdx).val();
                }else{
                    xArrayCd = xArrayCd + ',' + xObj.eq(xIdx).val(); 
                }
            }

            if (vSelList == "selGyotai") {
                $("#hidSelectedGyotaiCd").val(xArrayCd);
            }
        }

    }else{
        //選択時

        $("#" + vSelValue).val($("select[name=" + vSelList +"] [value='" + xSelectIdList[0] + "']").text());
        if (xSelectIdList.length > 1) {
            xCount = xSelectIdList.length - 1;
            $("#" + vSelValue).val($("#" + vSelValue).val() + "　他" + xCount + vSelName);
        }

        if (vSelList == "selGyotai") {
            $("#hidSelectedGyotaiCd").val(xSelectIdList);
        }
    }

}

-->
</script>
<%
End Sub
%>