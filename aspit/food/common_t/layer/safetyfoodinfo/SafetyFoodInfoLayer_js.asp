<!-- SafetyFoodInfoLayer_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  モジュール名    : SafetyFoodInfoLayer_js.asp
'*  機能概要        : 商品表示レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.8.29 新規作成 by 末永
'************************************************************************

Sub csIncludeSafetyFoodInfoLayer(ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeSafetyFoodInfoLayer() 
'*  機能概要    : 商品表示レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************

%>

<script type="text/javascript">
<!--
    var SafetyFoodInfoLayer_WinImage
    $(function() {
        if ($("#hidSafetyFoodInfoLayer_DeviceType").val() == <% =G_CON_DEVICE_SMARTPHONE%>) {
            $("#idSafetyFoodInfoLayer_Shokuzai").width('auto');
        }
        //画像押下時
        $("#idSafetyFoodInfoLayer_Image").click(function() {
            var target
            var option

	        if (SafetyFoodInfoLayer_WinImage != null){
	            if (SafetyFoodInfoLayer_WinImage.closed){
	            }else{
		            SafetyFoodInfoLayer_WinImage.close();
	            }
            }
            target = 'image';

	        option = option + 'menubar=no'     //メニューバー
	        option = option + ',toolbar=no'     //ツールバー
	        option = option + ',scrollbars=yes' //スクロールバー
	        option = option + ',resizable=yes'  //リサイズ
	        option = option + ',status=no'      //ステータスバー
	        option = option + ',location=no'    //アドレスバー

            SafetyFoodInfoLayer_WinImage = window.open("", target,option);
          
            // formを生成
            var form = document.createElement("form");
            form.action = $("#hidSafetyFoodInfoLayer_ImgSrc").val();
            form.target = target;
            form.method = 'post';

            // formをbodyに追加して、サブミットする。その後、formを削除
            var body = document.getElementsByTagName("body")[0];
            body.appendChild(form);
            form.submit();
            body.removeChild(form);
        });
    })
<%
'************************************************************************
'*	JS関数名    : csOpenSafetyFoodInfoLayer
'*	機能概要    : 商品情報表示レイヤ展開(ajax)
'*	引数        : vintKigyoCd           : 企業CD
'*              : vintTenpoCd           : 店舗CD
'*              : vintTenpoKbn          : 店舗区分
'*              : vintFcKbn             : 店舗FC区分
'*              : vstrShokuzaiCd        : 食材CD
'*              : vstrShokuzaiMeisho    : 食材名称
'*              : vintShiiresakiCd      : 業者CD
'*              : vstrGyoshaShokuzaiCd  : 業者食材CD
'*              : vOtherUrl             : 個別機能レイヤURL
'*              : vDataMap              : 個別機能レイヤ引継変数
'*	備考        : 無し
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************
%>

var apSafetyFoodInfoLayer_DisplayFlag
function csOpenSafetyFoodInfoLayer(vintKigyoCd, vintTenpoCd, vintTenpoKbn, vintFcKbn, vstrShokuzaiCd, vstrShokuzaiMeisho,
                                vintShiiresakiCd, vstrGyoshaShokuzaiCd, vOtherUrl, vDataMap) {
	// 明細Divをクリア
	$("#idSafetyFoodInfoLayer_OtherMeisai").html("");
	$("#idSafetyFoodInfoLayer_ShokuzaiMeisai").html("");
    $("#idSafetyFoodInfoLayer_OtherMessage").html("");
	$("#idSafetyFoodInfoLayer_ShokuzaiMessage").html("");	
	$("#idSafetyFoodInfoLayer_Shokuzai").hide();
	//食材コードをセット
    $("#idSafetyFoodInfoLayer_ShokuzaiCD").text(vstrShokuzaiCd);
    //食材名称をセット
    $("#idSafetyFoodInfoLayer_ShokuzaiMeisho").text(vstrShokuzaiMeisho);
    apSafetyFoodInfoLayer_DisplayFlag= false; 
	var xDataMap = {
		  intKigyoCD                    : vintKigyoCd
		, intTenpoCD                    : vintTenpoCd
		, lngShiiresakiCD               : vintShiiresakiCd
		, strGyoshaShokuzaiCD           : vstrGyoshaShokuzaiCd
		, intFcKbn                      : vintFcKbn 
		, intTenpoKbn                   : vintTenpoKbn
	}

	if (vOtherUrl != "") {
	    if ($("#idSafetyFoodInfoLayer_OtherMeisai").size() > 0) {
	        $("#idSafetyFoodInfoLayer_OtherMeisai").load
		        (  vOtherUrl 
		          , vDataMap
		          , function(text, status) {csOpenOtherInfo_Callback(text, status);}
		        );
		}
	} else {
	    apSafetyFoodInfoLayer_DisplayFlag = true;
	}
	$("#idSafetyFoodInfoLayer_ShokuzaiMeisai").load
		(  "../../../food/common_t/layer/safetyfoodinfo/SafetyFoodInfoLayer_ajax.asp"
		  , xDataMap
		  , function(text, status) {csOpenSafetyFoodInfoLayer_Callback(text, status);}
		);
}
function csOpenOtherInfo_Callback(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status != "success") {
		// ajaxエラー
		$("#idSafetyFoodInfoLayer_OtherMessage").html("<%= MSG_ERR001%>");
		<%If vblnDebugMode Then %>
		    $("#idSafetyFoodInfoLayer_OtherMessage").append(text);
		<%End If %>
	}
	if (apSafetyFoodInfoLayer_DisplayFlag == true) {
        // レイヤーを表示
        if ($("#hidSafetyFoodInfoLayer_DeviceType").val() != <% =G_CON_DEVICE_SMARTPHONE%>) {
            cfOpenPopup("idSafetyFoodInfoLayer_Shokuzai", (document.documentElement.scrollTop || document.body.scrollTop) + 50, document.body.scrollLeft + 30);
        } else {
            cfOpenPopup("idSafetyFoodInfoLayer_Shokuzai", (document.documentElement.scrollTop || document.body.scrollTop), 0);    
        }	
	    // ajaxWait画面非表示化
	    afAjaxWaitHide();    
    }
	apSafetyFoodInfoLayer_DisplayFlag = true;
}
function csOpenSafetyFoodInfoLayer_Callback(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status != "success") {
		$("#idSafetyFoodInfoLayer_ShokuzaiMessage").html("<%= MSG_ERR001%>");		
	    <%If vblnDebugMode Then %>
	        $("#idSafetyFoodInfoLayer_ShokuzaiMessage").append(text);
	    <%End If %>   
	}
	if (apSafetyFoodInfoLayer_DisplayFlag == true) {
        // レイヤーを表示
        if ($("#hidSafetyFoodInfoLayer_DeviceType").val() != <% =G_CON_DEVICE_SMARTPHONE%>) {
            cfOpenPopup("idSafetyFoodInfoLayer_Shokuzai", (document.documentElement.scrollTop || document.body.scrollTop) + 50, document.body.scrollLeft + 30);
        } else {
            cfOpenPopup("idSafetyFoodInfoLayer_Shokuzai", (document.documentElement.scrollTop || document.body.scrollTop), 0);        
        }	
	    // ajaxWait画面非表示化
	    afAjaxWaitHide();
    }
	apSafetyFoodInfoLayer_DisplayFlag = true;
}

// -->
</script>
<%
End Sub
%>
