<!-- SafetyFoodInfoLayer_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub csCreate_SafetyFoodInfoLayer_Html(ByVal vblnSecondLayerFlg, ByVal vDeviceType)
'************************************************************************
'*  関数名      : Sub csCreate_SafetyFoodInfoLayer_Html
'*  機能概要    : 商品情報表示画面のHTMLを作成
'*  引数        : ByVal vblnSecondLayerFlg  : 個別機能レイヤの存在フラグ(IN) 0:無 1:有
'*              : ByVal vDeviceType         : デバイス種別(IN) ※cfGetDeviceTypeWithoutOS()の戻り値
'*  備考        :
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************

'--------------------------------------------------
' 商品情報表示レイヤー
'--------------------------------------------------

%>
<link rel="StyleSheet" type="text/css" href="../../../food/common_t/layer/safetyfoodinfo/SafetyFoodInfoLayer.css">
<div id="idSafetyFoodInfoLayer_Shokuzai" class="PopupWrapper">
    <div class ="clearfix" style="width:95%;">
        <div class="left">
            <span class="Layer_Arrow"></span>
            <span class="Layer_Title"></span>
        </div>
        <div class="right" style="padding-bottom: 10px;">
            <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser">
        </div>
    </div>
    <div class="divLayerFrame">
        <div>
            <span class="Layer_Shokuzai">食材：[<span id="idSafetyFoodInfoLayer_ShokuzaiCD"></span>]<span id="idSafetyFoodInfoLayer_ShokuzaiMeisho"></span></span>
        </div>
        <%If vblnSecondLayerFlg = True Then%>
        <div id="idSafetyFoodInfoLayer_OtherMeisai" style="margin-top: 10px;">
        </div> 
        <div id="idSafetyFoodInfoLayer_OtherMessage" class="BoldRed DispCenter"></div> 
        <%End If %>
	    <div id="idSafetyFoodInfoLayer_ShokuzaiMeisai" style="margin-top: 10px;">
	    </div>
        <div id="idSafetyFoodInfoLayer_ShokuzaiMessage" class="BoldRed DispCenter"></div> 
    </div>
    <input type="hidden" id="hidSafetyFoodInfoLayer_DeviceType" value="<%=vDeviceType %>"/>
</div>

<%
End Sub
%>
