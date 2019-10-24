<!-- transmit_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_TransmitLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_TransmitLayer() 
'*  機能概要    : 送信先指定レイヤーのJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>


$(function(){
    //送信先変更時の処理
    $("#selTransmitMethod").change(function(){
        asOnchangeSoushinMethod(this.value);
    });
    
    //送信先の初期表示
    asOnchangeSoushinMethod("<%=apintSoushinMethodKubun %>");

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>



<%
'************************************************************************
'*	JS関数名    : asOnchangeSoushinMethod
'*	機能概要    : 送信方法変更時の処理
'*	引数        : 1:FAX選択時　1以外:MAIL選択時
'*	備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asOnchangeSoushinMethod(vFlg) {
	if (vFlg == "<%=P_CON_SOUSHIN_METHOD_KUBUN_FAX %>"){
	    //FAX選択時の表示
	    $("#strTransmitLayer_Soushinsaki").val($("#strTransmitLayer_FaxNumber").val());
	    $("#idTransmitLayer_InputExample").text("999-9999-9999")
	   
    }else{
        //MAIL選択時の表示
        $("#strTransmitLayer_Soushinsaki").val($("#strTransmitLayer_MailAddress").val());
	    $("#idTransmitLayer_InputExample").text("****@****.co.jp")
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_TransmitLayer
'*  機能概要    : 送信先指定レイヤー入力内容を検証する
'*	引数        : vSoushinName   : 送信先区分(IN)
'*              : vDenpyoNumber  : 伝票番号(IN)
'*              : vIndex         : 明細インデックス(IN)(受注確定書一括送信時に使用)
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function afValidateInput_TransmitLayer(vSoushinName, vDenpyoNumber, vIndex){
    var xValue = $("#strTransmitLayer_Soushinsaki").val();
    var xstrMethod;     <%'送信方法名 %>
    
    //必須チェック
    if (!cfValidateIsBlank_ById("strTransmitLayer_Soushinsaki","送信先")){
        return false;
    }
    //妥当性チェック
    if ($("#selTransmitMethod").val() == "<%=P_CON_SOUSHIN_METHOD_KUBUN_FAX %>"){
        //--*FAXの場合
        <%'桁チェック・13桁以内 %>
        if(!cfValidateHankakuLength_ById("strTransmitLayer_Soushinsaki",13)){
            return false;
        }
        <%'不正文字チェック・数字と"-"のみ可 %>
        
        for (i=0; i<xValue.length; i++){
		    if ("0123456789-".indexOf(xValue.charAt(i),0) < 0){
			    alert("不正な文字が使用されています");
			    csFocus($("#strTransmitLayer_Soushinsaki"));
			    return false;
		    }
	    }
        xstrMethod = "FAX";
    }else{
        //--*MAILの場合
        <%'"@"の前後に英数文字が存在すること %>
        if(!xValue.match(/.+@.+\..+/i)){  	
		    alert("送信先が不正です。もう一度確認して下さい。");
		    return false;
	    }
        xstrMethod = "MAIL";
    }
    
    //送信確認
    if (!afConfirm_Transmit(vDenpyoNumber, vSoushinName, xstrMethod, xValue, vIndex)) {
        return false;
    }
    
    
    return true;
}

// -->
</script>
<%
End Sub
%>
