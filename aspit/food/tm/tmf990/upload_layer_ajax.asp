<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf990/const.asp"-->
<!--#INCLUDE FILE="../tmf990/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤ
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim apGyotaiCD
Dim apTenpoCD
Dim apRequestDataMap
Dim apTani
Dim apTaisho
Dim apKigyoCd
Dim apKitenDay


	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If



    Set apRequestDataMap = New RequestDataMap
    apTani          = apRequestDataMap.GetLng("rdoTani",P_CON_TANI_TENPO)
    apTaisho        = apRequestDataMap.GetLng("rdoTaishoData",1)
    apGyotaiCD      = apRequestDataMap.GetStr("idGyotaiSelector")
    apTenpoCD       = apRequestDataMap.GetStr("idTenpoSelector")
    apKigyoCd       = apRequestDataMap.GetLng("idKigyoSelector",0)
    apKitenDay       = apRequestDataMap.GetStr("hidKitenDay")

	Response.Clear()

    'Html出力
    Call asCreateHtml_Upload_layer()

    Set apRequestDataMap = Nothing

	

Sub asCreateHtml_Upload_layer()
'************************************************************************
'*  関数名      : asCreateHtml_Upload_layer
'*  機能概要    : Html出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
    'レイヤ内HTMLを作成
%>

    <iframe src="../tmf990/upload_iframe.asp?strLogName=<%=apstrLogName%>&lngTani=<%=apTani%>&lngTaisho=<%=apTaisho%>&lngKigyoCd=<%=apKigyoCd%>&strGyotaiCd=<%=apGyotaiCD%>&strTenpoCd=<%=apTenpoCD%>&strKitenDay=<%=apKitenDay%>" 
        name="ifra_Upload" scrolling="no" frameborder="0" width="100%" height="300px" marginheight="0" marginwidth="0" framespacing="0">
    </iframe>

<%

End Sub
%>
