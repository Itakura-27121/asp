<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤ
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************

    Dim apstrLogName
    Dim apstrDateTime

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If



    Set apRequestDataMap = New RequestDataMap
    apstrLogName = apRequestDataMap.GetStr("strLogName")
    apstrDateTime = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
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
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    'レイヤ内HTMLを作成
%>

    <iframe src="../tmfd90/upload_iframe.asp?strLogName=<%=apstrLogName%>&strDateTime=<%=apstrDateTime%>" 
        name="ifra_Upload" scrolling="no" frameborder="0" width="100%" height="300px" marginheight="0" marginwidth="0" framespacing="0">
    </iframe>

<%

End Sub
%>
