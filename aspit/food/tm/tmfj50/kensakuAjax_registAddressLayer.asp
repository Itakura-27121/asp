<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registAddressLayer.asp
'*  機能概要    : メールアドレス新規・追加登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress_Insert")
	apstrJushinConfigName		= apRequestDataMap.GetStr("strJushinConfigName_Insert")
	aplngMailAddressID			= apRequestDataMap.GetLng("lngMailAddressID_Insert",0)
	apstrWorkCreateDate			= cfFormatDateYMD(Now)
	apintMailAddressUpdateKbn	= apRequestDataMap.GetInt("intInsertMode",0)
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_registLayer()
    Set apRequestDataMap = Nothing
    
Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------
    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        apintResultCode = G_CON_RESULT_CODE_NG
    End If
    
End Sub

Sub asCreateJSON_registLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_registLayer()
'*  機能概要    : メールアドレス登録レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
If apintMailAddressUpdateKbn = 0 Then
%>
{
 "intResultCode"        : <% cwStr(apintResultCode) %>
,"strMailAddress"		: ""
,"strJushinConfigName"	: ""
,"lngMailAddressID"		: ""
}
<%
Else
%>
{
 "intResultCode"        : <% cwStr(apintResultCode) %>
,"strMailAddress"		: "<% cwStr(apstrMailAddress) %>"
,"strJushinConfigName"	: "<% cwStr(apstrJushinConfigName) %>"
,"lngMailAddressID"		: "<% cwStr(aplngMailAddressID) %>"
}
<%
End If

End Sub
%>
