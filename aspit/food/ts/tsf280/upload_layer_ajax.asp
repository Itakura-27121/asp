<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf280/default_const.asp"-->
<!--#INCLUDE FILE="../tsf280/default_dim.asp"-->

<%
'************************************************************************
'*  ファイル名  : upload_layer_ajax.asp
'*  機能概要    : アップロードレイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	'■変数宣言
	'なし
	
	'POSTされた値を取得
	agstrLogName     = cfRequestToCStr("strLogName")
	aplngResultCode  = G_CON_RESULT_CODE_SUCCESSFUL

    Call csMonitorLog("upload_layer_ajax.asp", "upload_layer_ajax:START")
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If



    Response.Clear()
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        'インラインフレーム内HTMLを作成
        Call asCreateHtml()
    Else
        If aplngResultCode = G_CON_RESULT_CODE_NG Then
    		Call asCreateMessageHtml(MSG_ERR057)    
        Else
            Call asCreateMessageHtml(MSG_ERR001)    
        End If
    End If

    Call csMonitorLog("upload_layer_ajax.asp", "upload_layer_ajax:END" & vbCrLf)

Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

    '注意メッセージの表示判定
    If Not afCheckMessageDisp Then
        Exit Sub
    End If

    If apblnUploadMessageFlg Then
        If Not afExistPattern Then
            Exit Sub
        End If
    End If

End Sub

	

Function afCheckMessageDisp()
'************************************************************************
'*  関数名      : Function afCheckMessageDisp
'*  機能概要    : メッセージ表示チェック処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

    Dim xSql 
    Dim xParameterList
    Dim xDBResult

    afCheckMessageDisp = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT 企業CD FROM M_仕入ﾃﾞｰﾀUL_ﾒｯｾｰｼﾞ非表示設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND ﾕｰｻﾞID = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 8, 0)	    '店舗CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) 	    'ﾕｰｻﾞID:Varchar(8)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckMessageDisp(upload_layeriframe_Form.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnUploadMessageFlg = False
    Case SQL_DATA_NONE
        apblnUploadMessageFlg = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
    End Select

    afCheckMessageDisp = True

End Function


Function afExistPattern()
'************************************************************************
'*  関数名      : Function afExistPattern
'*  機能概要    : パターン設定存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

    Dim xSql 
    Dim xParameterList
    Dim xDBResult

    afExistPattern = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT 企業CD FROM M_仕入ﾃﾞｰﾀULﾊﾟﾀｰﾝ WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afExistPattern(upload_layeriframe_Form.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnUploadMessageFlg = False
    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Exit Function
    End Select

    afExistPattern = True

End Function


Sub asCreateHtml()
'************************************************************************
'*  関数名      : Function asCreateHtml
'*  機能概要    : インラインフレーム表示処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************

%>
<iframe src="upload_layeriframe_Form.asp?strLogName=<% = agstrLogName %>&blnMessageFlg=<% cwStr(apblnUploadMessageFlg) %>" name="uploadForm" scrolling="no" frameborder="0" width="100%" height="100px" marginheight="0" marginwidth="0" framespacing="0"></iframe>
<%
End Sub 

Sub asCreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateMessageHtml()
'*  機能概要    : メッセージ表示HTMLを作成する
'*  引数        : ByVal vMessage : メッセージ
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
'レイヤ内HTMLを作成
Response.Clear()
%>
<table width="100%" height="70%">
<tr>
	<td class="forMessage cell_center">
		<%
		Response.Write(vMessage)
		%>
	</td>
</tr>
</table>
<%
End Sub
%>