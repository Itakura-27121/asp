<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.14 -->
<%
Response.Charset = "utf-8"
'************************************************************************
'*  ファイル名  : to_php.asp
'*  機能概要    : 文字コード変換用１
'*  備考        : POSTデータをDBに格納する
'*  更新履歴    : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../food/common_t/include_core.asp"-->
<%
Dim apstrWorkCreateDate         'ワーク作成日時
    apstrWorkCreateDate = cfFormatDateTime(Now)

Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    'セッションの値設定
    Call cfSessionSet
    
    'セッションチェック
    If Not cfSessionChk Then
        Exit Sub
    End If
    
    Call asInsertFormData()
    
    Call asCreateHtml()
End Sub

Sub asInsertFormData()
'************************************************************************
'*  関数名      : Sub asInsertFormData() 
'*  機能概要    : [WZ_KEY_VALUE]への登録処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xKey
    Dim xValue
    
    If Not cfConnectDatabase() Then
        Exit Sub
    End If
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "INSERT INTO [WZ_KEY_VALUE] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[Key]"
    xSql = xSql & ",[Value]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?" '<作成日時, nvarchar(19),>
    xSql = xSql & ",?" '<AspitID, nvarchar(60),>
    xSql = xSql & ",?" '<Key, nvarchar(20),>
    xSql = xSql & ",?" '<Value, nvarchar(100),>
    xSql = xSql & ")"
    
    For Each xKey In Request.Form
        xValue = Request.Form(xKey)
        
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:nvarchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID :nvarchar(60)
        Call xParameterList.AddVarchar(xKey, 20)                'Key     :nvarchar(20)
        Call xParameterList.AddVarchar(xValue, 100)             'Value   :nvarchar(100)
        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "asInsertFormData(form_to_utf8_in.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            Exit For
        End Select
        xParameterList.Clear()
    Next
    Set xParameterList = Nothing
    Call cfCloseDatabase
End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml() 
'*  機能概要    : HTML出力処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 22.1.14  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8"/>
    <meta http-equiv="Content-Style-Type" content="text/css; charset=utf-8"/>
    <meta http-equiv="Pragma" content="no-cache"/>
    <meta http-equiv="Cache-Control" content="no-cache"/>
    <meta http-equiv="Expires" content="0"/>
    <title> </title>
    <style>
        #layerLoadingWaitBackground {
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            background-color: black;
            opacity: 0.4;
            z-index: 900;
            display: block;
        }
    </style>
</head>
<body>
<form id="formTo" method="post" action="<%= LOAD_MAPPATH_2 %>/food/api/from-asp">
    <input type="hidden" name="createDateTime" value="<%=apstrWorkCreateDate%>">
</form>
<div id="layerLoadingWaitBackground"></div>
<script>
    history.forward();
    window.onload = function() {
        document.getElementById("formTo").submit();
    }
</script>
</body>
</html>
<%
End Sub
%>
