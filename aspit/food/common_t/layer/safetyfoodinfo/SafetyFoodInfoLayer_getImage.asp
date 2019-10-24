<%@ Language=VBScript %>
<% Option Explicit 

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->

<%
'************************************************************************
'*  ファイル名  : SafetyFoodInfo_getImage.asp
'*  機能概要    : 画像表示
'*  備考        : reqValue：以下をカンマ区切り
'*              : FDB登録区分
'*              : 業者CD
'*              : 企業CD
'*              : メーカーコード
'*              : メーカープライベートコード
'*              : 共通商品コード
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xTempImage
    Const xblnConst_DebugMode = False
    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    Response.Expires = 0
    Response.Buffer = True
    Response.Clear
    Response.ContentType = "image/jpeg"

	'DB接続
	If Not cfConnectDatabase Then
        Response.End
    End If

    Dim xValue
    xValue = Split(Request("reqValue"),",")

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      G.画像ファイル "
    xSql = xSql & "FROM "
    Select Case CInt(xValue(0))
    Case 0
        xSql = xSql & "    M_FDB画像情報_企業 AS G  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    G.企業CD = ? "
        Call xParameterList.AddNumeric(xValue(2), 8, 0) '企業CD
    Case 1,2
        xSql = xSql & "    M_FDB画像情報 AS G  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    G.業者CD = ? "
        Call xParameterList.AddNumeric(xValue(1), 8, 0) '業者CD
    End Select
    xSql = xSql & "    AND G.ﾒｰｶｰｺｰﾄﾞ = ? "
    xSql = xSql & "    AND G.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = ? "
    xSql = xSql & "    AND G.共通商品ｺｰﾄﾞ = ? "
    xSql = xSql & "    AND G.画像区分 = 'G01' "

    Call xParameterList.AddVarchar(xValue(3), 9)    'メーカーコード
    Call xParameterList.AddVarchar(xValue(4), 13)   'メーカープライベートコード
    Call xParameterList.AddVarchar(xValue(5), 13)   '共通商品コード

    Select Case cfGetSearchData_Param(xSql,xParameterList,xTempImage,"SafetyFoodInfoLayer_getImage.asp", Session("PROCID"), xblnConst_DebugMode)
	Case SQL_SUCCESS
        Response.BinaryWrite xTempImage
    End Select

	'データベース切断
	call cfCloseDatabase	

    Response.End
%>