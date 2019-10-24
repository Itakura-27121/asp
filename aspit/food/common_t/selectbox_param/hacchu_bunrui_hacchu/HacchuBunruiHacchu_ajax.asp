<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->
<%
'************************************************************************
'*  モジュール名: HacchuBunruiHacchu_ajax.asp
'*  機能概要    : 発注用発注分類セレクトボックスの中身を変更する
'*  備考        : ★★★★★★★★★★★★★★★★★★★★★★★★
'*              : ★  この発注分類はselectbox_param/shiiresaki  ★
'*              : ★  とは連動出来ないので注意！！              ★
'*              : ★★★★★★★★★★★★★★★★★★★★★★★★
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 13.12. 1 OB制御区分を出力するモードを追加 by 田坂
'*              : Rev 14. 1.30 全体的に改修 by 田坂
'*              : Rev 14. 6.10 発注分類規定値優先フラグ追加 by 安田
'*              : Rev 16.11.25 [H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定） by 吉村
'*              : Rev 16.12.2  発注分類規定値優先フラグを廃止(このasp上では単に0固定とする) by 吉村
'*              : Rev 16.12.14 「(ID名)_InitValue_Second」を追加 by 吉村
'*              : Rev 16.02.07 No.16_084 発注分類初期値の優先順位変更(初期処理のためSetValueよりも仕入先別設定の規定値を最優先) by 藤本
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId                'セレクトボックスのID
    Dim xintMode                    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd            'ログオン企業CD
    Dim xstrLogonUserId             'ログオンユーザID
    Dim xintTenpoKubun              '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay                '基点日
    Dim xstrSelTenpo                '選択店舗(選択無し時0)
    Dim xintTenpoCD                 '指定店舗CD(店舗セレクトボックスが無い画面向け)
    Dim xintBumonCD                 '選択部門CD or 指定部門CD
    Dim xintShiiresakiKubun         '0:選択なし、1:仕入先、2:配送部門
    Dim xlngShiiresakiCD            '仕入先CD or 配送部門CD(店舗CD)
    Dim xintValueType               '値の持ち方（0:業態判断1桁+発注分類CD5桁、その他:エラー）
    Dim xintOutputType              '出力区分
    Dim xblnDebugMode               'デバッグモードフラグ
    Dim xblnInitFlag                '初期化フラグ（true:初期処理のためSetValue最優先、false:連動による初期化のため、SetValueは変更前値）
    Dim xstrSetValue                '指定値
    Dim xstrInitValue_Second        '第二初期選択値
    '・その他
    Dim xobjMHacchuControl
    Dim xSql
    Dim xParameterList
    Dim xResultCd
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xDefaultValue
    
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCLng("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCLng("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xstrSelTenpo                = cfRequestToCStr("strSelTenpo")
    xintTenpoCD                 = cfRequestToCLng("intTenpoCD", 0)
    xintBumonCD                 = cfRequestToCLng("intBumonCD", 0)
    xintShiiresakiKubun         = cfRequestToCLng("intShiiresakiKubun", 0)
    xlngShiiresakiCD            = cfRequestToCLng("intShiiresakiCD", 0)
    xintValueType               = cfRequestToCLng("intValueType", G_CON_HACCHU_BUNRUI_HACCHU_SELECT_VALUE_TYPE_TENPOGYOTAIKUBUN_OBSEIGYOKUBUN_CODE)
    xintOutputType              = cfRequestToCLng("intOutputType", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    xblnInitFlag                = (cfRequestToCStr("blnInitFlag") = "true")
    xstrSetValue                = cfRequestToCStr("strSetValue")
    xstrInitValue_Second        = cfRequestToCStr("strInitValue_Second")
    
    '--------------------------------------------------------
    ' 発注分類セレクト用のデータ取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiHacchu_ajax.asp):" & err.Description, "Error", "selectbox_param")
        Response.End()
    End If
    
    '店舗CD初期化
    If xintTenpoCD = 0 Then
        '選択店舗INDEXより店舗CD取得
        xintTenpoCD = cfGetTenpoCd_Param(xintMode,xlngLogonKigyoCd,xstrLogonUserId,xintTenpoKubun,xstrKitenDay,xlngLogonKigyoCd,xstrSelTenpo,xblnDebugMode)
    End If
    
    '[M_発注ｺﾝﾄﾛｰﾙ]情報の取得
    Set xobjMHacchuControl = New MHacchuControl_hacchu_bunrui_hacchu
    If Not xobjMHacchuControl.afLoadByLogonKigyoCd(xlngLogonKigyoCd) Then
        Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):[M_発注ｺﾝﾄﾛｰﾙ]なし", "Error", "selectbox_param")
        Set xobjMHacchuControl = Nothing
        Call cfCloseDatabase
        Response.End()
    End If
    If xblnDebugMode Then
        Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):" & vbCrLf & _
                                        "xobjMHacchuControl.Use_NoSelect=" & xobjMHacchuControl.Use_NoSelect & vbCrLf & _
                                        "xobjMHacchuControl.Use_Unregistered=" & xobjMHacchuControl.Use_Unregistered & vbCrLf & _
                                        "xobjMHacchuControl.Use_Registered=" & xobjMHacchuControl.Use_Registered & vbCrLf & _
                                        "xobjMHacchuControl.ControlHB_Bumon=" & xobjMHacchuControl.ControlHB_Bumon & vbCrLf & _
                                        "xobjMHacchuControl.ControlHB_Shiiresaki=" & xobjMHacchuControl.ControlHB_Shiiresaki, "Debug", "selectbox_param")
    End If
    
    
    Set xParameterList = New ParameterList
    
    '発注分類リスト取得
    Call asCreateSqlhacchu_bunrui_hacchu(xSql _
                                        ,xParameterList _
                                        ,xlngLogonKigyoCd _
                                        ,xintTenpoCD _
                                        ,xintBumonCD _
                                        ,xintShiiresakiKubun _
                                        ,xlngShiiresakiCD _
                                        ,xintOutputType _
                                        ,xobjMHacchuControl _
                                        )
    xResultCd = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunruiHacchu_ajax.asp)", "selectbox_param", xblnDebugMode) 
    Select Case xResultCd
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        ReDim xDataListTbl(1,0)
        xDataListTbl(0,0) = "0"
        xDataListTbl(1,0) = "選択無し"
        xDataListCnt = 1
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Call cfCloseDatabase
        Response.End()
    End Select
    xParameterList.Clear()
    
    '発注分類既定値の取得
    xDefaultValue = ""
    If xDataListCnt = 1 Then
        xDefaultValue = xDataListTbl(0,0)
    ElseIf xDataListCnt > 1 Then
        '１．仕入先別設定の規定値を取得できればそれを最優先
        xDefaultValue = cfGetSelectDefaultValue_HacchuBunruiHacchu_Shiiresaki(xlngLogonKigyoCd, xintTenpoCD, xintShiiresakiKubun, xlngShiiresakiCD, xobjMHacchuControl)
        If xDefaultValue <> "" Then
            If cfContainDefaultValue_HacchuBunruiHacchu(xDataListCnt, xDataListTbl, xDefaultValue) Then
                If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:仕入先別設定=" & xDefaultValue, "Debug", "selectbox_param")
            Else
                xDefaultValue = ""
            End If
        End If
        If xDefaultValue = "" Then
            If xblnInitFlag And xstrSetValue > "" Then
                '２．初期処理のためSetValue
                If cfContainDefaultValue_HacchuBunruiHacchu(xDataListCnt, xDataListTbl, xstrSetValue) Then
                    xDefaultValue = xstrSetValue
                    If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:SetValue=" & xDefaultValue, "Debug", "selectbox_param")
                End If
            End If
        End If
        If xDefaultValue = "" And xblnInitFlag And xstrInitValue_Second > "" Then
            '３．第二初期選択値
            If cfContainDefaultValue_HacchuBunruiHacchu(xDataListCnt, xDataListTbl, xstrInitValue_Second) Then
                xDefaultValue = xstrInitValue_Second
                If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:第二初期選択値=" & xDefaultValue, "Debug", "selectbox_param")
            End If
        End If
        If xDefaultValue = "" Then
            '４．部門別設定の規定値
            xDefaultValue = cfGetSelectDefaultValue_HacchuBunruiHacchu_Bumon(xlngLogonKigyoCd, xintTenpoCD, xintBumonCD, xobjMHacchuControl)
            If xDefaultValue <> "" Then
                If cfContainDefaultValue_HacchuBunruiHacchu(xDataListCnt, xDataListTbl, xDefaultValue) Then
                    If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:部門別設定=" & xDefaultValue, "Debug", "selectbox_param")
                Else
                    xDefaultValue = ""
                End If
            End If
        End If
        If xDefaultValue = "" And xstrSetValue > "" Then
            '５．セレクトボックス変更前の値
            If cfContainDefaultValue_HacchuBunruiHacchu(xDataListCnt, xDataListTbl, xstrSetValue) Then
                xDefaultValue = xstrSetValue
                If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:変更前の値=" & xDefaultValue, "Debug", "selectbox_param")
            End If
        End If
        If xDefaultValue = "" Then
            '６．セレクトボックスの先頭項目
            xDefaultValue = xDataListTbl(0,0)
            If xblnDebugMode Then Call csOutputLogTxt(err.number, "(HacchuBunruiHacchu_ajax.asp):規定値:先頭項目=" & xDefaultValue, "Debug", "selectbox_param")
        End If
    End If
    Set xParameterList = Nothing
    Set xobjMHacchuControl = Nothing
    
    'DB接続解除
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call csMakeTblList(xDataListTbl, xDataListCnt, 0, 1, xDefaultValue)
%>
