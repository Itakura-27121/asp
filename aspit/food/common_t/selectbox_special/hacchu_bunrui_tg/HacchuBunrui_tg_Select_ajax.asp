<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select.asp"-->
<%
Response.Clear()
'************************************************************************
'*  モジュール名    : HacchuBunrui_tg_Select_ajax.asp
'*  機能概要        : 発注分類セレクトボックス(tg用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 15.1.30   新規作成 by 吉村
'*                  : Rev 18.5.17  「NoSelectLabelType」オプションを追加(No.18_026 理論在庫確認機能開発の件(s-849)) by 藤本
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xintMode                'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
    Dim xlngLogonKigyoCd        'ログオン企業CD
    Dim xstrLogonUserId         'ログオンユーザID
    Dim xintTenpoKubun          '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
    Dim xstrKitenDay            '基点日
    Dim xlngSelKigyoCd          '選択企業CD(選択無し時0)
    Dim xstrSelTenpo            '選択店舗(選択無し時0)
    Dim xstrSelBumon            '選択部門(選択無し時0)
    Dim xstrUseDateFrom         '使用期間(From)
    Dim xstrUseDateTo           '使用期間(To)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、23:"全ての発注分類")
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(店舗)が選択無しの場合選択無しのみ)
    Dim xintEnableNotIncluded   '1:"いずれの発注分類にも含まれない食材"(値=888888888)を追加する、0:追加しない
    Dim xintEnableIncludedAny   '1:"いずれかの発注分類に含まれる食材"(値=999999999)を追加する、0:追加しない
    Dim xstrProcId              'プログラムID
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xstrSelectId                = cfRequestToCStr("strSelectId")
    xintMode                    = cfRequestToCInt("intMode", 0)
    xlngLogonKigyoCd            = cfRequestToCLng("lngLogonKigyoCd", 0)
    xstrLogonUserId             = cfRequestToCStr("strLogonUserId")
    xintTenpoKubun              = cfRequestToCInt("intTenpoKubun", 9)
    xstrKitenDay                = cfRequestToCStr("strKitenDay")
    xlngSelKigyoCd              = cfRequestToCLng("lngSelKigyoCd", 0)
    xstrSelTenpo                = cfRequestToCStr("strSelTenpo")
    xstrSelBumon                = cfRequestToCStr("strSelBumon")
    xstrUseDateFrom             = cfRequestToCStr("strUseDateFrom")
    xstrUseDateTo               = cfRequestToCStr("strUseDateTo")
    xintNoSelectLabelType       = cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
    xintFlgNoSelect             = cfRequestToCInt("intFlgNoSelect", 0)
    xintEnableNotIncluded       = cfRequestToCInt("intEnableNotIncluded", 0)
    xintEnableIncludedAny       = cfRequestToCInt("intEnableIncludedAny", 0)
    xblnDebugMode               = (cfRequestToCStr("blnDebugMode") = "True")
    xstrProcId                  = cfRequestToCStr("strProcId")
    agintDefaultDBConnection    = cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    If xstrUseDateFrom = "" Then
        xstrUseDateFrom = ""
    End If
    If xstrUseDateTo = "" Then
        xstrUseDateTo = "9999/99/99"
    End If
    
    '--------------------------------------------------------
    ' 表示発注分類リスト取得
    '--------------------------------------------------------
    If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
        '選択無しのみ
        xDataListCnt = 0
    Else
        'DB接続
        If Not(cfConnectDatabase) Then
            Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunrui_tg_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
            Response.End()
        End If
        
        Set xParameterList = New ParameterList
        xSql = cfGetHacchuBunrui_tg_ListQuery_Param2(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, _
                                                    xlngSelKigyoCd, xstrSelTenpo, xstrSelBumon, xstrUseDateFrom, xstrUseDateTo, _
                                                    xintEnableNotIncluded, xintEnableIncludedAny, "0", "9999", "", xstrProcId ,xParameterList)
        
        'SQL実行
        If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunrui_tg_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
            Set xParameterList = Nothing
            Call cfCloseDatabase
            Response.End()
        End If
        Set xParameterList = Nothing
        'DB接続解除
        Call cfCloseDatabase
    End If
    
    '--------------------------------------------------------
    ' 結果JSON作成
    '--------------------------------------------------------
    Dim xstrInitValue
    Dim xstrInnerHtml
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    xstrInitValue = ""
    xstrInnerHtml = ""
    If xintFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
        xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
        xstrInnerHtml = xstrInnerHtml & "<option class='opt_" & xstrSelectId & "' id='idOption0_" & xstrSelectId & "' value='0'>" & xText & "</option>"
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            If xstrInitValue = "" Then
                If CStr(xDataListTbl(3, xIdx)) = "1" Then
                    xstrInitValue = xDataListTbl(2, xIdx)
                End If
            End If
            xstrInnerHtml = xstrInnerHtml & "<option class='opt_" & xstrSelectId & "' id='idOption_" & xIdx & "' value='" & xDataListTbl(2, xIdx) & "'>" & xDataListTbl(1, xIdx) & "</option>"
        Next
    End If
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "strInitValue" : "<% = xstrInitValue %>"
,"strInnerHtml" : "<% = xstrInnerHtml %>"
}
