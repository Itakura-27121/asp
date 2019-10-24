<!-- copy_ajax.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="meisai_html.asp"-->
<!--#INCLUDE FILE="meisai_vbs.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="default_js.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->
<!--#INCLUDE FILE="Period_ajax_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : Period_ajax.asp
'*  機能概要    : 発注分類変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************

	'■変数宣言
	Dim agintKigyoCd            '企業CD
	Dim agintGyotaiCd           '業態CD
	Dim agintTenpoCd            '店舗CD
	Dim agintHacchuGyotaiCd     '発注分類CD(業態)
	Dim agintHacchuTenpoCd      '発注分類CD(店舗)
	Dim apstrPhase
	
	'＜検索結果表示用＞
	Dim apPeriodCount           '-- 使用期間表示件数
	Dim apPeriodTbl()	        '-- 使用期間リスト配列
	
	'年月日表示用
    Dim agYear_Gyotai_Last
    Dim agMonth_Gyotai_Last
    Dim agDay_Gyotai_Last
    
    Dim agYear_Tenpo_Last
    Dim agMonth_Tenpo_Last
    Dim agDay_Tenpo_Last
   
	'POSTされた値を取得
	apstrLogName    = cfRequestToCStr("strLogName")
    agintKigyoCd    = cfRequestToCInt("lngLogonKigyoCd", 0)
	apstrPhase      = cfRequestToCInt("processing", 0)
	
    '■「業態」選択時
    If apstrPhase = P_CON_UNIT_GYOTAI Then
        agintGyotaiCd       = cfRequestToCInt("intGyotai", 0)
        agintHacchuGyotaiCd = cfRequestToCInt("intHacchuGyotai", 0)
    '■「店舗」選択時
    Else
        agintTenpoCd        = cfRequestToCInt("intTenpo", 0)
        agintHacchuTenpoCd  = cfRequestToCInt("intHacchuTenpo", 0)
    End If


	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 使用期間取得SQL
	'--------------------------------------------------
    Call asSearchPeriod()

	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintDefault_ErrCd
	Case P_CON_MEISAI_RESULT_ERROR						'-- エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE					'-- データ無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_SUCCESS					'-- 処理成功
        '◆処理成功◆
        '■「業態」選択時
        If apstrPhase = P_CON_UNIT_GYOTAI Then
            Call csConvertDateToYMD(left(apPeriodTbl(2,0),10),agYear_Gyotai_Last,agMonth_Gyotai_Last,agDay_Gyotai_Last)
            Call asCreateHtml_Period_Gyotai()
        '■「店舗」選択時
        Else
            Call csConvertDateToYMD(left(apPeriodTbl(2,0),10),agYear_Tenpo_Last, agMonth_Tenpo_Last, agDay_Tenpo_Last)
            Call asCreateHtml_Period_Tenpo()
        End If
	End Select
%>


<%
Function asSearchPeriod()
'************************************************************************
'*	関数名		: Function asSearchPeriod()
'*	機能概要	: 使用期間取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList

	Set xParameterList = New ParameterList
	
	
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "	  使用開始日 "
    xSql = xSql & "	, 使用終了日 "
    '■「業態」選択時
    If apstrPhase = P_CON_UNIT_GYOTAI Then
        xSql = xSql & " , MAX(M_業態発注分類.更新日付) AS 最終更新日"
        
        xSql = xSql & " FROM "
        xSql = xSql & " M_業態発注分類"
	    xSql = xSql & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & " ON  M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
        xSql = xSql & " AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD"
        xSql = xSql & " AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" 
        
        xSql = xSql & " WHERE"
	    xSql = xSql & "     M_業態発注分類.企業CD = ? "
	    xSql = xSql & " AND M_業態発注分類.業態CD = ? "
        xSql = xSql & " AND M_業態発注分類.発注分類CD = ? "
        Call xParameterList.AddNumeric(agintKigyoCd, 8, 0)		    '企業CD…Numeric(8, 0) 
        Call xParameterList.AddNumeric(agintGyotaiCd, 8, 0)		    '業態CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(agintHacchuGyotaiCd, 8, 0)	'発注分類業態CD…Numeric(8, 0)           
    '■「店舗」選択時
    Else
        xSql = xSql & " , MAX(M_発注分類.更新日付) AS 最終更新日"
        
        xSql = xSql & " FROM "
        xSql = xSql & " M_発注分類"
	    xSql = xSql & " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & " ON  M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
        xSql = xSql & " AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
        xSql = xSql & " AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
        
        xSql = xSql & " WHERE"
	    xSql = xSql & "     M_発注分類.企業CD = ? "   
	    xSql = xSql & " AND M_発注分類.店舗CD = ? "
        xSql = xSql & " AND M_発注分類.発注分類CD = ? "
        Call xParameterList.AddNumeric(agintKigyoCd, 8, 0)		    '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(agintTenpoCd, 8, 0)		    '店舗CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(agintHacchuTenpoCd, 8, 0)	'発注分類店舗CD…Numeric(8, 0)
    End If
  
    '-- ▲GROUP BY
    xSql = xSql & " GROUP BY 使用開始日, 使用終了日 "
    
    'SQL実行
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apPeriodCount, apPeriodTbl, "afCreateSQL(Period_ajax.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case apintResult
	Case SQL_NG
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
	Case Else
		'SQL_SUCCESS
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
	End Select

	Set xParameterList = Nothing

End Function
%>

