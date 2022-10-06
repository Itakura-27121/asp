<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.9.29 meisai_ajax_kensaku_data_check.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf880/const.asp"-->
<!--#INCLUDE FILE="../tmf880/default_html.asp"-->

<!--#INCLUDE FILE="../tmf880/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_kensaku_data_check.asp
'*  機能概要    : 追加配送・締時間存在チェックを行うajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*  　　　　    : Rev 22.9.29  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）
	Dim xstrTest				'テスト入力文字列
	Dim xintKensaku				'検索処理結果
	
	Dim apvalTblCnt      ''検索数
	Dim apvalTblData()   ''検索データ
	
	''xDataMap
	Dim xReqEigyoshoCD ''request("xEigyoshoCD")
	Dim xReqKigyoCD ''request("xKigyoCD")
	Dim xReqTenpoCD ''request("xTenpoCD") 
    Dim xReqHaisoCD ''request("xHaisoCD")
    Dim xReqJuchuDate   ''request("xJuchuDate")
    Dim xReqShimetime   ''request("xShimeTime")
    
    Dim xReqQKubun      ''request("xQKubun")
    Dim xReqNohinBi     ''request("xNohinBi")
    
    Dim xReqDataSendFlag''request("xDataSendFlag")
    
    Dim xReqFlag        ''request("xFlag")
    
    Dim xReqIDTail      ''request("xIDTail")
    
    Dim xRecData        ''request("xData")
    
    Dim xShimeTime
    Dim xJuchuDate
    Dim xNohinBi
    Dim xExistFlag
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim apYear	'年
    Dim apMonth	'月
    Dim apDay	'日

    Dim apListTblShimejikan()
    Dim apListTblShimejikanCnt
	apListTblShimejikanCnt = 0
	
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName = cfRequestToCStr("strLogName")

	xReqEigyoshoCD  = cfRequestToCLng("xEigyoshoCD", 0)
	xReqKigyoCD     = cfRequestToCLng("xKigyoCD", 0)
    xReqHaisoCD     = cfRequestToCLng("xHaisoCD", 0)
    
    xReqTenpoCD =   cfRequestToCLng("xTenpoCD", 0)
    
    xReqQKubun      = cfRequestToCLng("xQKubun", 0)
    
    xReqNohinBi     = cfRequestToCStr("xNohinBi")
    
    xReqJuchuDate   = cfRequestToCStr("xJuchuDate")
    
    xReqFlag        = cfRequestToCLng("xFlag", 0)
    
    xReqIDTail      = cfRequestToCLng("xIDTail", 0)
    
    apstrSysDateTime = cfRequestToCStr("xNowtime")
    apstrSysDate     = Format(apstrSysDateTime, "YYYY/MM/DD")
    
    apintResult = "" ''初期値(SUCCESS---case else)
    
	Set objBASP = Nothing
	
On Error GoTo 0
	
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
	
	'--------------------------------------------------------
	' チェック処理
	'--------------------------------------------------------
	
	Response.Clear()
	
	apvalTblCnt = 0
	xExistFlag  = 5
	    
	'追加配送/休日
    If afUpdateCheckDate = False Then
    
    End if
    
    if apvalTblCnt = 0 then
        ''該当データ無
        if xReqFlag = 0 then
            xExistFlag = 0
            xShimeTime = "99:99"
        elseif xReqFlag = 1 then
            xExistFlag = 1
            xShimeTime = "99:99"
        end if
    else
        ''該当データ有
        xExistFlag = 5
        xShimeTime = "99:99"
    end if
    
    apvalTblCnt = 0
    
    '追加配送---締時間取得(該当データがなかった場合)
	if xReqFlag = 1 And xExistFlag  = 1 then

	    If afUpdateCheckTime(xReqJuchuDate) = False Then
	
	    End if
	    
	    if apvalTblCnt = 0 then
	        xShimeTime = "99:99"
	    else
	        If ISNULL(apvalTblData(1,0)) = True Or Cstr(apvalTblData(1,0)) = "" Then
	            xShimeTime = "99:99"
	        else
	            xShimeTime = apvalTblData(1,0)
	        End if
	    end if
	end if
	
	'休日時(該当データがなかった場合)
	if xReqFlag = 0 And xExistFlag  = 0 then
	    
	    xShimeTime = "99:99"
	    
	end if
	
    afShimejikanCheck()

    Dim xStrShimejikan
    xStrShimejikan = "," & apListTblShimejikan(0,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(1,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(2,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(3,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(4,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(5,0) & ","
    xStrShimejikan = xStrShimejikan & apListTblShimejikan(6,0)

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.Write(xExistFlag & "," & xShimeTime & xStrShimejikan)
    Response.End


'************************************************************************
'*	関数名      : afUpdateCheckDate
'*	機能概要    : 更新可能性チェック
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************

Function afUpdateCheckDate()

    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

    afUpdateCheckDate = False    '初期値でFalse
    
    Set xParameterList = New ParameterList

    xSql = xSql & " SELECT "
    xSql = xSql & "     日付,発注日 "
    xSql = xSql & " FROM M_仕入先ｶﾚﾝﾀﾞ "
    xSql = xSql & " WHERE "
    xSql = xSql & "     仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    xSql = xSql & " AND 配送パターンCD = ? "
    Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    xSql = xSql & " AND 日付 =? "
    Call xParameterList.AddVarchar(xReqNohinBi, 10)

    xSql = xSql & " AND 休日区分 = ? "
    Call xParameterList.AddNumeric(xReqQKubun, 1, 0)
    xSql = xSql & " AND 店舗CD = 0 "
    '■全営業所以外の場合（営業所CD<>0)のみ条件追加
    IF xReqEigyoshoCD <> 0 Then
        xSql = xSql & " AND (営業所CD = 0 or 営業所CD = ?) "
        Call xParameterList.AddNumeric(xReqEigyoshoCD, 8, 0)
    End If
    '■全企業以外の場合（企業CD<>0)のみ条件追加
    IF xReqKigyoCD <> 0 Then
        xSql = xSql & " AND (企業CD = 0 or 企業CD = ?) "
        Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)
    End If
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apvalTblCnt, apvalTblData, "afGetHaisoSetting(meisai_ajax_kensaku_update_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
    afUpdateCheckDate = True


End Function



'************************************************************************
'*	関数名      : afUpdateCheckTime
'*	機能概要    : 更新可能性チェック
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************

Function afUpdateCheckTime(xJuchuDate)

    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

    afUpdateCheckTime = False    '初期値でFalse
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    
    xSql = xSql & " SELECT TOP 1 TOP_締時間.* FROM "
    xSql = xSql & " ("
    
    xSql = xSql & " SELECT"
    xSql = xSql & "     0 AS 表示用フラグ,"
    xSql = xSql & "     発注締時間 AS 締時間"
    xSql = xSql & " FROM"
    xSql = xSql & "     M_発注締時間"
    xSql = xSql & " WHERE"
    xSql = xSql & " 企業CD = ? "
    Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    xSql = xSql & " AND 当日納品区分 = 0"
    xSql = xSql & " AND 発注日 = ? "
    Call xParameterList.AddVarchar(xJuchuDate, 10)
    xSql = xSql & " AND 配送パターンCD = ?"
    Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    xSql = xSql & " AND 発注曜日 = 0"
    xSql = xSql & " AND  営業所CD =  ?"
    If Clng(xReqTenpoCD) <> 0 then
        Call xParameterList.AddNumeric(0, 1, 0)
    Else
        Call xParameterList.AddNumeric(xReqEigyoshoCD, 4, 0)
    End If
    xSql = xSql & " AND  店舗CD = ?"
    Call xParameterList.AddNumeric(xReqTenpoCD, 4, 0)


If Not ( Clng(xReqEigyoshoCD) = 0 Or (Clng(xReqEigyoshoCD) <> 0 And Clng(xReqKigyoCD) = 0) ) Then

    xSql = xSql & " UNION"
    xSql = xSql & " SELECT"
    xSql = xSql & "     1 AS 表示用フラグ,"
    xSql = xSql & "     発注締時間 AS 締時間"
    xSql = xSql & " FROM"
    xSql = xSql & "     M_発注締時間"
    xSql = xSql & " WHERE"
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)
    xSql = xSql & " AND 仕入先CD = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    xSql = xSql & " AND 当日納品区分 = 0"
    xSql = xSql & " AND 発注日 = '9999/99/99'"
    xSql = xSql & " AND 配送パターンCD = ?"
    Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)
    xSql = xSql & " AND 発注曜日 = ?"
    Call xParameterList.AddNumeric(Weekday(xReqJuchuDate), 1, 0)
    
    xSql = xSql & " AND  営業所CD =  ?"
    If Clng(xReqTenpoCD) <> 0 then
        Call xParameterList.AddNumeric(0, 1, 0)
    Else
        Call xParameterList.AddNumeric(xReqEigyoshoCD, 4, 0)
    End If
    xSql = xSql & " AND  店舗CD = ?"
    Call xParameterList.AddNumeric(xReqTenpoCD, 4, 0)
    
End If
    
    xSql = xSql & " ) TOP_締時間"
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & " TOP_締時間.表示用フラグ"

    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apvalTblCnt, apvalTblData, "afGetHaisoSetting(meisai_ajax_kensaku_update_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
    afUpdateCheckTime = True


End Function

'************************************************************************
'*	関数名      : afShimejikanCheck
'*	機能概要    : 締時間チェック
'*	引数        : 無し
'*	備考        : true:取得OK、false:取得NG
'*  更新履歴    : Rev 22.9.29 新規作成 by 村山
'************************************************************************


Function afShimejikanCheck()

    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

    afShimejikanCheck = False    '初期値でFalse
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "

    xSql = xSql & "     CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間1]"
    xSql = xSql & "         ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間1]"
    xSql = xSql & "     ELSE [企業設定].[締時間1]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間1] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間2]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間2]"
    xSql = xSql & "         ELSE [企業設定].[締時間2]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間2] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間3]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間3]"
    xSql = xSql & "         ELSE [企業設定].[締時間3]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間3] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間4]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間4]"
    xSql = xSql & "         ELSE [企業設定].[締時間4]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間4] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間5]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間5]"
    xSql = xSql & "         ELSE [企業設定].[締時間5]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間5] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間6]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間6]"
    xSql = xSql & "         ELSE [企業設定].[締時間6]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間6] ,"
    xSql = xSql & " CASE WHEN [店舗設定].[企業CD] IS NOT NULL "
    xSql = xSql & "     THEN [店舗設定].[締時間7]"
    xSql = xSql & "     ELSE CASE WHEN [営業所設定].[企業CD] IS NOT NULL"
    xSql = xSql & "         THEN [営業所設定].[締時間7]"
    xSql = xSql & "         ELSE [企業設定].[締時間7]"
    xSql = xSql & "     END"
    xSql = xSql & " END AS [締時間7]"

    xSql = xSql & " FROM [M_仕入先]"
    xSql = xSql & " LEFT JOIN ("

    '企業設定
    xSql = xSql & "     SELECT "
    xSql = xSql & "         MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7"
    xSql = xSql & " ,       [仕入先CD],[企業CD]"
    xSql = xSql & "     FROM [M_発注締時間] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND   [企業CD] = ?"
    Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    xSql = xSql & "     AND   [営業所CD] = 0"
    xSql = xSql & "     AND   [店舗CD] = 0"
    xSql = xSql & "     AND   [配送ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)	            '配送パターンCD:Numeric(8, 0)
    xSql = xSql & "     AND   [発注日] = '9999/99/99'"
    xSql = xSql & "     AND   [当日納品区分] = 0"
    xSql = xSql & "     GROUP BY"
    xSql = xSql & "         [仕入先CD],[企業CD]"
    xSql = xSql & " ) AS [企業設定]"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [企業設定].[仕入先CD]"
    xSql = xSql & " LEFT JOIN ("

    '営業所設定
    xSql = xSql & "     SELECT "
    xSql = xSql & "         MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7"

    If (xReqEigyoshoCD <> 0) Then
        xSql = xSql & " ,       [仕入先CD],[企業CD] "
    Else
        xSql = xSql & " ,       [M_仕入先営業所設定].[仕入先CD],[M_発注締時間].[企業CD]"
    End If
    xSql = xSql & "     FROM [M_発注締時間] WITH(NOLOCK) "

    If (xReqEigyoshoCD <> 0) Then
        xSql = xSql & "     WHERE [M_発注締時間].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        xSql = xSql & "     AND   [M_発注締時間].[企業CD] = ?"
        Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        xSql = xSql & "     AND   [M_発注締時間].[営業所CD] = ?"
        Call xParameterList.AddNumeric(xReqEigyoshoCD, 8, 0)            '営業所CD:Numeric(8, 0)
        xSql = xSql & "     AND   [M_発注締時間].[店舗CD] = 0"
        xSql = xSql & "     AND   [配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)	            '配送パターンCD:Numeric(8, 0)
        xSql = xSql & "     AND   [発注日] = '9999/99/99'"
        xSql = xSql & "     AND   [当日納品区分] = 0"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "         [仕入先CD],[企業CD] "

    Else
        xSql = xSql & "     INNER JOIN"
        xSql = xSql & "     [M_仕入先営業所設定]"
        xSql = xSql & "     ON [M_仕入先営業所設定].[企業CD] = [M_発注締時間].[企業CD]"
        xSql = xSql & "     AND [M_仕入先営業所設定].[仕入先CD] = [M_発注締時間].[仕入先CD]"
        xSql = xSql & "     AND [M_仕入先営業所設定].[営業所CD] = [M_発注締時間].[営業所CD]"
        xSql = xSql & "     WHERE [M_発注締時間].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        xSql = xSql & "     AND   [M_発注締時間].[企業CD] = ?"
        Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
        xSql = xSql & "     AND   [M_仕入先営業所設定].[店舗CD] = ?"
        Call xParameterList.AddNumeric(xReqTenpoCD, 4, 0)               '店舗CD:Numeric(4, 0)
        xSql = xSql & "     AND   [M_発注締時間].[営業所CD] <> 0"
        xSql = xSql & "     AND	  [M_発注締時間].[店舗CD] = 0"
        xSql = xSql & "     AND   [配送ﾊﾟﾀｰﾝCD] = ?"
        Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)	            '配送パターンCD:Numeric(8, 0)
        xSql = xSql & "     AND   [発注日] = '9999/99/99'"
        xSql = xSql & "     AND   [当日納品区分] = 0"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "         [M_仕入先営業所設定].[仕入先CD],[M_発注締時間].[企業CD]"

    End If

    xSql = xSql & " ) AS [営業所設定]"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [営業所設定].[仕入先CD]"
    xSql = xSql & " LEFT JOIN ("

    '店舗設定
    xSql = xSql & "     SELECT "
    xSql = xSql & "         MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6"
    xSql = xSql & " ,       MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7"
    xSql = xSql & " ,       [仕入先CD],[企業CD]"
    xSql = xSql & "     FROM [M_発注締時間] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "     AND   [企業CD] = ?"
    Call xParameterList.AddNumeric(xReqKigyoCD, 8, 0)		        '企業CD:Numeric(8, 0)
    xSql = xSql & "     AND   [営業所CD] = 0"
    xSql = xSql & "     AND   [店舗CD] = ?"
    Call xParameterList.AddNumeric(xReqTenpoCD, 4, 0)               '店舗CD:Numeric(4, 0)
    xSql = xSql & "     AND   [配送ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddNumeric(xReqHaisoCD, 8, 0)	            '配送パターンCD:Numeric(8, 0)
    xSql = xSql & "     AND   [発注日] = '9999/99/99'"
    xSql = xSql & "     AND   [当日納品区分] = 0"
    xSql = xSql & "     GROUP BY"
    xSql = xSql & "         [仕入先CD],[企業CD]"
    xSql = xSql & " ) AS [店舗設定]"
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [店舗設定].[仕入先CD]"

    xSql = xSql & " WHERE	[M_仕入先].[仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblShimejikanCnt, apListTblShimejikan, "afShimejikanCheck(meisai_ajax_kensaku_data_check.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		Set xParameterList = Nothing
    End Select
    
    afShimejikanCheck = True

End Function

%>
