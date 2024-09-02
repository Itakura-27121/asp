<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->




<!--▼エラー表示用-->



<% '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Dim xSql
    Dim xParameterList
    Dim xDataTbl()
    Dim xintTempCnt
    Dim xIdx_r
    Dim xIdx_c

    aplngMonthCnt = Cint(Request("hidMonthCnt"))
    apstrWorkCreateDate = Request("hidWorkCreateDate")
    Set apRequestDataMap = New RequestDataMap
    apblnJisseki_Kingaku        = (apRequestDataMap.GetLng("hidblnJisseki_Kingaku",apRequestDataMap.GetLng("blnIsCheck_JissekiSyubetsuKingaku",1))=1)
'    agstrLogName        = apRequestDataMap.GetStr("strLogName")
'    apdateShiireDateFrom = Cstr(Request("hidDay")) & "/" & Cstr(Request("hidDay1"))
'    apdateShiireDateTo = Cstr(Request("hidDay2")) & "/" & Cstr(Request("hidDay3"))
'    aplngMonthCnt = DateDiff("m",apdateShiireDateFrom,apdateShiireDateTo) + 1
'

    
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call asInitialize_Default(P_CON_ERR_CODE_ERROR_ELSE)
		Response.End
	End If

    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
    Set xParameterList = New ParameterList

'    xSql = " SELECT 企業CD,企業名称L,地区CD,地区名,店舗CD,店舗名,食材CD,単価,単位,食材名称" 
'    xSql = xSql & " FROM SVS_食材別仕入高推移_2016"
'    xSql = xSql & " WHERE [SESSIONID] = " & Session.SessionID
'    xSql = xSql & "   AND [作成日時] = '" & apstrWorkCreateDate & "'"
'    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = '" & cfGetServerName() & "'"
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    [企業CD] "         '0
    xSql = xSql & "  , [企業名称] "
    xSql = xSql & "  , [企業CDL] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [地区名] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [店舗名] "
    xSql = xSql & "  , [企業名称R] "
    xSql = xSql & "  , [部門CD] "
    xSql = xSql & "  , [部門名] "       '10
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "
    xSql = xSql & "  , [食材名称] "
    xSql = xSql & "  , [構成比母数金額] "
    xSql = xSql & "  , [店舗構成比母数金額] "
    xSql = xSql & "  , [本部構成比母数金額] "
    xSql = xSql & "  , [月01計金額] "
    xSql = xSql & "  , [月02計金額] "
    xSql = xSql & "  , [月03計金額] "     '20
    xSql = xSql & "  , [月04計金額] "
    xSql = xSql & "  , [月05計金額] "
    xSql = xSql & "  , [月06計金額] "
    xSql = xSql & "  , [月07計金額] "
    xSql = xSql & "  , [月08計金額] "
    xSql = xSql & "  , [月09計金額] "
    xSql = xSql & "  , [月10計金額] "
    xSql = xSql & "  , [月11計金額] "
    xSql = xSql & "  , [月12計金額] "
    xSql = xSql & "  , [月13計金額] "     '30
    xSql = xSql & "  , [月01店舗計金額] "
    xSql = xSql & "  , [月02店舗計金額] "
    xSql = xSql & "  , [月03店舗計金額] "
    xSql = xSql & "  , [月04店舗計金額] "
    xSql = xSql & "  , [月05店舗計金額] "     
    xSql = xSql & "  , [月06店舗計金額] "
    xSql = xSql & "  , [月07店舗計金額] "
    xSql = xSql & "  , [月08店舗計金額] "
    xSql = xSql & "  , [月09店舗計金額] "
    xSql = xSql & "  , [月10店舗計金額] " '40
    xSql = xSql & "  , [月11店舗計金額] "
    xSql = xSql & "  , [月12店舗計金額] "
    xSql = xSql & "  , [月13店舗計金額] "
    xSql = xSql & "  , [月01本部計金額] "
    xSql = xSql & "  , [月02本部計金額] "
    xSql = xSql & "  , [月03本部計金額] "
    xSql = xSql & "  , [月04本部計金額] "
    xSql = xSql & "  , [月05本部計金額] "
    xSql = xSql & "  , [月06本部計金額] "
    xSql = xSql & "  , [月07本部計金額] " '50
    xSql = xSql & "  , [月08本部計金額] "
    xSql = xSql & "  , [月09本部計金額] "
    xSql = xSql & "  , [月10本部計金額] "
    xSql = xSql & "  , [月11本部計金額] "
    xSql = xSql & "  , [月12本部計金額] "
    xSql = xSql & "  , [月13本部計金額] "
    xSql = xSql & "  , [月01計数量] "
    xSql = xSql & "  , [月02計数量] "     
    xSql = xSql & "  , [月03計数量] "
    xSql = xSql & "  , [月04計数量] "     '60
    xSql = xSql & "  , [月05計数量] " 
    xSql = xSql & "  , [月06計数量] "
    xSql = xSql & "  , [月07計数量] "
    xSql = xSql & "  , [月08計数量] "
    xSql = xSql & "  , [月09計数量] "
    xSql = xSql & "  , [月10計数量] "
    xSql = xSql & "  , [月11計数量] "
    xSql = xSql & "  , [月12計数量] "     
    xSql = xSql & "  , [月13計数量] "
    xSql = xSql & "  , [月01計平均単価] "  '70
    xSql = xSql & "  , [月02計平均単価] "
    xSql = xSql & "  , [月03計平均単価] "
    xSql = xSql & "  , [月04計平均単価] "
    xSql = xSql & "  , [月05計平均単価] "
    xSql = xSql & "  , [月06計平均単価] "
    xSql = xSql & "  , [月07計平均単価] "
    xSql = xSql & "  , [月08計平均単価] "
    xSql = xSql & "  , [月09計平均単価] " 
    xSql = xSql & "  , [月10計平均単価] "
    xSql = xSql & "  , [月11計平均単価] "  '80
    xSql = xSql & "  , [月12計平均単価] "
    xSql = xSql & "  , [月13計平均単価] "
    xSql = xSql & "  , [月01店舗計平均単価] "
    xSql = xSql & "  , [月02店舗計平均単価] "
    xSql = xSql & "  , [月03店舗計平均単価] "
    xSql = xSql & "  , [月04店舗計平均単価] "
    xSql = xSql & "  , [月05店舗計平均単価] "
    xSql = xSql & "  , [月06店舗計平均単価] "
    xSql = xSql & "  , [月07店舗計平均単価] "
    xSql = xSql & "  , [月08店舗計平均単価] " '90
    xSql = xSql & "  , [月09店舗計平均単価] "
    xSql = xSql & "  , [月10店舗計平均単価] "
    xSql = xSql & "  , [月11店舗計平均単価] "
    xSql = xSql & "  , [月12店舗計平均単価] "
    xSql = xSql & "  , [月13店舗計平均単価] "
    xSql = xSql & "  , [月01本部計平均単価] "
    xSql = xSql & "  , [月02本部計平均単価] "
    xSql = xSql & "  , [月03本部計平均単価] "
    xSql = xSql & "  , [月04本部計平均単価] "
    xSql = xSql & "  , [月05本部計平均単価] " '100
    xSql = xSql & "  , [月06本部計平均単価] "
    xSql = xSql & "  , [月07本部計平均単価] " 
    xSql = xSql & "  , [月08本部計平均単価] "
    xSql = xSql & "  , [月09本部計平均単価] "
    xSql = xSql & "  , [月10本部計平均単価] "
    xSql = xSql & "  , [月11本部計平均単価] "
    xSql = xSql & "  , [月12本部計平均単価] "
    xSql = xSql & "  , [月13本部計平均単価] "
    xSql = xSql & "  , ROUND([構成比],2) AS 構成比 "
    xSql = xSql & "  , ROUND([店舗構成比],2) AS 店舗構成比 " '110
    xSql = xSql & "  , ROUND([本部構成比],2) AS 本部構成比 "
    xSql = xSql & "  , [月01] "
    xSql = xSql & "  , [月02] "
    xSql = xSql & "  , [月03] "
    xSql = xSql & "  , [月04] "
    xSql = xSql & "  , [月05] "           
    xSql = xSql & "  , [月06] "
    xSql = xSql & "  , [月07] "
    xSql = xSql & "  , [月08] "
    xSql = xSql & "  , [月09] "               '120
    xSql = xSql & "  , [月10] "
    xSql = xSql & "  , [月11] "
    xSql = xSql & "  , [月12] "
    xSql = xSql & "  , [月13] "
    xSql = xSql & "  , [単価] "
    xSql = xSql & "  , [種別名称] "       
    xSql = xSql & "  , [明細名称] "
    xSql = xSql & "  , [合計金額] "
    xSql = xSql & "  , [店舗合計金額] "
    xSql = xSql & "  , [本部合計金額] "       '130
    xSql = xSql & "  , [合計数量] "
    xSql = xSql & "  , [単位] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & " FROM [SVS_食材別仕入高推移_2016] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'ｻｰﾊﾞｰ名, varchar(20)
    
    If apstrMeisaiSelect_TenpoKeyCode <> "" Then
        xSql = xSql & "   AND [企業CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 1,8), 8,0) '企業CD, numeric(8,0)
        xSql = xSql & "   AND [地区CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode, 9,5), 5,0) '地区CD, numeric(5,0)
        xSql = xSql & "   AND [店舗CD] = ? "
        Call xParameterList.AddNumeric(MID(apstrMeisaiSelect_TenpoKeyCode,14,5), 5,0) '店舗CD, numeric(5,0)
    End If
    If apstrMeisaiSelect_BumonCode <> "" Then
        xSql = xSql & "   AND [部門CD] = ? "
        Call xParameterList.AddNumeric(apstrMeisaiSelect_BumonCode, 5,0) '部門CD, numeric(5,0)
    End If

    xSql = xSql & "ORDER BY "
    xSql = xSql & "    [企業CD] "
    xSql = xSql & "  , [企業名称L] "
    xSql = xSql & "  , [地区CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [部門CD] "
    Select Case aplngHyojijun
    Case P_CON_HYOJIJUN_KINGAKU
        xSql = xSql & "  , [合計金額] DESC "
    Case P_CON_HYOJIJUN_SURYO
        xSql = xSql & "  , [合計数量] DESC "
    End Select
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "




    If cfMkArraySearchData_Param(xSql, xParameterList, xintTempCnt, xDataTbl, "asDownload(download.asp)","tsr110", agblnDebugMode) <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Call asInitialize_Default(P_CON_ERR_CODE_ERROR_ELSE)
		Response.End				
	End If

    Set xParameterList = Nothing

	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
	'ダウンロードできるかの確認
    Dim xStrCsv
    Dim xHeader
    Dim xIdx

    'ﾍｯﾀﾞｰに情報入力'
    xHeader = "企業CD,企業名,期間,地区CD,地区名,店舗CD,店舗名,食材CD,現在単価,単位,食材名称(規格),実績種別"

    For xIdx = 0 to aplngMonthCnt - 1
        xHeader = xHeader & "," & xDataTbl(IDX_TSUKI_01 + xIdx,0) & "月"
    Next
    xHeader = xHeader & ",合計,構成比"

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 	Response.AddHeader "Content-Disposition","filename=" & "test" & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine

    '明細行出力
    xIdx_r = 0
    Do until xIdx_r > ubound(xDataTbl,2)
		xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_NAMEL,xIdx_r) & ","
        xstrCsv = xstrCsv & "ここに期間,"
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_NAME,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_NAME,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_SHOKUZAI_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_GENZAI_TANKA,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TANNI,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_SHOKUZAI_NAME,xIdx_r) & ","
        If apblnJisseki_Kingaku Then
            xstrCsv = xstrCsv & "金額,"
        End If
        xstrCsv = xstrCsv & VbNewLine
        xIdx_r = xIdx_r + 1
	    Response.Write xstrCsv
	    Response.flush
		xstrCsv=""
    loop

        
    Response.End


%>