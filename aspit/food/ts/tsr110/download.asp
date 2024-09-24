<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_ajax.asp"-->

<% '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If

    '--------------------------------------------------------
    ' 変数宣言
    '-------------------------------------------------------- 
    Dim xSql
    Dim xParameterList
    Dim xDataTbl()
    Dim xintTempCnt
    Dim xIdx_r
    Dim xDay
    Dim xDownNm
    Dim xstrCsv
    Dim xHeader
    Dim xIdx
    Dim xKingaku_Label
    Dim xHeikinTanka_Label
    Dim xHeikinTanka_Value

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------


    aplngMonthCnt = Cint(Request("hidMonthCnt"))
    apstrWorkCreateDate = Request("hidWorkCreateDate")
    aplngSyutsuryokuTanni = Request("hidSyuturyokuTanni")
    apblnJisseki_Kingaku = Request("hidJissekiKingaku")
    apblnJisseki_Suryo = Request("hidJissekiSuryo")
    apblnJisseki_Heikintanka = Request("hidJissekiHeikintanka")
    apblnHyojiTanka_Honbu = Request("hidblnHyojiTanka_Honbu")
    apblnHyojiTanka_Tenpo = Request("hidblnHyojiTanka_Tenpo")
    apblnHyojiTanka_Flag = Request("hidblnHyojiTanka_Flag")
    xDay = Request("hidDay")
    aplngMeisaiTanni = Request("hidMeisaiTanni")
    
    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
    Set xParameterList = New ParameterList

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
    xSql = xSql & "  , [月01計店舗金額] "
    xSql = xSql & "  , [月02計店舗金額] "
    xSql = xSql & "  , [月03計店舗金額] "
    xSql = xSql & "  , [月04計店舗金額] "
    xSql = xSql & "  , [月05計店舗金額] "     
    xSql = xSql & "  , [月06計店舗金額] "
    xSql = xSql & "  , [月07計店舗金額] "
    xSql = xSql & "  , [月08計店舗金額] "
    xSql = xSql & "  , [月09計店舗金額] "
    xSql = xSql & "  , [月10計店舗金額] " '40
    xSql = xSql & "  , [月11計店舗金額] "
    xSql = xSql & "  , [月12計店舗金額] "
    xSql = xSql & "  , [月13計店舗金額] "
    xSql = xSql & "  , [月01計本部金額] "
    xSql = xSql & "  , [月02計本部金額] "
    xSql = xSql & "  , [月03計本部金額] "
    xSql = xSql & "  , [月04計本部金額] "
    xSql = xSql & "  , [月05計本部金額] "
    xSql = xSql & "  , [月06計本部金額] "
    xSql = xSql & "  , [月07計本部金額] " '50
    xSql = xSql & "  , [月08計本部金額] "
    xSql = xSql & "  , [月09計本部金額] "
    xSql = xSql & "  , [月10計本部金額] "
    xSql = xSql & "  , [月11計本部金額] "
    xSql = xSql & "  , [月12計本部金額] "
    xSql = xSql & "  , [月13計本部金額] "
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
    xSql = xSql & "  , [月01計平均店舗単価] "
    xSql = xSql & "  , [月02計平均店舗単価] "
    xSql = xSql & "  , [月03計平均店舗単価] "
    xSql = xSql & "  , [月04計平均店舗単価] "
    xSql = xSql & "  , [月05計平均店舗単価] "
    xSql = xSql & "  , [月06計平均店舗単価] "
    xSql = xSql & "  , [月07計平均店舗単価] "
    xSql = xSql & "  , [月08計平均店舗単価] " '90
    xSql = xSql & "  , [月09計平均店舗単価] "
    xSql = xSql & "  , [月10計平均店舗単価] "
    xSql = xSql & "  , [月11計平均店舗単価] "
    xSql = xSql & "  , [月12計平均店舗単価] "
    xSql = xSql & "  , [月13計平均店舗単価] "
    xSql = xSql & "  , [月01計平均本部単価] "
    xSql = xSql & "  , [月02計平均本部単価] "
    xSql = xSql & "  , [月03計平均本部単価] "
    xSql = xSql & "  , [月04計平均本部単価] "
    xSql = xSql & "  , [月05計平均本部単価] " '100
    xSql = xSql & "  , [月06計平均本部単価] "
    xSql = xSql & "  , [月07計平均本部単価] " 
    xSql = xSql & "  , [月08計平均本部単価] "
    xSql = xSql & "  , [月09計平均本部単価] "
    xSql = xSql & "  , [月10計平均本部単価] "
    xSql = xSql & "  , [月11計平均本部単価] "
    xSql = xSql & "  , [月12計平均本部単価] "
    xSql = xSql & "  , [月13計平均本部単価] "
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
    xSql = xSql & "  , [合計店舗金額] "
    xSql = xSql & "  , [合計本部金額] "       '130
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
        If apblnIsTenpo Then
            xSql = xSql & "  , [合計金額] DESC "
        ElseIf apblnHyojiTanka_Honbu Then
            xSql = xSql & "  , [合計本部金額] DESC "
        ElseIf apblnHyojiTanka_Tenpo Then
            xSql = xSql & "  , [合計店舗金額] DESC "
        End If
    Case P_CON_HYOJIJUN_SURYO
        xSql = xSql & "  , [合計数量] DESC "
    End Select
    xSql = xSql & "  , [大分類CD] "
    xSql = xSql & "  , [中分類CD] "
    xSql = xSql & "  , [食材CD] "




    If cfSelectArrayData_CPT(xSql, xParameterList, xintTempCnt, xDataTbl, "asDownload(download.asp)",agstrLogName, agblnDebugMode) <> SQL_SUCCESS Then	
        Set xParameterList = Nothing
        Response.End
	End If

    Set xParameterList = Nothing

    '--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
    Call cfCloseDatabase

	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
    xKingaku_Label = "金額"
    xHeikinTanka_Label = "平均単価"

    If apblnHyojiTanka_Honbu Then
        If apblnHyojiTanka_Flag Then
            xKingaku_Label = "本部金額"
            xHeikinTanka_Label = "平均本部単価"
        End If
        xHeikinTanka_Value = IDX_HONBU_HEIKIN_TANKA_01
    ElseIf apblnHyojiTanka_Tenpo Then
        If apblnHyojiTanka_Flag Then
            xKingaku_Label = "店舗金額"
            xHeikinTanka_Label = "平均店舗単価"
        End If
        xHeikinTanka_Value = IDX_TENPO_HEIKIN_TANKA_01
    Else
        xHeikinTanka_Value = IDX_HEIKIN_TANKA_01
    End If

    asClear()
 

    'ﾍｯﾀﾞｰに情報入力'
    xHeader = "企業CD,企業名,期間"
    If CInt(aplngSyutsuryokuTanni) = P_CON_SYUTSURYOKU_CHIKUBETSU Then
        xHeader = xHeader & ",地区CD,地区名"
    Else
        xHeader = xHeader & ",業態CD,業態名"
    End If
    xHeader = xHeader & ",店舗CD,店舗名"
    If aplngMeisaiTanni = CStr(P_CON_MEISAI_BUMON) or aplngMeisaiTanni = CStr(P_CON_MEISAI_TENPOBUMON) Then
        xHeader = xHeader & ",部門CD,部門名"
    End If
    xHeader = xHeader & ",食材CD,現在単価,単位,食材名称(規格),実績種別"
    For xIdx = 0 to aplngMonthCnt - 1
        xHeader = xHeader & "," & xDataTbl(IDX_TSUKI_01 + xIdx,0) & "月"
    Next
    xHeader = xHeader & ",合計"
    If apblnJisseki_Kingaku Then
        xHeader = xHeader & ",構成比"
    End If

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear

    xDownNm = "syokuzaibetusuii"

 	Response.AddHeader "Content-Disposition","filename=" & xDownNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine

    '明細行出力
    xIdx_r = 0
    Do until xIdx_r > ubound(xDataTbl,2)


        '店舗合計等の合計,構成比の加算
        If apblnIsTenpo Then
            aplngMeisaiKingakuSum_Soukei = aplngMeisaiKingakuSum_Soukei + CDbl(xDataTbl(IDX_GOUKEI_KIN, xIdx_r))
        End If
        If apblnHyojiTanka_Honbu Then
            aplngMeisaiHonbuKingakuSum_Soukei = aplngMeisaiHonbuKingakuSum_Soukei + CDbl(xDataTbl(IDX_HONBU_GOUKEI_KIN, xIdx_r))
        End If
        If apblnHyojiTanka_Tenpo Then
            aplngMeisaiTenpoKingakuSum_Soukei = aplngMeisaiTenpoKingakuSum_Soukei + CDbl(xDataTbl(IDX_TENPO_GOUKEI_KIN, xIdx_r))
        End If
        aplngMeisaiKingakuSum_Kouseihi = aplngMeisaiKingakuSum_Kouseihi + CDbl(xDataTbl(IDX_KOUSEI_HI, xIdx_r))
        aplngMeisaiHonbuKingakuSum_Kouseihi = aplngMeisaiHonbuKingakuSum_Kouseihi + CDbl(xDataTbl(IDX_HONBU_KOUSEI_HI, xIdx_r))
        aplngMeisaiTenpoKingakuSum_Kouseihi = aplngMeisaiTenpoKingakuSum_Kouseihi + CDbl(xDataTbl(IDX_TENPO_KOUSEI_HI, xIdx_r))

        '実績種別金額
        If apblnJisseki_Kingaku Then
            call asCreateMeisaiHeader()
            If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then
                xstrCsv = xstrCsv & "本部金額,"
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx ,xIdx_r) & ","
                    aplngMeisaiHonbuKingakuSum(xIdx) = aplngMeisaiHonbuKingakuSum(xIdx) + CDbl(xDataTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, xIdx_r))
                Next
                xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_GOUKEI_KIN,xIdx_r) & ","
                xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_KOUSEI_HI,xIdx_r)
                xstrCsv = xstrCsv & VbNewLine
                call asCreateMeisaiHeader()
                xstrCsv = xstrCsv & "店舗金額,"
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx ,xIdx_r) & ","
                    aplngMeisaiTenpoKingakuSum(xIdx) = aplngMeisaiTenpoKingakuSum(xIdx) + CDbl(xDataTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, xIdx_r))
                Next
                xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_GOUKEI_KIN,xIdx_r) & ","
                xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_KOUSEI_HI,xIdx_r)
                xstrCsv = xstrCsv & VbNewLine
            ElseIf apblnHyojiTanka_Honbu Then
                xstrCsv = xstrCsv & xKingaku_Label & ","
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx ,xIdx_r) & ","
                    aplngMeisaiHonbuKingakuSum(xIdx) = aplngMeisaiHonbuKingakuSum(xIdx) + CDbl(xDataTbl(IDX_HONBU_KEI_KINGAKU_01 + xIdx, xIdx_r))
                Next
                xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_GOUKEI_KIN,xIdx_r) & ","
                xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_KOUSEI_HI,xIdx_r)
                xstrCsv = xstrCsv & VbNewLine
            ElseIf apblnHyojiTanka_Tenpo Then
                xstrCsv = xstrCsv & xKingaku_Label & ","
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx ,xIdx_r) & ","
                    aplngMeisaiTenpoKingakuSum(xIdx) = aplngMeisaiTenpoKingakuSum(xIdx) + CDbl(xDataTbl(IDX_TENPO_KEI_KINGAKU_01 + xIdx, xIdx_r))
                Next
                xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_GOUKEI_KIN,xIdx_r) & ","
                xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_KOUSEI_HI,xIdx_r)
                xstrCsv = xstrCsv & VbNewLine
            Else
                xstrCsv = xstrCsv & "金額,"
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_KEI_KINGAKU_01 + xIdx ,xIdx_r) & ","
                    aplngMeisaiKingakuSum(xIdx) = aplngMeisaiKingakuSum(xIdx) + CDbl(xDataTbl(IDX_KEI_KINGAKU_01 + xIdx, xIdx_r))
                Next
                xstrCsv = xstrCsv & xDataTbl(IDX_GOUKEI_KIN,xIdx_r) & ","
                xstrCsv = xstrCsv & xDataTbl(IDX_KOUSEI_HI,xIdx_r)
                xstrCsv = xstrCsv & VbNewLine
            End If
        End If

        '実績種別数量
        If apblnJisseki_Suryo Then
            call asCreateMeisaiHeader()
            xstrCsv = xstrCsv & "数量,"
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & xDataTbl(IDX_KEI_SURYO_01 + xIdx ,xIdx_r) & ","
            Next
            xstrCsv = xstrCsv & CDbl(xDataTbl(IDX_GOUKEI_SURYO, xIdx_r))
            If apblnJisseki_Kingaku Then
                xstrCsv = xstrCsv & ","
            End If 
            xstrCsv = xstrCsv & VbNewLine
        End If

        '実績種別平均単価
        If apblnJisseki_Heikintanka Then
            call asCreateMeisaiHeader()
            If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then
                xstrCsv = xstrCsv & "平均本部単価,"
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_HONBU_HEIKIN_TANKA_01 + xIdx ,xIdx_r) & ","
                Next
                If apblnJisseki_Kingaku Then
                    xstrCsv = xstrCsv & ","
                End If 
                xstrCsv = xstrCsv & VbNewLine
                call asCreateMeisaiHeader()
                xstrCsv = xstrCsv & "平均店舗単価,"
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_HEIKIN_TANKA_01 + xIdx ,xIdx_r) & ","
                Next
                If apblnJisseki_Kingaku Then
                    xstrCsv = xstrCsv & ","
                End If 
                xstrCsv = xstrCsv & VbNewLine
            Else
                xstrCsv = xstrCsv & xHeikintanka_Label & ","
                For xIdx = 0 to aplngMonthCnt - 1
                    xstrCsv = xstrCsv & xDataTbl(xHeikintanka_Value + xIdx ,xIdx_r) & ","
                Next
                If apblnJisseki_Kingaku Then
                    xstrCsv = xstrCsv & ","
                End If 
                xstrCsv = xstrCsv & VbNewLine
            End If
        End If

        '合計行
        If xIdx_r = ubound(xDataTbl,2) Then
            asCreateGoukeiMeisai()
        ElseIf CStr(xDataTbl(IDX_TENPO_CODE,xIdx_r + 1)) <> CStr(xDataTbl(IDX_TENPO_CODE,xIdx_r)) or CStr(xDataTbl(IDX_BUMON_CODE,xIdx_r + 1)) <> CStr(xDataTbl(IDX_BUMON_CODE,xIdx_r)) Then
            asCreateGoukeiMeisai()
        ElseIf CStr(xDataTbl(IDX_TENPO_NAME,xIdx_r)) <> "総合計" and CStr(xDataTbl(IDX_TENPO_CODE,xIdx_r)) = "99999" and CStr(xDataTbl(IDX_TENPO_NAME,xIdx_r + 1)) = "総合計" Then
            asCreateGoukeiMeisai()
        End If
        xIdx_r = xIdx_r + 1
	    Response.Write xstrCsv
	    Response.flush
		xstrCsv=""
    loop


        
    Response.End

Sub asCreateMeisaiHeader()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiHeader()
'*  機能概要    : 明細の固定部出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    	xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_NAMEL,xIdx_r) & ","
        xstrCsv = xstrCsv & xDay & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_NAME,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_NAME,xIdx_r) & ","
        If aplngMeisaiTanni = CStr(P_CON_MEISAI_BUMON) or aplngMeisaiTanni = CStr(P_CON_MEISAI_TENPOBUMON) Then
            xstrCsv = xstrCsv & xDataTbl(IDX_BUMON_CODE,xIdx_r) & ","
            xstrCsv = xstrCsv & xDataTbl(IDX_BUMON_NAME,xIdx_r) & ","
        End If
        xstrCsv = xstrCsv & xDataTbl(IDX_SHOKUZAI_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_GENZAI_TANKA,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TANNI,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_SHOKUZAI_NAME,xIdx_r)
        If xDataTbl(IDX_KIKAKU,xIdx_r) <> "" Then
            xstrCsv = xstrCsv & "(" & xDataTbl(IDX_KIKAKU,xIdx_r) & ")"
        End If
        xstrCsv = xstrCsv & ","
End Sub

Sub asCreateTenpoGoukeiHeader()
'************************************************************************
'*  関数名      : Sub asCreateTenpoGoukeiHeader()
'*  機能概要    : 合計行の固定部出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    	xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_KIGYO_NAMEL,xIdx_r) & ","
        xstrCsv = xstrCsv & xDay & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_CHIKU_NAME,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_CODE,xIdx_r) & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_TENPO_NAME,xIdx_r) & ","
        If aplngMeisaiTanni = CStr(P_CON_MEISAI_BUMON) or aplngMeisaiTanni = CStr(P_CON_MEISAI_TENPOBUMON) Then
            xstrCsv = xstrCsv & xDataTbl(IDX_BUMON_CODE,xIdx_r) & ","
            xstrCsv = xstrCsv & xDataTbl(IDX_BUMON_NAME,xIdx_r) & ","
        End If
        xstrCsv = xstrCsv & ","
        xstrCsv = xstrCsv & ","
        xstrCsv = xstrCsv & ","
        xstrCsv = xstrCsv & xDataTbl(IDX_MEISAI_NAME,xIdx_r) & "合計,"
End Sub

Sub asCreateGoukeiMeisai()
'************************************************************************
'*  関数名      : Sub asCreateGoukeiMeisai()
'*  機能概要    : 合計行の出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    If apblnJisseki_Kingaku Then
        asCreateTenpoGoukeiHeader()
        If apblnHyojiTanka_Honbu and apblnHyojiTanka_Tenpo Then
            xstrCsv = xstrCsv & "本部金額,"
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum(xIdx) & ","
            Next
            xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum_Soukei & ","
            xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum_Kouseihi
            xstrCsv = xstrCsv & VbNewLine
            asCreateTenpoGoukeiHeader()
            xstrCsv = xstrCsv & "店舗金額,"
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum(xIdx) & ","
            Next
            xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum_Soukei & ","
            xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum_Kouseihi
        ElseIf apblnHyojiTanka_Honbu Then
            xstrCsv = xstrCsv & xKingaku_Label & ","
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum(xIdx) & ","
            Next
            xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum_Soukei & ","
            xstrCsv = xstrCsv & aplngMeisaiHonbuKingakuSum_Kouseihi
        ElseIf apblnHyojiTanka_Tenpo Then
            xstrCsv = xstrCsv & xKingaku_Label & ","
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum(xIdx) & ","
            Next
            xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum_Soukei & ","
            xstrCsv = xstrCsv & aplngMeisaiTenpoKingakuSum_Kouseihi
        Else
            xstrCsv = xstrCsv & "金額,"
            For xIdx = 0 to aplngMonthCnt - 1
                xstrCsv = xstrCsv & aplngMeisaiKingakuSum(xIdx) & ","
            Next
            xstrCsv = xstrCsv & aplngMeisaiKingakuSum_Soukei & ","
            xstrCsv = xstrCsv & aplngMeisaiKingakuSum_Kouseihi
        End If
        asClear()
        xstrCsv = xstrCsv & VbNewLine
    End If
End Sub

Sub asClear()
'************************************************************************
'*  関数名      : Sub asClear()
'*  機能概要    : 変数の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.9.3 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************
    ReDim aplngMeisaiKingakuSum(aplngMonthCnt - 1)
    ReDim aplngMeisaiHonbuKingakuSum(aplngMonthCnt - 1)
    ReDim aplngMeisaiTenpoKingakuSum(aplngMonthCnt - 1)
    For xIdx = 0 to aplngMonthCnt - 1
        aplngMeisaiKingakuSum(xIdx) = 0
        aplngMeisaiHonbuKingakuSum(xIdx) = 0
        aplngMeisaiTenpoKingakuSum(xIdx) = 0
    Next
    aplngMeisaiKingakuSum_Soukei = 0
    aplngMeisaiHonbuKingakuSum_Soukei = 0
    aplngMeisaiTenpoKingakuSum_Soukei = 0
    aplngMeisaiKingakuSum_Kouseihi = 0
    aplngMeisaiHonbuKingakuSum_Kouseihi = 0
    aplngMeisaiTenpoKingakuSum_Kouseihi = 0
End Sub

%>