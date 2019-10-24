<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../thr060/const.asp"-->
<!--▼エラー表示用-->
<!--#INCLUDE FILE="../thr060/default_html.asp"-->
<!--#INCLUDE FILE="../thr060/default_js.asp"-->
<!--#INCLUDE FILE="../thr060/default_vbs.asp"-->
<!--#INCLUDE FILE="../thr060/meisai_html.asp"-->
<!--#INCLUDE FILE="../thr060/meisai_js.asp"-->
<!--#INCLUDE FILE="../thr060/meisai_vbs.asp"-->
<%
    '■変数宣言
    Dim xstrSessionID
    Dim xstrSystemDate
    Dim xintDayKbn
    Dim xintHaisouFlg
    Dim xintOutputKbn
    
    Dim xSql
	Dim xSql2
	Dim xParameterList
	Dim xintTempCnt
	Dim xDataTbl()
	Dim xDownNm
	Dim xHeader
	Dim xstrCsv    
	Dim xIdx_c
	Dim xIdx_r 
    Dim xShiteibiNm
    
    'Postされた値を取得
    xstrSessionID = Request("hidSessionID")
    xstrSystemDate = Request("hidSystemDate")
    xintDayKbn = Cint(Request("hidDay"))
    xintHaisouFlg = Cint(Request("hidHaisouFlg"))
    xintOutputKbn = Cint(Request("hidOutputKbn"))
    
    Select Case xintDayKbn
    Case P_CON_DAY_SYUKKA
         xShiteibiNm = "出荷予定日"
    Case P_CON_DAY_JUCHU
        xShiteibiNm = "受注日"
    Case P_CON_DAY_NOUHIN
        xShiteibiNm = "納品日"
    End Select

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
    
    Select Case xintOutputKbn
    Case P_CON_OUTPUT_TENPO
        '◆出力区分・店舗別の場合◆
    
        xHeader = xShiteibiNm & ",配送部門CD,配送部門名称"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xHeader = xHeader & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xHeader = xHeader & ",店舗CD,店舗名称,部門CD,部門名称,科目CD,科目名称,納品日,食材CD,食材名称,規格,入数,数量,発注単位"
        
        xSql = " SELECT " & xShiteibiNm & ",配送部門CD,配送部門名"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql = xSql & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xSql = xSql & ",店舗CD,店舗名,部門CD,部門名称,科目CD,科目名称,納品日 as 納品日2,食材CD,食材名,規格,入数,数量,単位"
        
        xSql2 = " ORDER BY 配送部門CD"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql2 = xSql2 & ",配送ﾊﾟﾀｰﾝCD"
        End If    
        xSql2 = xSql2 & ",店舗CD,部門CD,科目CD,納品日,食材CD"
        
    Case P_CON_OUTPUT_SYOKUZAI
        '◆出力区分・食材別の場合◆
        
        xHeader = xShiteibiNm & ",配送部門CD,配送部門名称"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xHeader = xHeader & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xHeader = xHeader & ",科目CD,科目名称,食材CD,食材名称,規格,入数,数量,発注単位,納品日,店舗CD,店舗名称,部門CD,部門名称"
        
        xSql = " SELECT " & xShiteibiNm & ",配送部門CD,配送部門名"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql = xSql & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xSql = xSql & ",科目CD,科目名称,食材CD,食材名,規格,入数,数量,単位,納品日 as 納品日2,店舗CD,店舗名,部門CD,部門名称"
        
        xSql2 = " ORDER BY 配送部門CD"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql2 = xSql2 & ",配送ﾊﾟﾀｰﾝCD"
        End If    
        xSql2 = xSql2 & ",科目CD,食材CD,納品日,店舗CD,部門CD"
       
    Case P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI
        '◆出力区分・食材別（店舗明細無）の場合◆
        xHeader = xShiteibiNm & ",配送部門CD,配送部門名称"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xHeader = xHeader & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xHeader = xHeader & ",納品日,食材CD,食材名称,規格,入数,数量,発注単位"	
        
        xSql = " SELECT " & xShiteibiNm & ",配送部門CD,配送部門名"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql = xSql & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xSql = xSql & ",納品日 as 納品日2,食材CD,食材名,規格,入数,Sum(数量),単位"
        
        xSql2 = " GROUP BY "& xShiteibiNm & ", 配送部門CD,配送部門名"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql2 = xSql2 & ",配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
        End If
        xSql2 = xSql2 & ",納品日,食材CD,食材名,規格,入数,単位"  
        xSql2 = xSql2 & " ORDER BY 配送部門CD"
        If xintHaisouFlg = P_CON_NOT_SYUYAKU Then
            '配送ﾊﾟﾀｰﾝ単位での集約がない場合
            xSql2 = xSql2 & ",配送ﾊﾟﾀｰﾝCD"
        End If    
        xSql2 = xSql2 & ",納品日,食材CD"
    
    End Select 
     
    xSql = xSql & " FROM SVH_本部受注照会"
	xSql = xSql & " WHERE SESSIONID = ? "
	    Call xParameterList.AddVarchar(xstrSessionID, 20)
	xSql = xSql & " AND 作成日時= ? "
	    Call xParameterList.AddVarchar(xstrSystemDate, 19)
	xSql = xSql & xSql2
	
	If cfMkArraySearchData_Param(xSql, xParameterList, xintTempCnt, xDataTbl, "asDownload(download.asp)","thr060", apblnConst_DebugMode) <> SQL_SUCCESS Then
		Set xParameterList = Nothing
		Call asInitialize_Default(P_CON_ERR_CODE_ERROR_ELSE)
		Response.End				
	End If
	
	Set xParameterList = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, xstrSystemDate)
	End If
	
	
	'--------------------------------------------------
	' ダウンロード処理
	'--------------------------------------------------
	
	xDownNm = "honbujuchu"

    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
 	Response.AddHeader "Content-Disposition","filename=" & xDownNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	xstrCsv = ""
	'ﾍｯﾀﾞｰ出力
    xstrCsv = xHeader & VbNewLine
	
	'明細行出力
	xIdx_r = 0
    Do until xIdx_r > ubound(xDataTbl,2)
		for xIdx_c = 0 to ubound(xDataTbl,1) - 1
			xstrCsv = xstrCsv & xDataTbl(xIdx_c,xIdx_r) & ","
        next
        xstrCsv = xstrCsv & xDataTbl(xIdx_c,xIdx_r) & VbNewLine
        xIdx_r = xIdx_r + 1
	    Response.Write xstrCsv
	    Response.flush
		xstrCsv=""
    loop
    
    Response.End


%>