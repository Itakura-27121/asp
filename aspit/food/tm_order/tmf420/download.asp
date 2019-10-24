<%@ Language=VBScript %>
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->

<!--#INCLUDE FILE="../tmf420/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理ASP
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev XX.XX.XX ？？？？ by ？？
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************

    '■変数宣言
    Dim xstrSessionID
    Dim xstrWkCreateTime
    Dim xTankaSecondFlg     '２価目以降表示ﾌﾗｸﾞ
    Dim apintDefault_ErrCd
    
    Dim xSql
	Dim xParameterList
	Dim objCommand
	Dim xColCount
	
	Dim xDownNm
	Dim xHeader
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
    
    'Postされた値を取得
    apstrLogName     = cfRequestToCStr("hidLogName")
    xstrSessionID    = cfRequestToCStr("hidSessionID")
    xstrWkCreateTime = cfRequestToCStr("hidCreateTime")
    xTankaSecondFlg  = cfRequestToCLng("hidTankaSecondFlg",0)
    
    xDownNm = "syoninrireki"

    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
	    apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
	%>
	<!--#INCLUDE FILE="../tmf420/error.asp"-->
	
	<%	Response.End
	End If
	
    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
	'◆ヘッダーの取得
    xHeader = " ｽﾃｰﾀｽ"
    xHeader = xHeader & " ,企業食材コード"
    xHeader = xHeader & " ,企業食材名称"
    xHeader = xHeader & " ,業者食材名称"
    xHeader = xHeader & " ,規格"
    xHeader = xHeader & " ,承認ID"
    xHeader = xHeader & " ,承認日時"
    xHeader = xHeader & " ,確認ID"
    xHeader = xHeader & " ,確認日時"
    xHeader = xHeader & " ,本部単価"
    xHeader = xHeader & " ,店舗単価"
    xHeader = xHeader & " ,新単価開始日"
    xHeader = xHeader & " ,本部新単価"
    xHeader = xHeader & " ,店舗新単価"
    xHeader = xHeader & " ,発注入数"
    xHeader = xHeader & " ,発注単位"
    xHeader = xHeader & " ,単価単位"
    xHeader = xHeader & " ,仕入先変更日時"
    If xTankaSecondFlg = 1 Then
        '--２価目
        xHeader = xHeader & " ,本部単価2"
        xHeader = xHeader & " ,店舗単価2"
        xHeader = xHeader & " ,新単価開始日2"
        xHeader = xHeader & " ,本部新単価2"
        xHeader = xHeader & " ,店舗新単価2"
        xHeader = xHeader & " ,発注入数2"
        xHeader = xHeader & " ,発注単位2"
        '--３価目
        xHeader = xHeader & " ,本部単価3"
        xHeader = xHeader & " ,店舗単価3"
        xHeader = xHeader & " ,新単価開始日3"
        xHeader = xHeader & " ,本部新単価3"
        xHeader = xHeader & " ,店舗新単価3"
        xHeader = xHeader & " ,発注入数3"
        xHeader = xHeader & " ,発注単位3"
    End If
	
	
	'◆明細の取得
	 Set xParameterList = New ParameterList
	 
	xSql = " SELECT "
	'**取得項目**=============================================================================================
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN [ステータス] = 0 THEN '新規' "
    xSql = xSql & " WHEN [ステータス] = 1 THEN '更新' "
    xSql = xSql & " WHEN [ステータス]= 2 THEN '承認済' "
    xSql = xSql & " WHEN [ステータス] = 3 THEN '確認済' "
    xSql = xSql & " ELSE  '却下' END AS ステータス "
	xSql = xSql & ",'[' + [企業食材CD] + ']' "
	xSql = xSql & ",[企業食材名称] "
	xSql = xSql & ",[業者食材名称] "
	xSql = xSql & ",[規格] "
	xSql = xSql & ",[承認ID] "
	xSql = xSql & ",[承認日時] "
	xSql = xSql & ",[確認ID] "
	xSql = xSql & ",[確認日時] "
	'--１価目
	xSql = xSql & ",[本部旧単価] "
	xSql = xSql & ",CASE "
	xSql = xSql & " WHEN [店舗旧単価適用区分] = 2 THEN [店舗旧単価] "
	xSql = xSql & " WHEN [店舗旧単価適用区分] = 1 THEN [本部旧単価] + [店舗旧単価] "
	xSql = xSql & " ELSE ([本部旧単価] + ([本部旧単価] * [店舗旧単価]/100)) END AS 店舗旧単価 "
	xSql = xSql & ",[新単価開始日] "
	xSql = xSql & ",[本部新単価] "
	xSql = xSql & ",CASE "
	xSql = xSql & " WHEN [店舗新単価適用区分] = 2 THEN [店舗新単価] "
	xSql = xSql & " WHEN [店舗新単価適用区分] = 1 THEN [本部新単価] + [店舗新単価] "
	xSql = xSql & " ELSE ([本部新単価] + ([本部新単価] * [店舗新単価]/100)) END AS 店舗新単価 "
	xSql = xSql & ",[発注入数] "
	xSql = xSql & ",[発注単位名称] "
	xSql = xSql & ",[単価単位名称] "
	xSql = xSql & ",[仕入先変更日時] "
	If xTankaSecondFlg = 1 Then
	    '--２価目
	    xSql = xSql & ",[本部旧単価2] "
	    xSql = xSql & ",CASE "
	    xSql = xSql & " WHEN [本部旧単価2] Is Null THEN [店舗旧単価2] "
	    xSql = xSql & " ELSE ( "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN [店舗旧単価適用区分2] = 2 THEN [店舗旧単価2] "
	    xSql = xSql & " WHEN [店舗旧単価適用区分2] = 1 THEN [本部旧単価2] + [店舗旧単価2] "
	    xSql = xSql & " ELSE ([本部旧単価2] + ([本部旧単価2] * [店舗旧単価2]/100)) END "
	    xSql = xSql & " ) END AS 店舗旧単価2 "
	    xSql = xSql & ",[新単価開始日2] "
	    xSql = xSql & ",[本部新単価2] "
	    xSql = xSql & ",CASE "
	    xSql = xSql & " WHEN [本部新単価2] Is Null THEN [店舗新単価2] "
	    xSql = xSql & " ELSE ( "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN [店舗新単価適用区分2] = 2 THEN [店舗新単価2] "
	    xSql = xSql & " WHEN [店舗新単価適用区分2] = 1 THEN [本部新単価2] + [店舗新単価2] "
	    xSql = xSql & " ELSE ([本部新単価2] + ([本部新単価2] * [店舗新単価2]/100)) END "
	    xSql = xSql & " ) END AS 店舗新単価2 "
        xSql = xSql & ",[発注入数2] "
        xSql = xSql & ",[発注単位名称2] "
        '--３価目
	    xSql = xSql & ",[本部旧単価3] "
	    xSql = xSql & ",CASE "
	    xSql = xSql & " WHEN [本部旧単価3] Is Null THEN [店舗旧単価3] "
	    xSql = xSql & " ELSE ( "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN [店舗旧単価適用区分3] = 2 THEN [店舗旧単価3] "
	    xSql = xSql & " WHEN [店舗旧単価適用区分3] = 1 THEN [本部旧単価3] + [店舗旧単価3] "
	    xSql = xSql & " ELSE ([本部旧単価3] + ([本部旧単価3] * [店舗旧単価3]/100)) END "
	    xSql = xSql & " ) END AS 店舗旧単価3 "
	    xSql = xSql & ",[新単価開始日3] "
	    xSql = xSql & ",[本部新単価3] "
	    xSql = xSql & ",CASE "
	    xSql = xSql & " WHEN [本部新単価3] Is Null THEN [店舗新単価3] "
	    xSql = xSql & " ELSE ( "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN [店舗新単価適用区分3] = 2 THEN [店舗新単価3] "
	    xSql = xSql & " WHEN [店舗新単価適用区分3] = 1 THEN [本部新単価3] + [店舗新単価3] "
	    xSql = xSql & " ELSE ([本部新単価3] + ([本部新単価3] * [店舗新単価3]/100)) END "
	    xSql = xSql & " ) END AS 店舗新単価3 "
        xSql = xSql & ",[発注入数3] "
        xSql = xSql & ",[発注単位名称3] "
    End If
    
    '**From句**=================================================================================
    xSql = xSql & " FROM "
    xSql = xSql & " WTM_業者企業食材_承認履歴 "
    
    '**WHERE条件**=======================================================================================
    xSql = xSql & " WHERE "
    xSql = xSql & " [SESSIONID] = ? "
        Call xParameterList.AddVarchar(xstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & " [作成日時] = ? "
        Call xParameterList.AddVarchar(xstrWkCreateTime,19)	    '作成日時…Varchar(19)
       
    '**表示順**=======================================================================================
	xSql = xSql & " ORDER BY "		
    xSql = xSql & " [企業食材CD] "
    xSql = xSql & ",[更新日時] DESC "
	
    'コマンドオブジェクト取得
On Error Resume Next    'Require For Download. （ダウンロード処理のため必要）
	Set objCommand = cfGetADODBCommand_Param(xSql, xParameterList, "(download.asp)", apstrLogName, apblnConst_DebugMode)
	'SQL発行
	Set objRS = objCommand.Execute    'Require For Download. （ダウンロード処理のため必要）
	
	If err<>0 Then
		'DBアクセスエラー
		Call csOutputSqlLog_Param(err.number, err.Description, "(download.asp)", xSql, xParameterList, "Error", apstrLogName, True)
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Set objCommand = Nothing
	%>
	<!--#INCLUDE FILE="../tmf420/error.asp"-->
	
	<%
		Response.End()
	End If
    
	
	Set xParameterList = Nothing
	
    
    
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------

    
    Response.Clear()
 	Response.AddHeader "Content-Disposition","filename=" & xDownNm & ".csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ヘッダー出力
	Response.Write xHeader & vbCrLf
	
	'明細行出力
	If objRS.EOF Then
		'データ無し
	Else
		xColCount = objRS.Fields.Count
		Do Until objRS.EOF
			Response.Write afReadLine(xColCount, vbCrLf)
			objRS.MoveNext
		Loop
	End If
	objRS.Close
	Set objCommand = Nothing
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Response.End()

Function afReadLine(ByVal vColCount, ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : Sub afReaLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行有り）
'*  備考        : グローバル変数objRSを利用
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
	Dim xCol
	Dim xBuf
	xBuf = ""
	For xCol = 0 To vColCount - 1
		If xCol > 0 Then
			xBuf = xBuf & ","
		End If
		xBuf = xBuf & objRS(xCol)
	Next
	afReadLine = xBuf & vstrLineEnd
End Function

%>