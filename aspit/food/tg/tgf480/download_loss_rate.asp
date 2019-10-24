<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_html.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_js.asp"-->

<%
Response.Clear()
'************************************************************************
'*  ファイル名  : download_loss_rate.asp
'*  機能概要    : 「ロス率」ダウンロード処理時のsubmit処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'************************************************************************
	'検索画面での指定条件
    Dim apintShukeiFlg			'集計ﾌﾗｸﾞ
    Dim apintHyojijun			'表示順 
    Dim apintSortMode			'ソート順 昇順or降順
    
     '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("hidDown_strLogName")
    apintMeisaiGyoKbn			= apRequestDataMap.GetInt("hidDown_intMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
    apintMeisaiValueKbn			= apRequestDataMap.GetInt("hidDown_intMeisaiValueKbn", 1)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("hidDown_strWorkCreateDate", cfSetDatetime())
    apintShukeiFlg				= apRequestDataMap.GetInt("hidDown_intShukeiFlg", 0)
    apintHyojijun				= apRequestDataMap.GetInt("hidDown_intHyojijun", 0)
    apstrKigyoShokuzaiCd		= apRequestDataMap.GetStr("hidDown_strKigyoShokuzaiCd")
    apintTenpoCd				= apRequestDataMap.GetInt("hidDown_intTenpoCd", 0)
    apintBumonCd				= apRequestDataMap.GetInt("hidDown_intBumonCd", 0)
    apintLossRateKbn			= apRequestDataMap.GetInt("hidDown_intLossRateKbn",0)
	aplngLossRate				= apRequestDataMap.GetLng("hidDown_intLossRate", null)
	apintLossRateBorderKbn		= apRequestDataMap.GetInt("hidDown_intLossRateBorderKbn",0)
    apintMinusLossRateFlg		= apRequestDataMap.GetLng("hidDown_intMinusLossRateFlg", 1)
    apintSortMode				= apRequestDataMap.GetInt("hidDown_intSortMode", 0)
    apstrShiteiKikan			= apRequestDataMap.GetStr("hidDown_strTargetDate")
    apstrTargetHeaderName		= apRequestDataMap.GetStr("hidDown_strTargetHeaderName")

    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    apblnValueMoney  = (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND)
    apblnValueAmount = (apintMeisaiValueKbn =P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND)
    apblnDispTanka   = (apblnValueMoney And  apintShukeiFlg = 0)
    apblnDispUnit    = (apintMeisaiGyoKbn  = P_CON_KBN_MEISAI_GYO_SHOKUZAI  And apblnValueAmount) _
                    Or (apintMeisaiGyoKbn  = P_CON_KBN_MEISAI_GYO_TENPOBUMON And apblnValueAmount And apintShukeiFlg = 0)

    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
	' ダウンロード用データ抽出
	'--------------------------------------------------
    If Not afGetDownloadMeisai() Then
        asCreateHtml_Default()
        Response.End
    End If
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------
	Call asCreateHTTPResponse()
 
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Response.End()

Function afGetDownloadMeisai()
'************************************************************************
'*  関数名      : afGetDownloadMeisai()
'*  機能概要    : ダウンロード用データ抽出
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xResultCode
    	
	afGetDownloadMeisai = False
	
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT SUBTABLE.企業CD"
    xSql = xSql & "       , M_企業.企業略称 "
    xSql = xSql & "       , ? "
    xSql = xSql & "       , ? "
    Call xParameterList.AddVarchar(apstrShiteiKikan, 70) '指定期間, varchar(70)
	Call xParameterList.AddVarchar(apstrTargetHeaderName, 100)	'対象ヘッダー項目名, varchar(100)
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
		xSql = xSql & " , '[' + 企業食材CD + ']'"
		xSql = xSql & " , 企業食材名称"
	Else
  '【食材行区分:店舗部門明細】
		xSql = xSql & " , SUBTABLE.店舗CD"
		xSql = xSql & " , SUBTABLE.店舗名称"
		xSql = xSql & " , 部門CD "
		xSql = xSql & " , 部門名称 "
	End If
	If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
		xSql = xSql & "     , CASE WHEN ロス管理対象区分 = 1"
		xSql = xSql & "            THEN '棚ロス・廃棄ロス' "
		xSql = xSql & "            WHEN  ロス管理対象区分 = 2"
		xSql = xSql & "            THEN '廃棄ロスのみ' "
		xSql = xSql & "            ELSE '' "
		xSql = xSql & "       END ロス管理対象区分 "
    End If
	If apblnDispTanka Then
		xSql = xSql & " , ROUND(単価,1)"
	ElseIf apblnDispUnit Then
		xSql = xSql & " , 単位"
	End If
    If apblnValueMoney Then
  '【明細値区分:金額】
		xSql = xSql & " , ROUND(売上出庫計,0)"
		xSql = xSql & " , ROUND(生産出庫計,0)"
		xSql = xSql & " , ROUND(廃棄出庫計,0)"
		xSql = xSql & " , ROUND(棚卸出庫計,0)"
		xSql = xSql & " , ROUND(出庫計,0)"
		xSql = xSql & " , ROUND(ロス計,0)"
	Else
  '【明細値区分:数量】
		xSql = xSql & " , ROUND(売上出庫計,3)"
		xSql = xSql & " , ROUND(生産出庫計,3)"
		xSql = xSql & " , ROUND(廃棄出庫計,3)"
		xSql = xSql & " , ROUND(棚卸出庫計,3)"
		xSql = xSql & " , ROUND(出庫計,3)"
		xSql = xSql & " , ROUND(ロス計,3)"
	End If
	xSql = xSql & "     , ROUND(ロス率,1)"
	xSql = xSql & " FROM( "
	xSql = xSql & afGetSqlLossRate(apintMeisaiGyoKbn, apintMeisaiValueKbn, apintShukeiFlg, cfIIf(apintTenpoCd=0,"",apintTenpoCd), cfIIf(apintTenpoCd=0,"",apintBumonCd), apstrKigyoShokuzaiCd, apintHyojijun, apintSortMode, 0, Session.SessionId, apstrWorkCreateDate, cfGetServerName(), xParameterList)
	xSql = xSql & " )  AS SUBTABLE "
	xSql = xSql & " LEFT JOIN M_企業 "
	xSql = xSql & "        ON  SUBTABLE.企業CD = M_企業.企業CD "
	If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
		Select Case apintHyojijun
		Case P_CON_KBN_SORT_SHOKUZAICD
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.企業食材CD "
		Case P_CON_KBN_SORT_LOSS_COUNT
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス計 "
		Case P_CON_KBN_SORT_LOSS_RATE
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス率 "
		Case P_CON_KBN_SORT_SHUKKO_COUNT
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.出庫計 "
		Case P_CON_KBN_SORT_HAIKI_SHUKKO
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.廃棄出庫計 "
		Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.棚卸出庫計 "
		End Select

	Else
  '【食材行区分:店舗部門明細】
	Select Case apintHyojijun
		Case P_CON_KBN_SORT_SHOKUZAICD
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.店舗CD "
		Case P_CON_KBN_SORT_LOSS_COUNT
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス計 "
		Case P_CON_KBN_SORT_LOSS_RATE
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス率 "
		Case P_CON_KBN_SORT_SHUKKO_COUNT
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.出庫計 "
		Case P_CON_KBN_SORT_HAIKI_SHUKKO
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.廃棄出庫計 "
		Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
			xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.棚卸出庫計 "
		End Select
	End If

	If apintSortMode = 1 Then
		xSql = xSql & " DESC "
	End If


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrDataTbl, "afGetDownloadMeisai(download_loss_rate.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    	afGetDownloadMeisai = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select	

	Set xParameterList = Nothing
	
End Function


Sub asCreateHTTPResponse()
 '************************************************************************
'*  関数名      : Sub asCreateHTTPResponse()
'*  機能概要    : HTTPレスポンスの生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'************************************************************************
	Dim xstrHeader  'ヘッダー項目
	Dim xstrCsv  '明細項目
    Dim xIdx

    Response.Clear()
 	Response.AddHeader "Content-Disposition","filename= ロス率.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	'--------------------------------------------------
	'ヘッダー出力
	'--------------------------------------------------
	xstrHeader = ""
	xstrHeader = xstrHeader & "企業CD"
	xstrHeader = xstrHeader & ",企業名"
	xstrHeader = xstrHeader & ",指定期間"
	If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        xstrHeader = xstrHeader & ",対象店舗(部門)"
        xstrHeader = xstrHeader & ",企業食材CD"
        xstrHeader = xstrHeader & ",企業食材名"
    Else
        xstrHeader = xstrHeader & ",対象食材"
        xstrHeader = xstrHeader & ",店舗CD"
        xstrHeader = xstrHeader & ",店舗名"
        xstrHeader = xstrHeader & ",部門CD"
        xstrHeader = xstrHeader & ",部門名"
    End If
	If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
    	xstrHeader = xstrHeader & ",ロス管理対象区分"
    End If
	If apblnDispTanka Then
		xstrHeader = xstrHeader & ",評価単価"
	ElseIf apblnDispUnit Then
		xstrHeader = xstrHeader & ",単位"
	End If
    If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Then
  '【明細値区分:金額】
		xstrHeader = xstrHeader & ",売上出庫金額"
		xstrHeader = xstrHeader & ",生産出庫金額"
		xstrHeader = xstrHeader & ",廃棄出庫金額"
		xstrHeader = xstrHeader & ",棚卸出庫金額"
		xstrHeader = xstrHeader & ",出庫金額計"
		xstrHeader = xstrHeader & ",ﾛｽ金額"
		xstrHeader = xstrHeader & ",ﾛｽ率"
    Else
  '【明細値区分:数量】
		xstrHeader = xstrHeader & ",売上出庫数"
		xstrHeader = xstrHeader & ",生産出庫数"
		xstrHeader = xstrHeader & ",廃棄出庫数"
		xstrHeader = xstrHeader & ",棚卸出庫数"
		xstrHeader = xstrHeader & ",出庫数計"
		xstrHeader = xstrHeader & ",ﾛｽ数"
		xstrHeader = xstrHeader & ",ﾛｽ率"
	End If
	
    Response.Write xstrHeader & vbCrLf
	
	'--------------------------------------------------
	'明細行出力
	'--------------------------------------------------
	For xIdx = 0 To Ubound(aparrDataTbl,2)
	    xstrCsv = xstrCsv & aparrDataTbl(0,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(1,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(2,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(3,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(4,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(5,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(6,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(7,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(8,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(9,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(10,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(11,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(12,xIdx)
	    xstrCsv = xstrCsv & "," & aparrDataTbl(13,xIdx)
	    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
	  '【明細行区分:食材明細】
	    	If apblnDispTanka Or apblnDispUnit Then
		        xstrCsv = xstrCsv & "," & aparrDataTbl(14,xIdx)
			End If
	    Else
		    xstrCsv = xstrCsv & "," & aparrDataTbl(14,xIdx)
	    	If apblnDispTanka Or apblnDispUnit Then
		        xstrCsv = xstrCsv & "," & aparrDataTbl(15,xIdx)
			End If
	    End If
	    xstrCsv = xstrCsv & vbCrLf
	    Response.Write xstrCsv
	    Response.flush
        xstrCsv=""
	Next
	
End Sub
%>