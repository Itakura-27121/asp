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
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search_shokuzaiCount.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	'■変数宣言
	Dim apintResultCode     '結果コード
	
    '検索条件保持用
	Dim aplngKigyoCd        '企業CD
	Dim apintUnit           '発注分類設定単位
	Dim apintMishouFlg      '未承認フラグ（0:含まない 1:含む）

    '明細行条件用
	Dim apintGyotaiCd       '業態CD
	Dim apintTenpoCd        '店舗CD
    Dim apintHacchuBunruiCD '発注分類CD

    '抽出結果用
    Dim aplngShokuzaiCount  '食材件数

    Dim apstrWorkCreateDate 'ワーク作成日時

	'POSTされた値を取得
On Error Resume Next
    agstrLogName        = cfRequestToCStr("strLogName")

	aplngKigyoCd         = cfRequestToCLng("lngKigyoCd",0)
	apintUnit            = cfRequestToCLng("intUnit", P_CON_UNIT_GYOTAI)
    apintMishouFlg       = cfRequestToCLng("intMishou", 0) 

	apintGyotaiCd        = cfRequestToCLng("intGyotaiCd",0)
	apintTenpoCd         = cfRequestToCLng("intTenpoCd",0)
	apintHacchuBunruiCD  = cfRequestToCLng("intHacchuBunruiCd",0)

    apstrWorkCreateDate  = cfRequestToCStr("strWorkCreateDate")
On Error GoTo 0
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
	    Response.Clear()
	    Response.Write("err")
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
	    Response.Clear()
	    Response.Write("err")
		Response.End
	End If        
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResultCode
	Case P_CON_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_RESULT_SUCCESS	'検索成功
		Call asCreateHtml_Meisai_Search()
	End Select
	
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: 明細行単位の件数を取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
Sub asMeisai_Search_ajaxMain()

    '--------------------------------------------------------
    ' 食材件数を取得
    '--------------------------------------------------------
    If Not afGetShokuzaiCount() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' ワークの食材件数を更新
    '--------------------------------------------------------
    If Not afUpdateWorkTableShokuzaiCount() Then
        Exit Sub
    End If

End Sub

Function afGetShokuzaiCount()
'************************************************************************
'*  関数名      : Function afGetShokuzaiCount
'*  機能概要    : 食材件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
    Dim xColumn
    Dim xView
	Dim xSql
	Dim xParameterList
    Dim xDBResult
   
    afGetShokuzaiCount = False

    If apintUnit = P_CON_UNIT_GYOTAI Then
        xColumn = "業態CD"
        xView   = afGetGyotaiHacchuSqlSubQuery()
    Else
        xColumn = "店舗CD"
        xView   = afGetTenpoHacchuSqlSubQuery()
    End If
    
    Set xParameterList = New ParameterList
    
    '■SQL
    xSql = "SELECT " 
    xSql = xSql & " ISNULL(SUM(XVIEW.件数), 0) AS 件数"
    xSql = xSql & " FROM (" & xView & ") AS xView "
	xSql = xSql & " WHERE "	
	xSql = xSql & "     xView.企業CD = ? "
	xSql = xSql & "     AND xView." & xColumn & " = ? "
	xSql = xSql & "     AND xView.発注分類CD = ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
    If apintUnit = P_CON_UNIT_GYOTAI Then
        '発注分類設定単位が業態の場合
        Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)     '業態CD
    Else
        '発注分類設定単位が店舗の場合
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD
    End If
    Call xParameterList.AddNumeric(apintHacchuBunruiCD, 4, 0)   '発注分類CD

    If apstrComType = CON_SIIRE then
        '仕入先ログインの場合
        xSql = xSql & " AND xView.仕入先CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'ログイン企業CD
        xSql = xSql & " AND xView.半製品区分 = 0 "

        ' 企業未承認 = 含まないの場合      
        If apintMishouFlg = P_CON_UNAPPROVED_INCLUDE_NOT Then
            xSql = xSql & " AND xView.承認ﾌﾗｸﾞ = 1 "        
        End If
    Else
        xSql = xSql & " AND xView.承認ﾌﾗｸﾞ = 1 "
    End If
    
    '■SQL実行 
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShokuzaiCount(meisai_ajax_search_shokuzaiCount.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngShokuzaiCount = CLng(xDBResult.FirstData)
        apintResultCode = P_CON_RESULT_SUCCESS
    Case Else
        'SQL_NG & SQL_DATA_NONE
        apintResultCode = P_CON_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afGetShokuzaiCount = True
    
End Function

Function afUpdateWorkTableShokuzaiCount()
'************************************************************************
'*  関数名      : Function afUpdateWorkTableShokuzaiCount
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult

    afUpdateWorkTableShokuzaiCount = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE [WM_オーダーブックダウンロード_検索用]  "
    xSql = xSql & "SET "
    xSql = xSql & "    [件数] = ? "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [SESSIONID] = ? "
    xSql = xSql & "    AND [作成日時] = ? "
    xSql = xSql & "    AND [サーバー名] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [業態CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [発注分類CD] = ? "
    
    Call xParameterList.AddNumeric(aplngShokuzaiCount, 5, 0)    '件数
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)       'サーバー名
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD
    Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)         '業態CD
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(apintHacchuBunruiCD, 4, 0)   '発注分類CD

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkTableShokuzaiCount(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_SUCCESS
        afUpdateWorkTableShokuzaiCount = True
    Case Else
        'SQL_NG
        apintResultCode = P_CON_RESULT_ERROR
        afUpdateWorkTableShokuzaiCount = False
    End Select

    Set xParameterList = Nothing
    
End Function

'************************************************************************
'*  関数名　　: Sub asCreateHtml_Meisai_Search()
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
Sub asCreateHtml_Meisai_Search
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <%=aplngShokuzaiCount%>
<%
End Sub

Function afGetTenpoHacchuSqlSubQuery()
'************************************************************************
'*  関数名    : Function afGetTenpoHacchuSqlSubQuery()
'*  機能概要  : 店舗発注分類食材取得のサブクエリを生成
'*  引数      : 食材共通関数用引数オブジェクト
'*  戻り値    : 無し
'*  備考　　　:
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	Dim xSql
	Dim xObjArgument_Tenpo
	Set xObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
	xObjArgument_Tenpo.Select_KigyoItem = True
	xObjArgument_Tenpo.Select_ShiiresakiItem = True
	
    If apstrComType = CON_SIIRE then
	    '仕入先ログインの場合
	    xObjArgument_Tenpo.Condition_KigyoCd = aplngKigyoCd
	End If
	
    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    xSql = xSql & "		,COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.食材CD) AS 件数 "
    xSql = xSql & "		,1 AS 承認ﾌﾗｸﾞ "
    If apstrComType = CON_SIIRE then
	    '仕入先ログインの場合
        xSql = xSql & "		,VM_店舗使用食材一覧.仕入先CD "
        xSql = xSql & "		,VM_店舗使用食材一覧.半製品区分 "
	End If
    xSql = xSql & "	FROM M_ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "	INNER JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_Tenpo) & ") AS VM_店舗使用食材一覧 "
    xSql = xSql & "		ON VM_店舗使用食材一覧.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		AND VM_店舗使用食材一覧.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "		AND VM_店舗使用食材一覧.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    xSql = xSql & "		AND VM_店舗使用食材一覧.開始日 <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    xSql = xSql & "		AND VM_店舗使用食材一覧.終了日 > REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    xSql = xSql & "	    AND VM_店舗使用食材一覧.企業食材CD IS NOT NULL "    '使用不可食材を省く
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    If apstrComType = CON_SIIRE then
	    '仕入先ログインの場合
        xSql = xSql & "		,VM_店舗使用食材一覧.仕入先CD "
        xSql = xSql & "		,VM_店舗使用食材一覧.半製品区分 "
	End If
    
    If apstrComType = CON_HONBU Or apstrComType = CON_TENPO then
        '企業ログイン時は未承認食材は検索不要
        xSql = xSql & "	UNION "
        xSql = xSql & "	SELECT "
        xSql = xSql & "		M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "		,COUNT(M_ｵｰﾀﾞﾌﾞｯｸ.食材CD) AS 件数 "
        xSql = xSql & "		,0 AS 承認ﾌﾗｸﾞ "
        If apstrComType = CON_SIIRE then
	        '仕入先ログインの場合
            xSql = xSql & "		,M_業者企業食材.業者CD AS 仕入先CD "
            xSql = xSql & "		,0 AS 半製品区分 "
	    End If
        xSql = xSql & "	FROM M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "	INNER JOIN M_業者企業食材 "
        xSql = xSql & "	    ON M_業者企業食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "	    AND M_業者企業食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "	    AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
        xSql = xSql & "	    AND ISNULL(M_業者企業食材.企業食材CD, '') <>'' "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "		,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        If apstrComType = CON_SIIRE then
	        '仕入先ログインの場合
            xSql = xSql & "		,M_業者企業食材.業者CD "
	    End If
	End If
    
    '生成SQLを返却
	afGetTenpoHacchuSqlSubQuery = xSql
	
End Function

Function afGetGyotaiHacchuSqlSubQuery()
'************************************************************************
'*  関数名    : Function afGetGyotaiHacchuSqlSubQuery()
'*  機能概要  : 業態発注分類食材取得のサブクエリを生成
'*  引数      : 食材共通関数用引数オブジェクト
'*  戻り値    : 無し
'*  備考      : 
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
	Dim xSql
	Dim xObjArgument_Gyotai
	Set xObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
	xObjArgument_Gyotai.Select_KigyoItem = True
	xObjArgument_Gyotai.Select_ShiiresakiItem = True

    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    xSql = xSql & "		,COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD) AS 件数 "
    xSql = xSql & "		,1 AS 承認ﾌﾗｸﾞ " 
    If apstrComType = CON_SIIRE then
	    '仕入先ログインの場合
        xSql = xSql & "     ,CASE WHEN VM_業態使用食材一覧.新仕入先開始日 > REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
        xSql = xSql & "		        THEN VM_業態使用食材一覧.仕入先CD "
        xSql = xSql & "		      ELSE VM_業態使用食材一覧.新仕入先CD "
        xSql = xSql & "		 END AS 仕入先CD "
        xSql = xSql & "		,VM_業態使用食材一覧.半製品区分 "
	End If
    xSql = xSql & "	FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "	INNER JOIN (" & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_Gyotai) & ") AS VM_業態使用食材一覧 "
    xSql = xSql & "		ON VM_業態使用食材一覧.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		AND VM_業態使用食材一覧.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & "		AND VM_業態使用食材一覧.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    If apstrComType = CON_SIIRE then
	    '仕入先ログインの場合
        xSql = xSql & "     ,CASE WHEN VM_業態使用食材一覧.新仕入先開始日 > REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
        xSql = xSql & "		        THEN VM_業態使用食材一覧.仕入先CD "
        xSql = xSql & "		      ELSE VM_業態使用食材一覧.新仕入先CD "
        xSql = xSql & "		 END "
        xSql = xSql & "		,VM_業態使用食材一覧.半製品区分 "
	End If

    If apstrComType = CON_HONBU Or apstrComType = CON_TENPO then
        '企業ログイン時は未承認食材は検索不要
        xSql = xSql & "	UNION "	
        xSql = xSql & "	SELECT DISTINCT "
        xSql = xSql & "		M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "		,COUNT(M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD) AS 件数 "
        xSql = xSql & "		,0 AS 承認ﾌﾗｸﾞ " 
        If apstrComType = CON_SIIRE then
	        '仕入先ログインの場合
            xSql = xSql & "		,M_業者企業食材.業者CD AS 仕入先CD "
            xSql = xSql & "		,0 AS 半製品区分 "
	    End If
        xSql = xSql & "	FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "	INNER JOIN M_業者企業食材 "
        xSql = xSql & "	    ON M_業者企業食材.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "	    AND M_業者企業食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "	    AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
        xSql = xSql & "	    AND ISNULL(M_業者企業食材.企業食材CD, '') <>'' "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "		,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        If apstrComType = CON_SIIRE then
	        '仕入先ログインの場合
            xSql = xSql & "     ,M_業者企業食材.業者CD "
	    End If
	End If

    '生成SQLを返却
	afGetGyotaiHacchuSqlSubQuery = xSql
	
End Function
%>
