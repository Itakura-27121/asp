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
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : download_ajax.asp
'*  機能概要    : ダウンロード処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　    : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
	'■変数宣言
	Dim apintResultCode     '結果コード
	
    '検索条件保持用
	Dim aplngKigyoCd            '企業CD
	Dim apintUnit               '発注分類設定単位
    Dim apintRegistrationStatus '登録状況(1:使用可能な全食材 2:各発注分類に登録されている食材)
	Dim apintMishouFlg          '未承認フラグ（0:含まない 1:含む）

    '明細行条件用
	Dim apintGyotaiCd       '業態CD
	Dim apintTenpoCd        '店舗CD
    Dim apintHacchuBunruiCD '発注分類CD

    Dim apstrWorkCreateDate 'ワーク作成日時

On Error Resume Next
	'POSTされた値を取得
    agstrLogName            = cfRequestToCStr("strLogName")

    '検索条件保持用
	aplngKigyoCd            = cfRequestToCLng("lngKigyoCd",0)
	apintUnit               = cfRequestToCLng("intUnit", P_CON_UNIT_GYOTAI)
    apintRegistrationStatus = cfRequestToCLng("intRegistrationStatus", P_CON_STATUS_ALL)
    apintMishouFlg          = cfRequestToCLng("intMishou", 0) 

    '明細行条件用
	apintGyotaiCd           = cfRequestToCLng("intGyotaiCd",0)
	apintTenpoCd            = cfRequestToCLng("intTenpoCd",0)
	apintHacchuBunruiCD     = cfRequestToCLng("intHacchuBunruiCd",0)

    'ワーク作成日時を取得、1回目のajaxで現在日時をセット
    apstrWorkCreateDate  = cfNullToDefault(cfRequestToCStr("strWorkCreateDate"),cfSetDatetime())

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
'*  関数名    : Sub asMeisai_Search_ajaxMain()
'*  機能概要  : メイン処理
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
Sub asMeisai_Search_ajaxMain()

    '--------------------------------------------------------
    ' 検索結果を全てワークテーブルに登録
    '--------------------------------------------------------
    If Not afInsertWork_Download() Then
        Exit Sub
    End If

    apintResultCode = P_CON_RESULT_SUCCESS

End Sub

Function afInsertWork_Download()
'************************************************************************
'*  関数名    : Function afInsertWork_Download
'*  機能概要  : 抽出結果をワークテーブルに登録
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      :
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　  : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xColmn
    Dim xMaster

    afInsertWork_Download = False

    '発注分類設定単位（店舗/業態）
    If apintUnit = P_CON_UNIT_TENPO Then
        xColmn  = "店舗CD"
        xMaster = "M_発注分類" 
    Else
        xColmn  = "業態CD"
        xMaster = "M_業態発注分類"
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_オーダーブックダウンロード] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[選択フラグ]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[表示色]"
    xSql = xSql & ",[大分類CD] "
    xSql = xSql & ",[中分類CD] "
    xSql = xSql & ",[企業食材ｶﾅ名称] "

    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)        'サーバー名
    xSql = xSql & ",xView.[企業CD]"
    If apintUnit = P_CON_UNIT_TENPO Then
        xSql = xSql & ",0 AS 業態CD"
        xSql = xSql & ",xView.[店舗CD]"
    Else
        xSql = xSql & ",xView.[業態CD]"
        xSql = xSql & ",0 AS 店舗CD"
    End If
    xSql = xSql & ",xView.[発注分類CD]"
    xSql = xSql & ",xView.[企業食材CD]"
    xSql = xSql & ",xView.[企業食材名称]"
    xSql = xSql & ",xView.[選択フラグ]"
    xSql = xSql & ",xView.[優先順位]"
    xSql = xSql & ",xView.[表示色]"
    xSql = xSql & ",xView.[大分類CD] "
    xSql = xSql & ",xView.[中分類CD] "
    xSql = xSql & ",xView.[企業食材ｶﾅ名称] "
    
    '発注分類設定単位（業態/店舗）
    If apintUnit = P_CON_UNIT_GYOTAI Then
        xSql = xSql & " FROM (" & afGetGyotaiHacchuSqlSubQuery() & ") AS xView "
        xSql = xSql & " LEFT JOIN M_業態発注分類 "
        xSql = xSql & "     ON  xView.企業CD = M_業態発注分類.企業CD "
        xSql = xSql & "     AND xView.業態CD = M_業態発注分類.業態CD "
        xSql = xSql & "     AND xView.発注分類CD = M_業態発注分類.発注分類CD "
    Else
        xSql = xSql & " FROM (" & afGetTenpoHacchuSqlSubQuery() & ") AS xView "
        xSql = xSql & " LEFT JOIN M_発注分類 "
        xSql = xSql & "     ON  xView.企業CD = M_発注分類.企業CD "
        xSql = xSql & "     AND xView.店舗CD = M_発注分類.店舗CD "
        xSql = xSql & "     AND xView.発注分類CD = M_発注分類.発注分類CD "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "     xView.企業CD = ? "
    xSql = xSql & " AND xView." & xColmn & " = ? "
    xSql = xSql & " AND xView.発注分類CD = ? "

    If apstrComType = CON_SIIRE then
        '仕入先ログインの場合
        Call xParameterList.AddNumeric(aplngKigyoCd,8,0)	'選択企業CD
    Else
        '企業・店舗ログインの場合
        Call xParameterList.AddNumeric(aplngKigyoCd,8,0)	'ログイン企業CD
    End If

    If apintUnit = P_CON_UNIT_GYOTAI Then
        '発注分類設定単位が業態の場合
        Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)      '業態CD
    Else
        '発注分類設定単位が店舗の場合
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)       '店舗CD
    End If
    Call xParameterList.AddNumeric(apintHacchuBunruiCD, 4, 0)    '発注分類CD

    '◆登録状況が「各発注分類に登録されている食材」の場合
    If apintRegistrationStatus = P_CON_STATUS_CONFIGURED Then
        xSql = xSql & " AND 選択ﾌﾗｸﾞ = 1 "
    ELSE
    '◆登録状況が「使用可能な全食材」の場合
        xSql = xSql & " AND ((選択ﾌﾗｸﾞ = 1) OR "
        xSql = xSql & "      (選択ﾌﾗｸﾞ = 0 AND "
        If apstrComType <> CON_SIIRE Then
            xSql = xSql & "   CASE " & xMaster & ".使用区分"
            xSql = xSql & "       WHEN 0 THEN CASE WHEN xView.取扱終了日 > xView.取扱終了日_在庫 THEN xView.取扱終了日 ELSE xView.取扱終了日_在庫 END "
            xSql = xSql & "       WHEN 1 THEN xView.取扱終了日 "
            xSql = xSql & "       WHEN 2 THEN xView.取扱終了日_在庫 "
            xSql = xSql & "   END"
        Else
            xSql = xSql & "   xView.取扱終了日"
        End If
        xSql = xSql & "       >= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
        xSql = xSql & "      )"
        xSql = xSql & " )"
    End If
            
'    '◆ログインユーザ（仕入先）
    If apstrComType <> CON_SIIRE Then
        xSql = xSql & " AND 承認ﾌﾗｸﾞ = 1 " 
    Else
         xSql = xSql & " AND xView.仕入先CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'ログイン企業CD…Numeric(8,0)
         xSql = xSql & " AND xView.半製品区分 = 0 "
         
        If apintMishouFlg = P_CON_UNAPPROVED_INCLUDE_NOT Then
            xSql = xSql & " AND 承認ﾌﾗｸﾞ = 1 "
        End If 
    End If   
    
    xSql = xSql & " ORDER BY "    
    ' 「店舗」選択時
    If apintUnit = P_CON_UNIT_TENPO Then
        xSql = xSql & " xView.店舗CD, "
    Else
    ' 「業態」選択時
        xSql = xSql & " xView.業態CD, "
    End If
    xSql = xSql & " xView.発注分類CD, "
    xSql = xSql & " xView.企業食材CD"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_Download(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_Download = True
    Case Else
        'SQL_NG
        afInsertWork_Download = False
        apintResultCode = P_CON_RESULT_ERROR
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetGyotaiHacchuSqlSubQuery()
'************************************************************************
'*  関数名    : Function afGetGyotaiHacchuSqlSubQuery()
'*  機能概要  : 業態発注分類食材取得のサブクエリを生成
'*  引数      : なし
'*  戻り値    : SQL文字列
'*  備考      : \food\common_t\vbs_sql.aspより移動
'*            : \tmf740\default_vbsfunction.aspより移動、default_vbsfunction.aspは削除
'*  更新履歴  : Rev 15.1.28  新規作成 by 福岡
'*            : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*            : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　  : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
	Dim xSql
	Dim xObjArgument_Gyotai

	Set xObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
	xObjArgument_Gyotai.Select_KigyoItem = True
	xObjArgument_Gyotai.Select_ShiiresakiItem = True
	
    xSql = ""
    xSql = xSql & "	SELECT "
    xSql = xSql & "		VM_業態使用食材一覧.企業CD, "
    xSql = xSql & "		VM_業態使用食材一覧.業態CD, "
    xSql = xSql & "		M_業態発注分類.発注分類CD, "
    xSql = xSql & "		VM_業態使用食材一覧.企業食材CD, "
    xSql = xSql & "		VM_業態使用食材一覧.企業食材名称, "
    xSql = xSql & "		CASE WHEN M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 0 ELSE 1 END 選択ﾌﾗｸﾞ, "
    xSql = xSql & "		CASE WHEN M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位=9999 THEN NULL ELSE M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 END 優先順位, "
    xSql = xSql & "		1 AS 承認ﾌﾗｸﾞ, " 
    xSql = xSql & "		CASE WHEN M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色=0 THEN NULL ELSE M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色 END 表示色, "
    xSql = xSql & "		CASE WHEN VM_業態使用食材一覧.新仕入先開始日 > REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    xSql = xSql & "			THEN VM_業態使用食材一覧.仕入先CD ELSE VM_業態使用食材一覧.新仕入先CD END AS 仕入先CD, "
    xSql = xSql & "		VM_業態使用食材一覧.半製品区分, "
    xSql = xSql & "	    VM_業態使用食材一覧.取扱終了日, "
    xSql = xSql & "	    VM_業態使用食材一覧.取扱終了日_在庫, "
    xSql = xSql & "	    VM_業態使用食材一覧.大分類CD, "
    xSql = xSql & "	    VM_業態使用食材一覧.中分類CD, "
    xSql = xSql & "	    VM_業態使用食材一覧.企業食材ｶﾅ名称 "
    xSql = xSql & "	FROM (" & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument_Gyotai) & ") AS VM_業態使用食材一覧 LEFT JOIN M_業態発注分類 "
    xSql = xSql & "			ON VM_業態使用食材一覧.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & "			AND VM_業態使用食材一覧.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & "		LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "			ON VM_業態使用食材一覧.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND VM_業態使用食材一覧.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & "			AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AND VM_業態使用食材一覧.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    'xSql = xSql & "	WHERE VM_業態使用食材一覧.取扱終了日>=REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
   
    If apstrComType = CON_HONBU Or apstrComType = CON_TENPO then
        '企業ログイン時は未承認食材は検索不要
        xSql = xSql & "	UNION "
        xSql = xSql & "	SELECT DISTINCT "
        xSql = xSql & "		M_業者企業食材.企業CD, "
        xSql = xSql & "		M_業態.業態CD, "
        xSql = xSql & "		M_業態発注分類.発注分類CD, "
        xSql = xSql & "		M_業者企業食材.企業食材CD, "
        xSql = xSql & "		M_業者企業食材.企業食材名称, "
        xSql = xSql & "		CASE WHEN M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 0 ELSE 1 END 選択ﾌﾗｸﾞ, "
        xSql = xSql & "		CASE WHEN M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位=9999 THEN NULL ELSE M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 END 優先順位, "
        xSql = xSql & "		0 AS 承認ﾌﾗｸﾞ, "
        xSql = xSql & "		M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色, "
        xSql = xSql & "		M_業者企業食材.業者CD AS 仕入先CD, "
        xSql = xSql & "		0 AS 半製品区分, "
        xSql = xSql & "	    M_業者企業食材.取扱終了日, "
        xSql = xSql & "	    '9999/99/99' AS 取扱終了日_在庫, "
        xSql = xSql & "		M_業者企業食材.大分類CD, "
        xSql = xSql & "		M_業者企業食材.中分類CD, "
        xSql = xSql & "		M_業者企業食材.企業食材ｶﾅ名称 "
        xSql = xSql & "	FROM M_業者企業食材 LEFT JOIN M_業態 "
        xSql = xSql & "			ON M_業者企業食材.企業CD = M_業態.企業CD "
        xSql = xSql & "		LEFT JOIN M_業態発注分類 "
        xSql = xSql & "			ON M_業者企業食材.企業CD = M_業態発注分類.企業CD "
        xSql = xSql & "			AND M_業態.業態CD = M_業態発注分類.業態CD "
        xSql = xSql & "		LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "			ON M_業者企業食材.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_業態.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "			AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AND M_業者企業食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
       ' xSql = xSql & "	WHERE M_業者企業食材.取扱終了日>=REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') " 
        xSql = xSql & "	WHERE ISNULL(M_業者企業食材.企業反映日付, '') = '' "
        xSql = xSql & "	  AND ISNULL(M_業者企業食材.企業食材CD, '') <>'' "
	End If
    
    '生成SQLを返却
	afGetGyotaiHacchuSqlSubQuery = xSql
	
End Function

Function afGetTenpoHacchuSqlSubQuery()
'************************************************************************
'*  関数名    : Function afGetTenpoHacchuSqlSubQuery()
'*  機能概要  : 店舗発注分類食材取得のサブクエリを生成
'*  引数      : なし
'*  戻り値    : SQL文字列
'*  備考      : \food\common_t\vbs_sql.aspより移動
'*            : \tmf740\default_vbsfunction.aspより移動、default_vbsfunction.aspは削除
'*  更新履歴  : Rev 15.1.28 新規作成 by 福岡
'*            : Rev 15.2.23  取扱食材の絞込み条件に取扱終了日（在庫）を追加 by 酒匂
'*            : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　  : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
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
    xSql = xSql & "		VM_店舗使用食材一覧.企業CD, "
    xSql = xSql & "		VM_店舗使用食材一覧.店舗CD, "
    xSql = xSql & "		M_発注分類.発注分類CD, "
    xSql = xSql & "		VM_店舗使用食材一覧.企業食材CD, "
    xSql = xSql & "		VM_店舗使用食材一覧.企業食材名称, "
    xSql = xSql & "		CASE WHEN M_ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 0 ELSE 1 END 選択ﾌﾗｸﾞ, "
    xSql = xSql & "		CASE WHEN M_ｵｰﾀﾞﾌﾞｯｸ.優先順位=9999 THEN NULL ELSE M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 END 優先順位, "
    xSql = xSql & "		1 AS 承認ﾌﾗｸﾞ, "
    xSql = xSql & "		CASE WHEN M_ｵｰﾀﾞﾌﾞｯｸ.表示色=0 THEN NULL ELSE M_ｵｰﾀﾞﾌﾞｯｸ.表示色 END 表示色, "
    xSql = xSql & "		VM_店舗使用食材一覧.仕入先CD AS 仕入先CD, "
    xSql = xSql & "		VM_店舗使用食材一覧.半製品区分, "
    xSql = xSql & "	    VM_店舗使用食材一覧.取扱終了日, "
    xSql = xSql & "	    VM_店舗使用食材一覧.取扱終了日_在庫, "
    xSql = xSql & "	    VM_店舗使用食材一覧.大分類CD, "
    xSql = xSql & "	    VM_店舗使用食材一覧.中分類CD, "
    xSql = xSql & "	    VM_店舗使用食材一覧.企業食材ｶﾅ名称 "
    xSql = xSql & "	FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument_Tenpo) & ") AS VM_店舗使用食材一覧 LEFT JOIN M_発注分類 "
    xSql = xSql & "			ON VM_店舗使用食材一覧.企業CD = M_発注分類.企業CD AND VM_店舗使用食材一覧.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & "		LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "			ON VM_店舗使用食材一覧.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "			AND VM_店舗使用食材一覧.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "			AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    xSql = xSql & "			AND VM_店舗使用食材一覧.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    xSql = xSql & "	WHERE VM_店舗使用食材一覧.開始日 <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    xSql = xSql & "	AND   VM_店舗使用食材一覧.終了日 > REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    'xSql = xSql & "	AND   VM_店舗使用食材一覧.取扱終了日 >= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
    xSql = xSql & "	AND  Not VM_店舗使用食材一覧.仕入先CD is Null "    
    
    If apstrComType = CON_HONBU Or apstrComType = CON_TENPO then
        '企業ログイン時は未承認食材は検索不要
        xSql = xSql & "	UNION "    	
        xSql = xSql & "	SELECT "
        xSql = xSql & "		M_業者企業食材.企業CD, "
        xSql = xSql & "		M_店舗仕入先選択.店舗CD, "
        xSql = xSql & "		M_発注分類.発注分類CD, "
        xSql = xSql & "		M_業者企業食材.企業食材CD, "
        xSql = xSql & "		M_業者企業食材.企業食材名称, "
        xSql = xSql & "		CASE WHEN M_ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL THEN 0 ELSE 1 END 選択ﾌﾗｸﾞ, "
        xSql = xSql & "		CASE WHEN M_ｵｰﾀﾞﾌﾞｯｸ.優先順位=9999 THEN NULL ELSE M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 END 優先順位, "
        xSql = xSql & "		0 AS 承認ﾌﾗｸﾞ, "
        xSql = xSql & "		M_ｵｰﾀﾞﾌﾞｯｸ.表示色, "      
        xSql = xSql & "		M_業者企業食材.業者CD AS 仕入先CD, "
        xSql = xSql & "		0 AS 半製品区分, "
        xSql = xSql & "	    CASE WHEN M_業者企業食材.取扱終了日 < M_店舗仕入先選択.取引終了日 THEN M_業者企業食材.取扱終了日 "
        xSql = xSql & "		        ELSE M_店舗仕入先選択.取引終了日 END AS 取扱終了日, "
        xSql = xSql & "	    '9999/99/99' AS 取扱終了日_在庫, "
        xSql = xSql & "		M_業者企業食材.大分類CD, "
        xSql = xSql & "		M_業者企業食材.中分類CD, "
        xSql = xSql & "		M_業者企業食材.企業食材ｶﾅ名称 "
        xSql = xSql & "	FROM M_業者企業食材 INNER JOIN M_店舗仕入先選択 "
        xSql = xSql & "			ON M_業者企業食材.企業CD=M_店舗仕入先選択.企業CD "
        xSql = xSql & "			AND M_業者企業食材.業者CD=M_店舗仕入先選択.仕入先CD "
        xSql = xSql & "		LEFT JOIN M_発注分類 "
        xSql = xSql & "			ON M_店舗仕入先選択.企業CD = M_発注分類.企業CD AND M_店舗仕入先選択.店舗CD = M_発注分類.店舗CD "
        xSql = xSql & "		LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "			ON M_店舗仕入先選択.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "			AND M_店舗仕入先選択.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "			AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "			AND M_業者企業食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        'xSql = xSql & "	WHERE CASE WHEN M_業者企業食材.取扱終了日 < M_店舗仕入先選択.取引終了日 THEN M_業者企業食材.取扱終了日 "
        'xSql = xSql & "		        ELSE M_店舗仕入先選択.取引終了日 END >= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/') "
        xSql = xSql & "	  WHERE ISNULL(M_業者企業食材.企業反映日付, '') = '' "
        xSql = xSql & "		AND ISNULL(M_業者企業食材.企業食材CD, '') <>'' "
	End If
    
    '生成SQLを返却
	afGetTenpoHacchuSqlSubQuery = xSql
	
End Function

'************************************************************************
'*  関数名    : Sub asCreateHtml_Meisai_Search()
'*  機能概要  : 検索データ表示HTML文作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
Sub asCreateHtml_Meisai_Search
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <input type="hidden" id="hidWorkCreateDate_Download" value="<%=apstrWorkCreateDate%>" />
<%
End Sub
%>
