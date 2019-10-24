<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../tgr520/const.asp"-->
<!--#INCLUDE FILE="../tgr520/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    	'■変数宣言
	Dim aplngResultCode			'検索処理結果
	
    Dim apstrWorkCreateDate     '作成日時
	Dim xintFcMode              'FCモード
	Dim xlngTenpoIndex  		'店舗(INDEX)
    Dim aplngTenpoCd        	'店舗コード
	Dim xstrKitenDay            '基点日
    Dim aplngDisplayCount       '表示件数
    Dim aplngCurrentPage        '表示ページ数
	
	Dim xstrOutPutOrder         '出力順
	Dim xstrKizyunbi            '基準日	
	Dim apstrTenpoName          '店舗名
	Dim xstrHacchuName          '発注分類名称
	Dim xstrGyomuKubun          '使用業務区分
    Dim xstrTaishoShokuzai      '対象食材
	
    Dim aplngDataCount          '明細件数
    Dim apMeisaiDBResult        '明細リスト
    Dim apstrSourceId           'クリックされた要素ID(初回検索時は空)
    Dim aplngOutPutExistsFlg    'ワーク表示ページ外のOB表出力有無=1の存在フラグ
    
    Dim xstrHacchuCd
    Dim xintOutPutOrder
    Dim xstrGyomu_Or 
    Dim xstrGyomu_Hacchu
    Dim xstrGyomu_Zaiko
    Dim xstrKeppinOrFriwake
    
	'POSTされた値を取得
    Dim apRequestDataMap
    Set apRequestDataMap = New RequestDataMap
    agstrLogName    = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId   = apRequestDataMap.GetStr("strSourceId")
	xintFcMode      = apRequestDataMap.GetLng("intFcMode", G_CON_FC_MODE_NORMAL)
	xlngTenpoIndex  = apRequestDataMap.GetLng("intTenpo", 0)
	xstrKitenDay    = apRequestDataMap.GetStr("strKitenDay")
	aplngDisplayCount = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAXCOUNT_DEFAULT)
    aplngCurrentPage = apRequestDataMap.GetLng("lngCurrentPage", 1)
    xstrOutPutOrder     = apRequestDataMap.GetStr("strOutPutOrder")
    xstrKizyunbi        = apRequestDataMap.GetStr("strKizyunbi")
    apstrTenpoName      = apRequestDataMap.GetStr("strTenpoName")
    xstrHacchuName      = apRequestDataMap.GetStr("strHacchuName")
    xstrGyomuKubun      = apRequestDataMap.GetStr("strGyomuKubun")
    xstrHacchuCd        = apRequestDataMap.GetStr("strHacchuCd")
    xintOutPutOrder     = apRequestDataMap.GetLng("intOutPutOrder",0)
    xstrGyomu_Or        = apRequestDataMap.GetStr("strGyomu_Or")    
    xstrGyomu_Hacchu    = apRequestDataMap.GetStr("strGyomu_Hacchu")
    xstrGyomu_Zaiko     = apRequestDataMap.GetStr("strGyomu_Zaiko")
    xstrKeppinOrFriwake = apRequestDataMap.GetStr("strKeppinOrFriwake")
    xstrTaishoShokuzai = apRequestDataMap.GetStrNullToDefault("strTaishoShokuzai","全食材")

    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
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
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case aplngResultCode
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Meisai_Search()
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case Else                   		'エラー発生
        If aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE Then
		    Response.Write("err_retry_possible")
        Else
		    Response.Write("err")
        End If
	End Select

'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: 明細表示用データの更新、取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Sub asMain()
    aplngResultCode = P_CON_MEISAI_KENSAKU_ERROR

    If apstrSourceId = "" Then
        '----------------------------------------------
	    '　店舗CD取得
	    '----------------------------------------------
        '店舗ログイン時以外は選択された店舗CDを取得する
        If apstrComType <> CON_TENPO Then
            If Not(afGetTenpo(xlngTenpoIndex, aplngTenpoCd)) Then 
                Response.Clear()
                Response.Write("err")
	            Response.End
            End If   
        Else
            aplngTenpoCd   = aplngLogonTenpoCd     
        End If

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	Call asMeisai_Search()
		
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル[WG_理論在庫確認_仕入先一覧]内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WG_理論在庫確認_仕入先一覧] "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブル[WG_理論在庫確認_仕入先一覧]に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WG_理論在庫確認_仕入先一覧] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & "  , [AspitID]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [仕入先略称]"
    xSql = xSql & "  , [OB表改ﾍﾟｰｼﾞ有無]"
    xSql = xSql & "  , [OB表出力有無]"
    xSql = xSql & "  , [行番号]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & "  ? AS [作成日時]"
    xSql = xSql & "  , ? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [仕入先略称]"
    xSql = xSql & "  , [OB表改ﾍﾟｰｼﾞ有無] "
    xSql = xSql & "  , [OB表出力有無] "
    xSql = xSql & "  , ROW_NUMBER() OVER (ORDER BY 仕入先配送ワーク.[仕入先CD]) AS 行番号 "

    xSql = xSql & " FROM ( "

    '-------------
    '-通常仕入先--
    '-------------
    xSql = xSql & "  SELECT "
    xSql = xSql & "    [M_企業仕入先].[仕入先CD]"
    xSql = xSql & "  , [M_企業仕入先].[仕入先略称] + '(' + CONVERT(varchar,[M_企業仕入先].[仕入先CD]) + ')' AS 仕入先略称 "    
    If xintOutPutOrder = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY Then
        'M_店舗仕入先選択の設定に関係なく全て改ページ有とする
	    xSql = xSql & "  , 1 AS OB表改ﾍﾟｰｼﾞ有無 "
    Else
        '[ロケーション順]に関しては仕入先ヘッダを非表示にするため改ページさせる意味がないため初期値0
        xSql = xSql & "  , 0 AS OB表改ﾍﾟｰｼﾞ有無 "
    End If
    'M_店舗仕入先選択の設定に関係なく全て出力とする
	xSql = xSql & "  , 1 AS OB表出力有無 "
    xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK)"

    xSql = xSql & "  WHERE EXISTS (  "
    xSql = xSql & "     SELECT * FROM M_店舗仕入先選択 WITH(NOLOCK) "
    xSql = xSql & "        WHERE M_店舗仕入先選択.企業CD = ? "
    xSql = xSql & "          AND M_店舗仕入先選択.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)
    xSql = xSql & "          AND M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD "
    xSql = xSql & "          AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
    xSql = xSql & "  ) "
    '-------------

    '-------------
    '--配送店舗---
    '-------------
    '  ・M_配送店舗設定にて選択店舗と紐づいている配送店舗
    '  ・M_企業食材に配送部門設定が有る配送店舗
	xSql = xSql & "  UNION "
	xSql = xSql & "   SELECT "
	xSql = xSql & "      100000000 + 配送店舗クエリ.店舗CD "
	xSql = xSql & "    , '(配送)'  + 配送店舗クエリ.店舗名称  + '(' + CONVERT(varchar,配送店舗クエリ.店舗CD) + ')' "
    If xintOutPutOrder = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY Then
	    xSql = xSql & "  , 1 AS OB表改ﾍﾟｰｼﾞ有無 "
    Else
        xSql = xSql & "  , 0 AS OB表改ﾍﾟｰｼﾞ有無 "
    End If
	xSql = xSql & "  , 1 AS OB表出力有無 "
    
	xSql = xSql & "   FROM ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, xstrKitenDay, "0", "0" , xParameterList)
	xSql = xSql & "   ) 配送店舗クエリ "

	xSql = xSql & "   LEFT JOIN M_配送店舗設定 WITH(NOLOCK) "
	xSql = xSql & "     ON M_配送店舗設定.企業CD     = 配送店舗クエリ.企業CD "
	xSql = xSql & "    AND M_配送店舗設定.配送部門CD = 配送店舗クエリ.店舗CD "
	xSql = xSql & "    AND M_配送店舗設定.店舗CD     = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)

	xSql = xSql & "   LEFT JOIN ( "
	xSql = xSql & "   SELECT DISTINCT 企業CD , 配送部門CD "
	xSql = xSql & "    FROM M_企業食材 WITH(NOLOCK) "
	xSql = xSql & " ) 食材設定有配送店舗クエリ "
	xSql = xSql & "     ON 食材設定有配送店舗クエリ.企業CD     = 配送店舗クエリ.企業CD "
	xSql = xSql & "    AND 食材設定有配送店舗クエリ.配送部門CD = 配送店舗クエリ.店舗CD "
    
	xSql = xSql & "  WHERE "
	xSql = xSql & "    ( M_配送店舗設定.企業CD IS NOT NULL ) OR ( 食材設定有配送店舗クエリ.企業CD IS NOT NULL ) "
    '-------------

    xSql = xSql & " ) 仕入先配送ワーク "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

'************************************************************************
'*  関数名　　: Sub asMeisai_Search()
'*  機能概要　: 明細検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Sub asMeisai_Search()
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WG_理論在庫確認_仕入先一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    xSql = xSql & " AND [行番号] > 0 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asMeisai_Search(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()

    If aplngDataCount = 0 Then
        aplngResultCode = P_CON_MEISAI_KENSAKU_NONE
        Set xParameterList = Nothing
        Exit Sub
    End If

    Set xParameterList = New ParameterList
    'SQL文(表示外ワークの出力有りﾌﾗｸﾞ取得)
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & " FROM [WG_理論在庫確認_仕入先一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    xSql = xSql & "   AND (NOT [行番号] BETWEEN ? AND ? ) AND [行番号] > 0"
    xSql = xSql & "   AND [OB表出力有無] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "asMeisai_Search(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngOutPutExistsFlg = 1
    Case SQL_DATA_NONE
        aplngOutPutExistsFlg = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "    [作成日時]"
    xSql = xSql & "  , [AspitID]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [仕入先略称]"
    xSql = xSql & "  , [OB表改ﾍﾟｰｼﾞ有無]"
    xSql = xSql & "  , [OB表出力有無]"
    xSql = xSql & "  , [行番号]"
    xSql = xSql & " FROM [WG_理論在庫確認_仕入先一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    xSql = xSql & "   AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "asMeisai_Search(meisai_ajax_search.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing
    
    aplngResultCode = P_CON_MEISAI_KENSAKU_SUCCESS
    
End Sub
%>

<%
'************************************************************************
'*  関数名　　: Sub asCreateHtml_Meisai_Search()
'*  機能概要　: 検索処理結果HTMLを作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Sub asCreateHtml_Meisai_Search()

    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

'--------------------------------------------------
' 検索条件表示部
'--------------------------------------------------
If apstrSourceId = "" Then
    '検索ボタン押下時
%>
<div id="idDisplayJyoken" class="divKensakuFrame" style="width:800px;">
	<table style="width:100%;">
	<tr>
		<td style="width:110px;" class="cell_left">出力順</td>
		<td style="width:10px;"  class="cell_center">：</td>
		<td style="width:320px;" class="cell_left"><%=xstrOutPutOrder %></td>
		<td style="width:80px;"  class="cell_left">店舗名</td>
		<td style="width:10px;"  class="cell_center">：</td>
		<td style="width:260px;" class="cell_left"><%=apstrTenpoName %></td>
	</tr>
	<tr>
		<td class="cell_left">基準日</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrKizyunbi %></td>
		<td class="cell_left">発注分類</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrHacchuName %></td>
	</tr>
	<tr>
		<td class="cell_left">使用業務区分</td>
		<td class="cell_center">：</td>
		<td class="cell_left"><%=xstrGyomuKubun %></td>
	    <td class="cell_left">対象食材</td>
	    <td class="cell_left">：</td>
	    <td class="cell_left"><%=xstrTaishoShokuzai%></td>
	</tr>
	</table>
</div>
<div id="divMeisaiMain">
<% Call asCreateHtml_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_Result()
    End If
End Sub
%>


<%
Sub asCreateHtml_Result()

    Dim xPageMax            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xPageMax = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount

    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"

    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xPageMax Then
        xVisibleBtnNext = "visible"
    End If

    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<form name="frmMeisai" id="idFrmMeisai">
<div id="divPageButtons">
	<table style="margin-top:5px">
	<tr>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			onclick="asMeisaiReSearch(this);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asMeisaiReSearch(this);"/>
		</td>
		<td width="140px" class="cell_right">
			<select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asMeisaiReSearch(this);">
			<% If aplngDataCount > 0 Then %>
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, aplngCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asMeisaiReSearch(this);"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asMeisaiReSearch(this);"/>
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asMeisaiReSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td>
		    <img class="img_button" name="imgPreview" src="<%= G_CON_IMG_ICON_SELECT_SIIRE_PREVIEW %>" />
		</td>
	</tr>
	</table>
</div>

<table class="tbl_radius tbl_shadow tbl_border" style="width:500px;">
<colgroup>
	<col width="*">
	<col width="100px">
	<col width="100px">
</colgroup>
<tr>
	<td class="cell_header cell_center">
		仕入先名
	</td>
	<td class="cell_header cell_center">
		出力有
	</td>
    <% If xintOutPutOrder = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY Then %>
	<td class="cell_header cell_center">
		改ページ有
	</td>
    <% End If %>
</tr>
<%
For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1%>
	<tr>
	    <td class="cell_field"><!--仕入先略称-->
	        <%= apMeisaiDBResult.RecordTbl(P_CON_MEISAI_SIIRENAME,xIdx) %>
	    </td>	    
	    <td class="cell_field cell_center"><!--出力-->	        
	        <input type="checkbox" class="chkOutPut" id="chkOutPut_<%= xIdx %>" <%= cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_OUTPUT,xIdx) = "0" , "", "checked") %>/>
	    </td>
        <% If xintOutPutOrder = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY Then %>
	    <td class="cell_field cell_center"><!--改ページ-->	        
	        <input type="checkbox" class="chkKaiPage" id="chkKaiPage_<%= xIdx %>" <%= cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_KAIPAGE,xIdx) = "0", "", "checked") %>/>
	    </td>
        <% End If %>
	    <!--仕入先コード-->
	    <input type="hidden" id="siireCode_<%= xIdx %>" value="<%= apMeisaiDBResult.RecordTbl(P_CON_MEISAI_SIIRECODE,xIdx) %>" />
	    <input type="hidden" id="rowNumber_<%= xIdx %>" value="<%= apMeisaiDBResult.RecordTbl(P_CON_MEISAI_ROW_NUMBER,xIdx) %>" />
	</tr>
<% Next %>
</table>
</form>

<div>
<!--ページ切替関連-->
<input type="hidden" id="strWorkCreateDate" name="strWorkCreateDate" value="<%= apstrWorkCreateDate %>">
<input type="hidden" id="lngRecordCnt" name="lngRecordCnt" value="<%=apMeisaiDBResult.RecordCnt%>">      <!--表示中の件数-->
<input type="hidden" id="hidCurrentPage" name="hidCurrentPage" value="<%=aplngCurrentPage%>">      <!--現在表示中のページ-->
<input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">                   <!--最大ページ数-->
<input type="hidden" id="hidOutPutExistsFlg" name="hidOutPutExistsFlg" value="<%=aplngOutPutExistsFlg%>">  <!--ワーク表示外OB表出力有無存在フラグ-->
<input type="hidden" id="strSourceId" />

<!--検索条件-->
<input type="hidden" id="hidFcMode"         value="<% = xintFcMode %>" />            <!--FCモード-->
<input type="hidden" id="hidTenpo"          value="<% = xlngTenpoIndex %>" />        <!--選択店舗CD（店舗ログイン時以外）（※仕入ログイン時以外はINDEX値）-->
<input type="hidden" id="hidKitenDay"       value="<% = xstrKitenDay %>" />          <!--基点日-->
<input type="hidden" id="hidOutPutOrder"    value="<% = xstrOutPutOrder %>" />       <!--出力順-->
<input type="hidden" id="hidstrKizyunbi"    value="<% = xstrKizyunbi %>" />          <!--基準日-->
<input type="hidden" id="hidHacchuName"     value="<% = xstrHacchuName %>" />        <!--発注分類名-->
<input type="hidden" id="hidGyomuKubun"     value="<% = xstrGyomuKubun %>" />        <!--使用業務区分-->

<input type="hidden" id="hidHacchuCode"     value="<% = xstrHacchuCd %>" />          <!--発注分類コード-->
<input type="hidden" id="hidintOutPutOrder" value="<% = xintOutPutOrder %>" />       <!--出力順-->
<input type="hidden" id="hidstrGyomu_Or"    value="<% = xstrGyomu_Or %>" />          <!--発注・在庫で使用-->
<input type="hidden" id="hidstrGyomu_Hacchu"value="<% = xstrGyomu_Hacchu %>" />      <!--発注でのみ使用-->
<input type="hidden" id="hidstrGyomu_Zaiko" value="<% = xstrGyomu_Zaiko %>" />        <!--在庫でのみ使用-->
<input type="hidden" id="hidstrKeppinOrFriwake" value="<% = xstrKeppinOrFriwake %>" /> <!--欠品・振分商品のみ-->
	    
</div>
<%
End Sub
%>