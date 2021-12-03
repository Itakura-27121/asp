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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 15.1.28  レスポンス対応 by 福岡
'*              : Rev 15.2.17  店舗ログイン時のエラー対応 by 福岡
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No34 by 吉村
'************************************************************************
	'■変数宣言
	Dim agObjArgument_Tenpo
	Dim agObjArgument_Gyotai
	Dim xintKensaku             '検索結果
	Dim xintSearchResult        '検索結果
	Dim xRcdCount               '検索結果レコード数
	Dim xResultTbl()            '検索結果レコード
	Dim xintHoukou              'ページ方向	
	Dim xintRcdNum              '開始レコード位置
    Dim aplngPageMoveFlg        'ページ遷移フラグ(0:初回検索or表示件数変更、1:ページ遷移)
	Dim xstrKitenDay            '基点日
	
	Dim xintMaxCount			'表示件数
	Dim xintUnit				'発注分類設定単位
	Dim xstrGyotaiCd            '業態CD
	Dim xstrTenpoIdx            '店舗INDEX
	Dim xstrTenpoCd             '店舗CD
	Dim xlngKigyoCd             '企業CD
	Dim xstrHacchuCode_From     '発注分類CD（From)
	Dim xstrHacchuCode_To       '発注分類CD（To)
	Dim xintHacchuRange         '発注分類指定範囲
	Dim xstrHacchuName          '発注分類名称
	Dim xstrRecordDate          '基準日
	Dim xblnUse_Fin             '基準日時点で使用終了
    Dim xblnUse_Now             '基準日時点で使用中
    Dim xblnUse_Before          '基準日時点で使用開始前
    Dim xblnGyomuOr             '使用業務区分(発注・在庫)
    Dim xblnGyomuHacchu         '使用業務区分
    Dim xblnGyomuZaiko          '使用業務区分	
	Dim xblnGyomuFlg            '使用業務区分表示ﾌﾗｸﾞ
	Dim xintMishouFlg           '未承認フラグ（0:含まない 1:含む）
	
	Dim xstrKigyoNm             '選択企業名
	Dim xstrGyotaiNm            '選択業態名称（1件以上略）
	Dim xstrTenpoNm             '選択店舗名称（1件以上略）
    Dim xstrGyomuNm             '使用業務区分名
    Dim xstrKitenNm             '基点日（表示用）
    Dim apstrWorkCreateDate     'ワーク作成日時
    
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
		
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName        = cfRequestToCStr("strLogName")
    agstrLogName        = cfRequestToCStr("strLogName")
	aplngPageMoveFlg    = cfRequestToCInt("lngPageMoveFlg",0)
	xstrKitenDay        = cfRequestToCStr("strKitenDay")
	xintMaxCount        = cfRequestToCInt("intMaxCount", P_CON_MAX_COUNT_DEFAULT)
	xintUnit            = cfRequestToCInt("intUnit", P_CON_UNIT_GYOTAI)
	xstrGyotaiCd        = cfRequestToCStr("intGyotaiCd")
	xstrTenpoIdx        = cfRequestToCStr("intTenpoCd")
	xlngKigyoCd         = cfRequestToCLng("lngKigyoCd",0)
	xstrHacchuCode_From = cfRequestToCStr("intHacchuCode_From")
	xstrHacchuCode_To   = cfRequestToCStr("intHacchuCode_To")
	xintHacchuRange     = cfRequestToCInt("intHacchuRange", 0)	
	xstrHacchuName      = cfRequestToCStrWithBASP("strHacchuName", objBASP)
	xstrRecordDate      = cfRequestToCInt("intRecordYear", 0) & "/" & right("00" & cstr(request("intRecordMonth")),2) & "/" & right("00" & cstr(request("intRecordDay")),2) & " " & "00:00:00"
	xblnUse_Fin         = request("blnUse_Fin")
    xblnUse_Now         = request("blnUse_Now")
    xblnUse_Before      = request("blnUse_Before")
    xblnGyomuOr         = request("blnGyomuOr")
    xblnGyomuHacchu     = request("blnGyomuHacchu")
    xblnGyomuZaiko      = request("blnGyomuZaiko")
    'xintStatus          = cfRequestToCInt("intStatus", P_CON_STATUS_DEFAULT)
    xintHoukou          = cfRequestToCInt("intPageHoukou",0)
    xintRcdNum          = cfRequestToCInt("lngRcdNum",0)
    xstrKigyoNm         = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
    xstrGyotaiNm        = cfRequestToCStrWithBASP("strGyotaiNm", objBASP)	
    xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
    xblnGyomuFlg        = request("blnGyomuFlg")
    xintMishouFlg       = cfRequestToCInt("intMishou", 0)
    If aplngPageMoveFlg = 1 Then
        'ページ遷移の場合
        'ワーク作成日時取得
	    apstrWorkCreateDate = cfRequestToCStr("strWorkCreateDate")
    End If

	Set objBASP = Nothing
On Error GoTo 0
    
    '-------------------------
    '表示条件の中身作成
    '-------------------------
    If xblnGyomuOr = "true" Then
	    xstrGyomuNm = "在庫・発注で使用、"
	End If
    If xblnGyomuHacchu = "true" Then
	    xstrGyomuNm = xstrGyomuNm & "発注でのみ使用、"
	End If	
	If xblnGyomuZaiko = "true" Then
	    xstrGyomuNm = xstrGyomuNm & "在庫でのみ使用、"
	End If	
	If xstrGyomuNm <> "" Then
    	xstrGyomuNm = 	Left(xstrGyomuNm,Len(xstrGyomuNm)-1)
	End If	
	If xblnGyomuOr = "true" AND xblnGyomuHacchu = "true" AND xblnGyomuZaiko = "true" Then
	    xstrGyomuNm = "全て"
	End If
	
	If Left(xstrRecordDate,4) <> "9999" Then
	    xstrKitenNm = DateValue(xstrRecordDate) & " 時点で"
	    If xblnUse_Fin = "true" Then
	        xstrKitenNm = xstrKitenNm & "使用終了、"
	    End If	
        If xblnUse_Now = "true" Then        
	        xstrKitenNm = xstrKitenNm & "使用中、"
	    End If	
	    If xblnUse_Before = "true" Then
	        xstrKitenNm = xstrKitenNm & "使用開始前、"
	    End If	
	    If xstrKitenNm <> "" Then
    	    xstrKitenNm = 	Left(xstrKitenNm,Len(xstrKitenNm)-1)
	    End If	
	    If xblnUse_Fin = "true" AND xblnUse_Now = "true" AND xblnUse_Before = "true" Then
	        xstrKitenNm = "全て"
	    End If
	Else
	    xstrKitenNm = "全て"
	End If
		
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
    
    '----------------------------------------------
	'  店舗CD取得
	'----------------------------------------------	
   	'◆ﾛｸﾞｲﾝﾕｰｻﾞｰが仕入先・店舗以外の場合
    If apstrComType <> CON_SIIRE And apstrComType <> CON_TENPO then	
        If Not(afGetTenpo(xstrTenpoCD, xstrTenpoIdx, G_CON_TENPO_KBN_ALL)) Then 
	        Response.Clear()
	        Response.Write("err")
		    Response.End
        End If
    Else
        xstrTenpoCD = xstrTenpoIdx
    End If       
	
	'<共通SQL関数>
	Set agObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
	agObjArgument_Tenpo.Select_KigyoItem = True
	agObjArgument_Tenpo.Select_ShiiresakiItem = True
	
	'--仕入先ﾛｸﾞｲﾝ時
    If apstrComType = CON_SIIRE then
	    agObjArgument_Tenpo.Condition_KigyoCd = xlngKigyoCd
	End If
	
	Set agObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
	agObjArgument_Gyotai.Select_KigyoItem = True
	agObjArgument_Gyotai.Select_ShiiresakiItem = True
	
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
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Meisai_Search()
	End Select
	
'************************************************************************
'*  関数名    : Sub asMeisai_Search_ajaxMain()
'*  機能概要  : メイン処理
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'*            : Rev 15.1.28 レスポンス対応 by 福岡
'*            : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
Sub asMeisai_Search_ajaxMain()

    If aplngPageMoveFlg = 0 Then
        '初回検索or表示件数変更 の場合
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

End Sub

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
    Dim xMaster
    Dim xMaster2
    Dim xColumn
    Dim xDBResult

    afInsertWork_MeisaiSearch = False

    'ワーク作成日時取得
	apstrWorkCreateDate = cfSetDatetime()

    If xintUnit = P_CON_UNIT_GYOTAI Then
        xMaster = "M_業態発注分類"
        xMaster2= "M_業態"
        xColumn = "業態CD"
    Else
        xMaster = "M_発注分類"
        xMaster2= "M_店舗"
        xColumn = "店舗CD"
    End If
    
    Set xParameterList = New ParameterList
    
    '■SQL
    xSql = ""
    xSql = xSql & "INSERT INTO WM_オーダーブックダウンロード_検索用(  "
    xSql = xSql & "    [SESSIONID] "
    xSql = xSql & "    , [作成日時] "
    xSql = xSql & "    , [サーバー名] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [業態CD] "
    xSql = xSql & "    , [業態名称] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [店舗名称] "
    xSql = xSql & "    , [発注分類CD] "
    xSql = xSql & "    , [発注分類名称] "
    xSql = xSql & "    , [使用開始日] "
    xSql = xSql & "    , [使用終了日] "
    xSql = xSql & "    , [使用区分] "
    xSql = xSql & "    , [件数] "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名
    xSql = xSql & "," & xMaster & ".企業CD "
    '※hidden用取得項目
    '◆発注分類設定単位（店舗/業態）
    If xintUnit = P_CON_UNIT_TENPO Then
        xSql = xSql & ",M_店舗.業態CD "        
        xSql = xSql & ",'' AS 業態名称 "
        xSql = xSql & "," & xMaster & ".店舗CD "
        xSql = xSql & ",M_店舗.店舗名称 "
    Else
        xSql = xSql & "," & xMaster & ".業態CD "
        xSql = xSql & ",M_業態.業態名称 "
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",'' AS 店舗名称 "
    End If
    xSql = xSql & "," & xMaster & ".発注分類CD "
    xSql = xSql & "," & xMaster & ".発注分類名称 "
    xSql = xSql & "," & xMaster & ".使用開始日 "
    xSql = xSql & "," & xMaster & ".使用終了日 "
    xSql = xSql & "," & xMaster & ".使用区分 "    
    xSql = xSql & ",-1 AS 件数 "
    
    '【FROM】
    xSql = xSql & " FROM " & xMaster
    xSql = xSql & "     LEFT JOIN " & xMaster2
    xSql = xSql & "       ON  " & xMaster & ".企業CD = " & xMaster2 & ".企業CD "
    xSql = xSql & "       AND " & xMaster & "." & xColumn & " = " & xMaster2 & "." & xColumn        
    
	xSql = xSql & " WHERE 1=1 "	
	xSql = xSql & " AND " & xMaster & ".企業CD = ? "
	'◆ﾛｸﾞｲﾝﾕｰｻﾞｰが店舗以外の場合
    If apstrComType <> CON_SIIRE then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
    Else
        Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)       '企業CD…Numeric(8, 0)        
    End If        
    
    '◆ﾛｸﾞｲﾝﾕｰｻﾞｰが店舗以外の場合
    If apstrComType <> CON_TENPO then
        '◆業態セレクトが選択無し以外の場合
        If left(xstrGyotaiCd,1) <> "0" Then
            '業態選択時
            If xintUnit = P_CON_UNIT_GYOTAI Then
                xSql = xSql & " AND " & xMaster & ".業態CD IN ( " & xstrGyotaiCd & " ) "
            '店舗選択時
            Else            
                xSql = xSql & " AND M_店舗.業態CD IN ( " & xstrGyotaiCd & " ) "
            End If
        End If
    End If    
    
    '◆発注分類設定単位が店舗の場合
    If xintUnit = P_CON_UNIT_TENPO Then
        '◆店舗セレクトが選択無し以外の場合
        If left(xstrTenpoCd,1) <> "0" Then
            xSql = xSql & " AND " & xMaster & ".店舗CD IN ( " & xstrTenpoCd & " ) "
        End If
    End If
    
    '◆発注分類コードFromが入力済みの場合
    If xstrHacchuCode_From <> "" Then
	    Select Case xintHacchuRange
	        Case P_CON_HACCHURANGE_VALUE        '値指定
	            xSql = xSql & " AND " & xMaster & ".発注分類CD = ?" 
                Call xParameterList.AddNumeric(xstrHacchuCode_From, 4, 0)  '発注分類CD…Numeric(4, 0)
    	    
	        Case P_CON_HACCHURANGE_MULTI        '複数指定	            
                xSql = xSql & " AND " & xMaster & ".発注分類CD IN ( " & xstrHacchuCode_From & " ) "
    	        
	        Case P_CON_HACCHURANGE_FRONTMATCH   '前方一致
	            xSql = xSql & " AND " & xMaster & ".発注分類CD Like ?"      
                Call xParameterList.AddVarchar(xstrHacchuCode_From & "%",5)	'発注分類CD…Varchar(5, 0)
                '※ここだけ文字型として扱う
    	        
	        Case P_CON_HACCHURANGE_FANGE        '範囲指定
	            xSql = xSql & " AND " & xMaster & ".発注分類CD >= ?"
	            Call xParameterList.AddNumeric(xstrHacchuCode_From, 4, 0)   '発注分類CD…Numeric(4, 0)    	           
	    End Select
    End If
    
    '◆発注分類コードToが入力済みの場合
    If xstrHacchuCode_To <> "" Then
        xSql = xSql & " AND " & xMaster & ".発注分類CD <= ?"
        Call xParameterList.AddNumeric(xstrHacchuCode_To, 4, 0)             '発注分類CD…Numeric(4, 0)
    End If
    
    '◆発注分類名称が入力済みの場合
    If xstrHacchuName<>"" Then
		xSql = xSql & " AND " & xMaster & ".発注分類名称 Like ?"
		Call xParameterList.AddVarchar("%" & xstrHacchuName & "%",52)       '発注分類名称…Varchar(52)
	End If
	
	'◆基準日が入力済みの場合
	If Left(xstrRecordDate,4) <> "9999" Then	    
        '使用終了選択時
        If xblnUse_Fin <> "true" Then
            xSql = xSql & " AND " & xMaster & ".使用終了日 >= ?"
            Call xParameterList.AddVarchar(LEFT(xstrRecordDate,10),10)   '基準日…Varchar(10)            
        End If
        
        '--使用中選択時
        If xblnUse_Now <> "true" Then
            xSql = xSql & " AND ( "
            xSql = xSql & xMaster & ".使用終了日 < ?"
            Call xParameterList.AddVarchar(LEFT(xstrRecordDate,10),10)   '基準日…Varchar(10)
            xSql = xSql & " OR " & xMaster & ".使用開始日 > ? )"
            Call xParameterList.AddVarchar(LEFT(xstrRecordDate,10),10)   '基準日…Varchar(10)            
        End If
        
        '--使用開始前選択時
        If xblnUse_Before <> "true" Then
            xSql = xSql & " AND " & xMaster & ".使用開始日 <= ? "
            Call xParameterList.AddVarchar(LEFT(xstrRecordDate,10),10)   '基準日…Varchar(10)
        End If        
    End If
    
    '◆使用業務区分が入力済みの場合
    If xblnGyomuOr = "true" OR xblnGyomuHacchu = "true" OR xblnGyomuZaiko = "true" Then
        xSql = xSql & " AND( " 
        
        If xblnGyomuOr = "true" Then
            xSql = xSql & xMaster & ".使用区分 = 0 "
            If xblnGyomuHacchu = "true" OR xblnGyomuZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If xblnGyomuHacchu = "true" Then
            xSql = xSql & xMaster & ".使用区分 = 1 "
            If xblnGyomuZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If xblnGyomuZaiko = "true" Then
            xSql = xSql & xMaster & ".使用区分 = 2 "
        End If
        
        xSql = xSql & " ) " 
    End If       
    
    xSql = xSql & " GROUP BY "
    xSql = xSql & xMaster & ".発注分類CD, "
    xSql = xSql & xMaster & ".発注分類名称, "
    xSql = xSql & xMaster & ".使用開始日, "
    xSql = xSql & xMaster & ".使用終了日, "
    xSql = xSql & xMaster & ".使用区分, "
    xSql = xSql & xMaster & ".企業CD, "

    If xintUnit = P_CON_UNIT_TENPO Then
        '「店舗」選択時
        xSql = xSql & "M_店舗.店舗名称, "
        xSql = xSql & xMaster & ".店舗CD,"
        xSql = xSql & "M_店舗.業態CD "
    Else
        '「業態」選択時
        xSql = xSql & "M_業態.業態名称, "
        xSql = xSql & xMaster & ".業態CD "
    End If
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xintKensaku = P_CON_RESULT_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        xintKensaku = P_CON_RESULT_ERROR
        afInsertWork_MeisaiSearch = False
    End Select

    Set xParameterList = Nothing
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      [発注分類CD] "   ' 0
    xSql = xSql & "    , [発注分類名称] " ' 1
    xSql = xSql & "    , [使用開始日] "   ' 2
    xSql = xSql & "    , [使用終了日] "   ' 3
    xSql = xSql & "    , [使用区分] "     ' 4
    xSql = xSql & "    , CASE [件数]  "
    xSql = xSql & "        WHEN - 1 THEN '読込中'  "
    xSql = xSql & "        ELSE CONVERT(VARCHAR, [件数])  "
    xSql = xSql & "        END AS 件数 "  ' 5
    If xintUnit = P_CON_UNIT_TENPO Then
        '発注分類設定単位 =「店舗」の場合
        xSql = xSql & "    , [店舗名称] " ' 6
    Else
        '発注分類設定単位 =「業態」の場合
        xSql = xSql & "    , [業態名称] " ' 6
    End If
    xSql = xSql & "    , [店舗CD] "       ' 7
    xSql = xSql & "    , [業態CD] "       ' 8
    xSql = xSql & "    , [企業CD] "       ' 9
    xSql = xSql & "FROM "
    xSql = xSql & "    [WM_オーダーブックダウンロード_検索用] "
    xSql = xSql & "WHERE "
    xSql = xSql & "    SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND サーバー名  = ? "
    xSql = xSql & "ORDER BY "
    If xintUnit = P_CON_UNIT_TENPO Then
        '「店舗」選択時
        xSql = xSql & "WM_オーダーブックダウンロード_検索用.店舗CD"
        xSql = xSql & ",WM_オーダーブックダウンロード_検索用.発注分類CD"
    Else
        '「業態」選択時
        xSql = xSql & "WM_オーダーブックダウンロード_検索用.業態CD"
        xSql = xSql & ",WM_オーダーブックダウンロード_検索用.発注分類CD"
    End If

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時
    Call xParameterList.AddVarchar(cfGetServerName(), 20)   'サーバー名

    xintSearchResult = cfMkSearchTbl_Param(xSql, xParameterList, xintHoukou, xintMaxCount, xintRcdNum, xRcdCount, xResultTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xintSearchResult
    Case SQL_NG
        xintKensaku = P_CON_RESULT_ERROR        
    Case SQL_DATA_NONE
        xintKensaku = P_CON_RESULT_NONE        
    Case Else
        xintKensaku = P_CON_RESULT_SUCCESS
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No34 by 吉村
'************************************************************************
Sub asCreateHtml_Meisai_Search
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

Dim xPage				    '現在ページ
Dim xPageMax			    '総ページ数
Dim xblnNextBtn			    '次ページボタン制御用
Dim xblnBackBtn			    '前ページボタン制御用
Dim xstrSelected
Dim aparrDisplayCount(6)	'-- 表示件数セレクト

	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100   
	
	' 現在ページ
	xPage = xintRcdNum/xintMaxCount + 1
	
	' 総ページ数
	xPageMax = (xRcdCount + xintMaxCount - 1) \ xintMaxCount

	'ページ判定処理
	Select Case xintSearchResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xblnNextBtn="display:none;"
		xblnBackBtn="display:none;"
	Case BUTTON_BACK
	'最後のページのときの処理
		xblnNextBtn="display:none;"
		xblnBackBtn=""
	Case BUTTON_BOTH
	'途中のページのときの処理
		xblnNextBtn=""
		xblnBackBtn=""
	Case BUTTON_NEXT
	'最初のページのときの処理
		xblnNextBtn=""
		xblnBackBtn="display:none;"
	End Select
%>

<!--検索条件部-->
<div class="divKensakuFrame" style="height:auto; width:800px">
<table width="100%">
    
    <!--ログインユーザが仕入先の場合表示-->
    <% If apstrComType = CON_SIIRE Then %>
    <tr>
        <td width="110px">企業名</td>
        <td width="20px">&nbsp;：&nbsp;</td>
        <td width="auto" class="cell_left"><%= xstrKigyoNm %></td>
    </tr>
    <% End If %>
    
    <!--ログインユーザが本部・仕入先の場合表示-->
    <% If apstrComType = CON_HONBU OR apstrComType = CON_SIIRE Then %>
    <tr>
        <td width="110px">発注分類設定単位</td>
        <td width="20px">&nbsp;：&nbsp;</td>
        <td width="auto" class="cell_left"><%= cfIIf(xintUnit = P_CON_UNIT_GYOTAI,"業態","店舗") %></td>
    </tr>
    <tr>
        <td width="110px">業態名</td>
        <td width="20px">&nbsp;：&nbsp;</td>
        <td width="auto" class="cell_left"><%= xstrGyotaiNm %></td>
        
        <% If xintUnit = P_CON_UNIT_TENPO Then %>
        <td width="90px">店舗名</td>
        <td width="20px">&nbsp;：&nbsp;</td>
        <td width="230px" class="cell_left"><%= xstrTenpoNm %></td>
        <% End If %>
    </tr>
    <% End If %>
    
    <tr>
        <td width="110px">基準日</td>
        <td width="20px">&nbsp;：&nbsp;</td>
        <td width="auto" class="cell_left"><%= xstrKitenNm %></td>
        
        <% If xblnGyomuFlg = "True" Then %>
            <td width="90px">使用業務区分</td>
            <td width="20px">&nbsp;：&nbsp;</td>
            <td width="230px" class="cell_left"><%= xstrGyomuNm %></td>
        <% End If %>
    </tr> 
</table>
</div>

<!--ページ部-->
<table style="width:800px; margin-left:20px; margin-top:5px; margin-bottom:5px;">
    <colgroup>
		<col width="100px"> <!--全選択-->
		<col width="100px"> <!--全選択解除-->
		<col width="100px"> <!--先頭へ-->
		<col width="80px">  <!--前へ-->
		<col width="400px"> <!--ページ切替-->
		<col width="80px">  <!--次へ-->
		<col width="100px"> <!--最終ページへ-->
		<col width="200px"> <!--件数切替-->	
	</colgroup>
	<tr>	    
	    <td>
	        <!-- 全選択 -->
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" class="img_button" name="imgAllCheck" alt="全選択"></td>
		<td>
			<!-- 全解除 -->
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" name="imgNoAllCheck" alt="全選択解除"></td>
		<td >
            <!--先頭へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV2 %>" class="img_button" name="imgFirstPage" alt="先頭ページに戻る" style="<%= xblnBackBtn%>">
        </td>
		<td>
		    <!--前へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_PREV %>"  class="img_button" name="imgPrevPage"  alt="前ページに戻る"   style="<%= xblnBackBtn%>">
        </td>
		<td class="cell_center">
            <!--ページ切替-->
            <select id="selPage" name="selPage" onchange="asPageChange(this.value);">
            <% For xIdx = 1 To xPageMax
                xstrSelected = ""
                If xIdx = CLng(xPage) Then	
                    xstrSelected = "selected"
                End If %>			
                <option value="<%= xIdx %>" <%=xstrSelected%>><%= xIdx %></option>
            <% Next %>   
            </select> / <%=xPageMax%>ページ&nbsp（<%=xRcdCount%>件）
		</td>
		<td>
            <!--次へ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" name="imgNextPage" alt="次ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td>
            <!--最終ページへ-->
            <img src="<%= G_CON_IMG_BTN_PAGE_NEXT2 %>" class="img_button" name="imgLastPage" alt="最終ページに進む" style="<%=xblnNextBtn%>">
        </td>
		<td class="cell_center ">
            <!--件数切替-->
            <select id="selKensu" name="selHyojiKensu" onchange="asKensuChange();">
            <% For xIdx = 0 To Ubound(aparrDisplayCount)
                xstrSelected = ""
                If CLng(xintMaxCount) = CLng(aparrDisplayCount(xIdx)) Then
                    xstrSelected = "selected"
                End If %>
                <option value="<%=aparrDisplayCount(xIdx)%>" <%=xstrSelected%>><%=aparrDisplayCount(xIdx)%></option>
            <% Next %>
            </select>&nbsp;件</td>
        </td>
	</tr>
</table>

<!--明細部-->
<div id="idDisplayMeisai">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:auto">
	    <colgroup>
		    <col width="auto"><!--選択-->
		    <col width="auto"><!--業態名-->
		    <col width="auto"><!--発注分類コード-->
		    <col width="auto"><!--発注分類名称-->
		    <col width="auto"><!--使用期間（開始日）-->
		    <col width="auto"><!--使用期間（終了日）-->
		    <% If xblnGyomuFlg = "True" Then %>
    		    <col width="auto"><!--使用業務区分（発注）-->
	    	    <col width="auto"><!--使用業務区分（在庫）-->
	    	<% End If %>
		    <col width="40px"><!--件数-->
		    <col width="auto"><!--OB印刷-->
		    <col width="auto"><!--ダウンロード-->
	    </colgroup>

	    <!-- ヘッダ部 -->
	    <tr>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>選択</td>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap><%= cfIIf(xintUnit = P_CON_UNIT_GYOTAI,"業態名","店舗名") %></td>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>発注分類コード</td>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>発注分類名称</td>		    
    		<td class="common_search_cell_header cell_center" colspan="2" nowrap>使用期間</td>	
    		<% If xblnGyomuFlg = "True" Then %>
	    	    <td class="common_search_cell_header cell_center" colspan="2" nowrap>使用業務区分</td>
	    	<% End If %>
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>件数</td>	
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>OB印刷</td>	
		    <td class="common_search_cell_header cell_center" rowspan="2" nowrap>ダウンロード</td>	
		</tr>
		<tr>
		    <td class="common_search_cell_header cell_center" nowrap>開始日</td>
		    <td class="common_search_cell_header cell_center" nowrap>終了日</td>
		    <% If xblnGyomuFlg = "True" Then %>
    		    <td class="common_search_cell_header cell_center" nowrap>発注</td>
		        <td class="common_search_cell_header cell_center" nowrap>在庫</td>
		    <% End If %>
	    </tr>

	    <!-- データ部 -->
	    <% For xIdx = 0 To ubound(xResultTbl,2) %>
            <tr>
                <!--選択-->
                <td class="cell_field cell_center" nowrap> 
                    <input type="checkbox" id="chk_<%= xIdx %>" class="dlTarget" checked/>
                </td>
                
                <!--業態名/店舗名-->
                <td class="cell_field cell_left" nowrap> 
                    <%= xResultTbl(P_CON_MEISAI_NAME,xIdx) %>
                </td>
                
                <!--発注分類コード-->
                <td class="cell_field cell_right" nowrap> 
                    <%= xResultTbl(P_CON_MEISAI_HACCHU_CD,xIdx) %>
                </td>
                
                <!--発注分類名称-->
                <td class="cell_field cell_left" nowrap> 
                    <%= xResultTbl(P_CON_MEISAI_HACCHU_NM,xIdx) %>
                </td>
                
                <!--使用期間（開始日）-->
                <td class="cell_field cell_center" nowrap> 
                    <% If xResultTbl(P_CON_MEISAI_STARTDAY,xIdx) = "0000/00/00" OR xResultTbl(P_CON_MEISAI_STARTDAY,xIdx) = "9999/99/99" Then %>
                        設定無し
                    <% Else %>
                        <%= Format(xResultTbl(P_CON_MEISAI_STARTDAY,xIdx),"yyyy年mm月dd日") %>
                    <% End If %>
                </td>

                <!--使用期間（終了日）-->
                <td class="cell_field cell_center" nowrap>
                    <% If xResultTbl(P_CON_MEISAI_ENDDAY,xIdx) = "0000/00/00" OR xResultTbl(P_CON_MEISAI_ENDDAY,xIdx) = "9999/99/99" Then %>
                        設定無し
                    <% Else %>
                        <%= Format(xResultTbl(P_CON_MEISAI_ENDDAY,xIdx),"yyyy年mm月dd日") %>
                    <% End If %> 
                </td>
                
                <% If xblnGyomuFlg = "True" Then %>
                    <!--業務使用区分（発注）-->
                    <td class="cell_field cell_center" nowrap>
                        <% If CInt(xResultTbl(P_CON_MEISAI_KUBUN,xIdx)) = 0 OR CInt(xResultTbl(P_CON_MEISAI_KUBUN,xIdx)) = 1 Then %>
                            ○
                        <% End If %>
                    </td>
                    
                    <!--業務使用区分（在庫）-->
                    <td class="cell_field cell_center" nowrap>
                        <% If CInt(xResultTbl(P_CON_MEISAI_KUBUN,xIdx)) = 0 OR CInt(xResultTbl(P_CON_MEISAI_KUBUN,xIdx)) = 2 Then %>
                            ○
                        <% End If %>
                    </td>
                <% End If %>
                
                <!--件数-->
                <td class="cell_field cell_right" nowrap>
                    <div id="spanShokuzaiCount_<%= xIdx %>" class="clsShokuzaiCount"><%= xResultTbl(P_CON_MEISAI_COUNT,xIdx) %></div>
                </td>
                
                <!--OB印刷-->
                <td class="cell_field cell_center" nowrap>                     
                    <img src="<% = G_CON_IMG_BTN_OBPRINT %>" class="img_button" name="imgOBInsatu" alt="オーダーブック印刷" onclick="asHiddenSet_Print(<%= xIdx %>); asOBPrintSubmit();"></td>
                </td>
                
                <!--ダウンロード-->
                <td class="cell_field cell_center" nowrap> 
                    <img src="<% = G_CON_IMG_BTN_DOWNLOAD_YELLOW %>" class="img_button" name="imgDownload" alt="ダウンロード" value="<%=xIdx%>"></td>
                </td>
            </tr>
            <!--行毎のhidden項目-->            
            <input type="hidden" id="hidTenpo_<%= xIdx %>"  value="<%=xResultTbl(P_CON_MEISAI_TENPO_CD,xIdx)%>">    <!--店舗CD -->
            <input type="hidden" id="hidGyotai_<%= xIdx %>" value="<%=xResultTbl(P_CON_MEISAI_GYOTAI_CD,xIdx)%>">   <!--業態CD-->
            <input type="hidden" id="hidHacchu_<%= xIdx %>" value="<%=xResultTbl(P_CON_MEISAI_HACCHU_CD,xIdx)%>">   <!--発注分類CD-->
        <% Next %>
    </table>
    
    <% 'ページ切替用hidden項目 %>
    <input type="hidden" id="hidKigyo"   name="hidKigyo"   value="<%=xlngKigyoCd%>">    <!--企業CD -->
    <input type="hidden" id="hidRcdNum"  name="hidRcdNum"  value="<%=xintRcdNum%>">     <!--検索開始位置（Ajax受け渡し) -->
    <input type="hidden" id="hidMaxPage" name="hidMaxPage" value="<%=xPageMax%>">       <!--最大ページ数-->
    <input type="hidden" id="hidViewRcd" name="hidViewRcd" value="<%=ubound(xResultTbl,2)+1%>">   <!--表示件数-->


    <input type="hidden" id="hidUnit"           value ="<%=xintUnit%>">             <!--発注分類設定単位-->
    <input type="hidden" id="hidUnapproved"     value ="<%=xintMishouFlg%>">        <!--企業未承認-->
    <input type="hidden" id="hidWorkCreateDate" value ="<%=apstrWorkCreateDate%>">  <!--ワーク作成日時(明細部用)-->
    
    <div id="divDownload"><!--ダウンロード用-->
        <input type="hidden" id="hidWorkCreateDate_Download"> <!--ワーク作成日時(ダウンロード用)-->
    </div>
</div>
<%
End Sub
%>

<%
Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, xstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		
		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
		    xstrBumonNm = xTempTbl(1, 0)
		End If
		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>
