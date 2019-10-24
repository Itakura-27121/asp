<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../tgr520/const.asp"-->
<!--#INCLUDE FILE="../tgr520/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名　  : preview_ajax.asp
'*  機能概要        : オーダブック作成のプレビュー画面を表示
'*  備考            :
'*  更新履歴        : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    '■変数宣言
	Dim aplngResultCode			'検索処理結果
    Dim apstrSysDate	        'ｼｽﾃﾑ日付
	Dim apstrSysDate_Sub	    'ｼｽﾃﾑ日付（年月日）
	Dim apintComType            '利用者区分
    Dim agObjArgument_Tenpo     '[VM企業店舗食材]使用関数の引数
    Dim agObjArgument_Gyotai    '[VM企業業態食材]使用関数の引数
    
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    Dim rptServer
    Dim fName
    Dim xobjSvf
    Dim bRunSuccess
	Dim iWhichRpt
	Dim apstrSql
    
    '帳票設定の取得項目
    Dim xstrJoinSql             '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoCD_L       '表示項目名_企業LCD
    Dim xstrItemKigyoNM_L       '表示項目名_企業L名称
    Dim xstrItemKigyoDisp_R     '表示項目名_企業R
    Dim xstrItemTenpoNM         '表示項目名_店舗名称
      
    'POST値    
    Dim apintFcKubun            'FC区分
    Dim apstrWorkCreateDate     '作成日時
    Dim aplngKigyoCd	        '企業コード（ﾕｰｻﾞにより変化）
    Dim apintGyotaiCd	        '業態コード
    Dim aplngTenpoCd        	'店舗コード
    Dim apstrHacchuCd	        '発注分類コード    
    Dim apintTitleCd	        'タイトルコード    
    Dim apstrPhase              '帳票区分
    Dim apintPreviewMode        '出力順
    Dim apstrKizyunDay          '基準日
    Dim apstrGyomu_Or           '使用業務区分(発注・在庫)
    Dim apstrGyomuHacchu        '使用業務区分(発注でのみ使用)
    Dim apstrGyomuZaiko         '使用業務区分(在庫でのみ使用)
    Dim apstrKeppinOrFriwake    '対象食材(欠品・振分商品のみ)
    Dim xintUpdateFlg           '更新フラグ(0:コマンドボタンよりプレビュー  1:仕入先一覧明細よりワーク更新後プレビュー)
    Dim xlngTenpoIndex          '店舗INDEX

    Dim aplngSVGRironZaikoInsertCnt  'SVG_理論在庫確認へのInsert件数
    
    Dim apstrKizyunDayGatsudoEndDay '基準日時点の月度終了日
    
	'■POSTされた値を取得
    Dim apRequestDataMap
    Set apRequestDataMap = New RequestDataMap
    agstrLogName     = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintFcKubun     = apRequestDataMap.GetLng("intFcMode", 0)      'FC区分
    xlngTenpoIndex   = apRequestDataMap.GetLng("intTenpo", 0)       '店舗コード
    apstrHacchuCd	 = apRequestDataMap.GetStr("strHacchuCd")       '発注分類コード    
    apstrPhase       = apRequestDataMap.GetStr("hidPhase")          '帳票区分
    apintPreviewMode = apRequestDataMap.GetLng("intPreviewMode", 1) '出力順
    apstrKizyunDay   = apRequestDataMap.GetStr("strKizyunDay")      '基準日
	apstrGyomu_Or    = apRequestDataMap.GetStr("strGyomuOr")        '使用業務区分(発注・在庫)
	apstrGyomuHacchu = apRequestDataMap.GetStr("strGyomuHacchu")    '使用業務区分(発注でのみ使用)
	apstrGyomuZaiko  = apRequestDataMap.GetStr("strGyomuZaiko")     '使用業務区分(在庫でのみ使用)
    apstrKeppinOrFriwake = apRequestDataMap.GetStr("strKeppinOrFriwake") '対象食材(欠品・振分商品のみ)
	xintUpdateFlg    = apRequestDataMap.GetLng("intMode",0)
    apstrKitenDay   = apRequestDataMap.GetStr("strKitenDay")       '基点日
    apintKessanDay  = apRequestDataMap.GetLng("intKessanDay" , 99) '決算日
    apintGatsudoFlg = apRequestDataMap.GetLng("intGatsudoFlg" , 0) '月度ﾌﾗｸﾞ

    apstrZaikoShimeGetsuStartDay = apRequestDataMap.GetStr("strZaikoShimeGetsuStartDay")       '在庫締年月度開始日
    apstrYokugetsuEndDay         = apRequestDataMap.GetStr("strZaikoKikanYokugetsuEndDay")     '在庫期間翌月終了日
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
	' 値セット
	'--------------------------------------------------	
	apstrSysDate = cfSetDatetime()
	apstrSysDate_Sub = Left(cfSetDatetime(),10)
	apintComType    = Trim(Session("wk_ComType"))		
    apintFcMode     = G_CON_FC_MODE_NORMAL
    
    Call csCollectOperationLog("プレビュー")
    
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
    End IF
        
	'<企業コード>
    aplngKigyoCd = aplngLogonKigyoCd   'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)    
        
	'<共通SQL関数>
	Set agObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
	agObjArgument_Tenpo.Select_KigyoItem = True
	agObjArgument_Tenpo.Select_ShiiresakiItem = True
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()		
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case aplngResultCode
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
	        If Not(afOpenReportHTML) Then 
		        Response.Write("err_report")
            End If
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
            Response.Write("data_none")
	Case Else                   		'エラー発生
        If aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE Then
		    Response.Write("err_retry_possible")
        Else
		    Response.Write("err")
        End If
	End Select
	
	'操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
	    Call cfSrchWriteEndLog(false,apstrSysDate)
    End If
    
    '--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
    
    '--------------------------------------------------------
	' 明細表示用データを更新
	'--------------------------------------------------------
	If xintUpdateFlg = 1 Then
	    If Not afUpdateWork_Input() Then
		    Exit Sub
	    End If
	End If

    'ワークテーブル作成前に登録件数用変数を初期化
    aplngSVGRironZaikoInsertCnt = 0

	'----------------------------------
    ' ワークテーブルの作成（仕入先分）
    '----------------------------------
    If Not afCreateWk(0) Then
	    Exit Sub
    End If
    
    '----------------------------------
    ' ワークテーブルの作成（配送部門分）
    '----------------------------------
    If Not afCreateWk(1) Then
	    Exit Sub
    End If

    'SVG_理論在庫確認にデータが1件も登録されなければ検索データなしとして処理中断
    If aplngSVGRironZaikoInsertCnt = 0 Then
        aplngResultCode = P_CON_MEISAI_KENSAKU_NONE
        Exit Sub
    End If
    
    '----------------------------------
    '基準日より対象月度の終了日を求める
    '----------------------------------
    apstrKizyunDayGatsudoEndDay = afGetGatsudoEndDayFromKizyunDay()

	'--------------------------------------------------------
    ' 一時ワークテーブル「WG_理論在庫確認_XXXX」の削除・登録
    '--------------------------------------------------------
    If Not afRegistWGRironZaikoKakunin() Then
        Exit Sub
    End If
    
    '----------------------------------
    ' 帳票表示設定の取得
    '----------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd,aplngLogonTenpoCd,apstrComType,"SVG_理論在庫確認","企業CD","店舗CD",xstrJoinSql,xstrItemKigyoCD_L,xstrItemKigyoNM_L,xstrItemKigyoDisp_R,xstrItemTenpoNM,False) Then
		Exit Sub
	End If

    '----------------------------------
    ' 帳票表示設定の変換(NULL→'')
    '----------------------------------
	If xstrItemKigyoCD_L = "NULL" Then
	    xstrItemKigyoCD_L = 0
	End If
	If xstrItemKigyoNM_L = "NULL" Then
	    xstrItemKigyoNM_L = "''"
	End If

	'----------------------------------
	' 企業情報の更新
	'----------------------------------
	If Not afUpdateKigyo() Then
	    Exit Sub
    End If
    
	'----------------------------------
	' 在庫情報更新
	'----------------------------------
	If Not afUpdateZaikoInfo() Then
	    Exit Sub
    End If
	
	'----------------------------------
	' ワークデータ取得SQLの作成
	'----------------------------------
	apstrSql = afCreateSql()			

    If apstrSql <> "" Then
        aplngResultCode = P_CON_MEISAI_KENSAKU_SUCCESS
    End If
End Sub
%>

<% 
Function afCreateWk(pKbn)
'************************************************************************
'*  関数名　　: afCreateWk() 
'*  機能概要　: WK作成部分をafOpenRptより分離
'*  引数　　　: pKbn 0…仕入先分　1…配送部門分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
on error resume next
    afCreateWk = false

    Dim xDBResult
    Dim xParameterList

    Set xParameterList = New ParameterList
    
    If pKbn = 0 Then
        xSql = xSql & "DELETE FROM SVG_理論在庫確認 "
        xSql = xSql & "WHERE 作成日時 = ?"
        xSql = xSql & "  AND  AspitID = ? "
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

        'DELETE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_Zaiko(preview_ajax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select

        xParameterList.Clear()
    End If
    xSql = ""
    xSql = xSql & "INSERT INTO  [SVG_理論在庫確認] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & "  , [AspitID]"
    xSql = xSql & "  , [改ﾍﾟｰｼﾞCD]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [店舗名称]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [部門名称]"
    xSql = xSql & "  , [発注分類CD]"
    xSql = xSql & "  , [発注分類名称]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [仕入先名称]"
    xSql = xSql & "  , [基準日]"
    xSql = xSql & "  , [第一優先順位]"
    xSql = xSql & "  , [第二優先順位]"
    xSql = xSql & "  , [大分類CD]"
    xSql = xSql & "  , [中分類CD]"
    xSql = xSql & "  , [食材CD]"
    xSql = xSql & "  , [商品名称]"
    xSql = xSql & "  , [規格]"
    xSql = xSql & "  , [入数]"
    xSql = xSql & "  , [単価単位]"
    xSql = xSql & "  , [ロケーション名称]"
    xSql = xSql & ")"
	
	'取得項目
	xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "   ? AS 作成日時 "
    xSql = xSql & " , ? AS AspitID "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
	xSql = xSql & ",CASE WHEN OB表改ﾍﾟｰｼﾞ有無 = 0 OR OB表改ﾍﾟｰｼﾞ有無 IS NULL THEN"
	xSql = xSql & "      RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+'000000000000'"
	xSql = xSql & " ELSE RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+RIGHT('0000'+CONVERT(VARCHAR,ISNULL(仕入先優先順位,99)),4)"
	If Cint(pKbn)=0 Then
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.仕入先CD),8)"
	Else
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.配送部門CD),8)"
	End If
	xSql = xSql & " END"
	xSql = xSql & ",M_企業.企業CD AS 企業CD"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD AS 店舗CD "
	xSql = xSql & ",TBL_KEY.KEY名称 AS 店舗名称 "
    xSql = xSql & ", 0 AS 部門CD "
    xSql = xSql & ",'' AS 部門名称 "
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
	xSql = xSql & ",発注分類名称"
	If CInt(pKbn)=0 then
		xSql = xSql & ",M_企業仕入先.仕入先CD"
		xSql = xSql & ",M_企業仕入先.仕入先略称"
	Else
		xSql = xSql & ",TBL_食材.配送部門CD AS 仕入先CD "
		xSql = xSql & ",WK_配送.配送部門名 AS 仕入先略称 "
	End If
	xSql = xSql & ", ? AS 基準日 "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)

	'第一優先順位・第二優先順位
	If apintPreviewMode= P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY Then
		xSql = xSql & ",ISNULL(仕入先優先順位,9999)        AS 第一優先順位"
		xSql = xSql & ",ISNULL(TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999) AS 第二優先順位"
	Else
		xSql = xSql & ",ISNULL(ﾛｹｰｼｮﾝﾏｽﾀ.表示順,9999) AS 第一優先順位"
		xSql = xSql & ",ISNULL(ﾛｹｰｼｮﾝﾏｽﾀ.棚番,9999)   AS 第二優先順位"
	End If
	xSql = xSql & ",TBL_食材.大分類CD"
	xSql = xSql & ",TBL_食材.中分類CD"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ",TBL_食材.企業食材名称"
	xSql = xSql & ",ISNULL(TBL_食材.規格,'') AS 規格 "
	xSql = xSql & ",ISNULL(TBL_食材.発注入数,1) AS 入数"
	xSql = xSql & ",ISNULL(M_単位.単位名称,'') AS 単価単位 "
	xSql = xSql & ",ISNULL(ﾛｹｰｼｮﾝﾏｽﾀ.ﾛｹｰｼｮﾝ名称,'') AS ﾛｹｰｼｮﾝ名称 " 
			
	xSql = xSql & " FROM (SELECT M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD KEYCD,M_ｵｰﾀﾞﾌﾞｯｸ.* FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
	xSql = xSql & "       WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
	xSql = xSql & "         AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)
	If Left(CLng(apstrHacchuCd),1) <> "0" Then
	    xSql = xSql & "     AND 発注分類CD IN (" & apstrHacchuCd & ")"
	End If
	    
	'----基準日-------------------------------------------------
	xSql = xSql & "     AND EXISTS ( "
    xSql = xSql & "         SELECT * "
    xSql = xSql & "         FROM M_発注分類 WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "         AND 店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "         AND 発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    '使用開始日・終了日の判断は発注分類セレクト表示の判断と合わせる
    xSql = xSql & "         AND 使用開始日 <= ? "
    xSql = xSql & "         AND 使用終了日 >= ? "
    Call xParameterList.AddVarchar(apstrYokugetsuEndDay, 10)           '在庫期間翌月終了日, varchar(10)
    Call xParameterList.AddVarchar(apstrZaikoShimeGetsuStartDay, 10)   '在庫締年月度開始日, varchar(10)

    '◆使用業務区分が入力済みの場合
    If apstrGyomu_Or = "true" OR apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
        xSql = xSql & " AND( " 
            
        If apstrGyomu_Or = "true" Then  '※在庫・発注で使用ﾁｪｯｸONの場合
            xSql = xSql & " 使用区分 = 0 "
            If apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
                xSql = xSql & " OR "
            End If
        End If
            
        If apstrGyomuHacchu = "true" Then   '※発注でのみ使用ﾁｪｯｸONの場合
            xSql = xSql & " 使用区分 = 1 "
            If apstrGyomuZaiko = "true" Then
                xSql = xSql & " OR "
            End If
        End If
            
        If apstrGyomuZaiko = "true" Then    '※在庫でのみ使用ﾁｪｯｸONの場合
            xSql = xSql & " 使用区分 = 2 "
        End If            
        xSql = xSql & " ) " 
    End If
	xSql = xSql & " ) "
	'---------------------------------------------------------   	    
	    
	xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"
	xSql = xSql & " LEFT JOIN (SELECT 企業店舗食材クエリ.企業CD,企業店舗食材クエリ.店舗CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD,仕入先CD,業者食材CD,規格,取扱開始日,取扱終了日,単価単位,発注入数"
	xSql = xSql & "            FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(agObjArgument_Tenpo) & ") AS 企業店舗食材クエリ "    
	xSql = xSql & "            WHERE 企業店舗食材クエリ.企業CD = ? "
	xSql = xSql & "              AND 企業店舗食材クエリ.店舗CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)
	xSql = xSql & "              AND 企業店舗食材クエリ.開始日 <= ? "
    xSql = xSql & "              AND 企業店舗食材クエリ.終了日 > ? "
    Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		
    Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		  		
	xSql = xSql & ") TBL_食材"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"

	If Cint(pKbn)=0 Then
		'(A)仕入先データ抽出用SQL----------------------------------------------------------
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "  SELECT  "
        xSql = xSql & "      M_店舗仕入先選択.企業CD"
        xSql = xSql & "    , M_店舗仕入先選択.店舗CD"
        xSql = xSql & "    , M_店舗仕入先選択.仕入先CD"
        xSql = xSql & "    , M_店舗仕入先選択.優先順位 AS 仕入先優先順位"
        If xintUpdateFlg = 0 Then
            '通常(コマンドボタン)プレビュー時はM_店舗仕入先選択の設定に関係なく全て出力・全て改ページ有とする(ただし改ページはロケーション順でない場合)
            xSql = xSql & ", " & cfIIf(apintPreviewMode= P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY, 1, 0) & " AS OB表改ﾍﾟｰｼﾞ有無"
            xSql = xSql & "    , 1 AS OB表出力有無"
        Else
            xSql = xSql & ", 仕入先選択ワーク.OB表改ﾍﾟｰｼﾞ有無"
            xSql = xSql & ", 仕入先選択ワーク.OB表出力有無"
        End If
		xSql = xSql & "      FROM M_店舗仕入先選択 WITH(NOLOCK)  "
        If xintUpdateFlg = 1 Then
		    xSql = xSql & "  INNER JOIN WG_理論在庫確認_仕入先一覧 仕入先選択ワーク WITH(NOLOCK) "
            xSql = xSql & "   ON 仕入先選択ワーク.作成日時 = ? "
            xSql = xSql & "  AND 仕入先選択ワーク.AspitID  = ? "
            xSql = xSql & "  AND 仕入先選択ワーク.仕入先CD = M_店舗仕入先選択.仕入先CD "
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
        End If
	    xSql = xSql & "      WHERE M_店舗仕入先選択.企業CD = ? "
	    xSql = xSql & "        AND M_店舗仕入先選択.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
        Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)
		xSql = xSql & " ) 店舗仕入先選択"
		xSql = xSql & "   ON TBL_食材.企業CD   = 店舗仕入先選択.企業CD"
		xSql = xSql & "  AND TBL_食材.仕入先CD = 店舗仕入先選択.仕入先CD"
    
		'------------------------------------------------------------------------------------		
	Else
	    '(B)配送部門データ抽出用SQL--------------------------------------------------------
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & "  SELECT  "
        xSql = xSql & "      M_配送ｵｰﾀﾞﾌﾞｯｸ指定.企業CD"
        xSql = xSql & "    , M_配送ｵｰﾀﾞﾌﾞｯｸ指定.店舗CD"
        xSql = xSql & "    , M_配送ｵｰﾀﾞﾌﾞｯｸ指定.配送部門CD"
        xSql = xSql & "    , 99999 AS 仕入先優先順位 "
        If xintUpdateFlg = 0 Then
            '通常(コマンドボタン)プレビュー時はM_店舗仕入先選択の設定に関係なく全て出力・全て改ページ有とする(ただし改ページはロケーション順でない場合)
            xSql = xSql & ", " & cfIIf(apintPreviewMode= P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY, 1, 0) & " AS OB表改ﾍﾟｰｼﾞ有無"
            xSql = xSql & ", 1 AS OB表出力有無"
        Else
            xSql = xSql & ", 配送部門選択ワーク.OB表改ﾍﾟｰｼﾞ有無"
            xSql = xSql & ", 配送部門選択ワーク.OB表出力有無"
        End If
		xSql = xSql & "  FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WITH(NOLOCK)  "
        If xintUpdateFlg = 1 Then
		    xSql = xSql & "  INNER JOIN WG_理論在庫確認_仕入先一覧 配送部門選択ワーク WITH(NOLOCK) "
            xSql = xSql & "   ON 配送部門選択ワーク.作成日時 = ? "
            xSql = xSql & "  AND 配送部門選択ワーク.AspitID  = ? "
            'WG_理論在庫確認_仕入先一覧.仕入先CDに入っている「"1" + 配送部門CD(0埋め8桁)」のコードから配送部門CD(4桁)のみを抜き出す
            xSql = xSql & "  AND CONVERT(numeric(4,0),RIGHT(配送部門選択ワーク.仕入先CD,4)) = M_配送ｵｰﾀﾞﾌﾞｯｸ指定.配送部門CD "
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
        End If
	    xSql = xSql & "      WHERE M_配送ｵｰﾀﾞﾌﾞｯｸ指定.企業CD = ? "
	    xSql = xSql & "        AND M_配送ｵｰﾀﾞﾌﾞｯｸ指定.店舗CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD, numeric(8,0)
        Call xParameterList.AddNumeric(aplngTenpoCd     , 4, 0)   '店舗CD, numeric(4,0)
        xSql = xSql & ") 店舗仕入先選択 "
		xSql = xSql & "   ON TBL_食材.企業CD    = 店舗仕入先選択.企業CD"
		xSql = xSql & "  AND TBL_食材.配送部門CD= 店舗仕入先選択.配送部門CD"
	End If
		
	xSql = xSql & " LEFT JOIN (SELECT *,店舗名称 KEY名称 FROM M_店舗 WITH(NOLOCK)) TBL_KEY"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.店舗CD"
	xSql = xSql & " LEFT JOIN M_発注分類 WITH(NOLOCK) "
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,店舗名称 配送部門名 FROM M_店舗 WITH(NOLOCK) WHERE 店舗区分=2 AND 企業CD = ? ) WK_配送"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD…Numeric(8, 0)
	xSql = xSql & "   ON TBL_食材.企業CD=WK_配送.企業CD" 
	xSql = xSql & "  AND TBL_食材.配送部門CD=WK_配送.配送部門CD"
	
	xSql = xSql & " LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
	xSql = xSql & "   ON TBL_食材.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND TBL_食材.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_大分類 WITH(NOLOCK) "
	xSql = xSql & "   ON TBL_食材.企業CD=M_大分類.企業CD"
	xSql = xSql & "  AND TBL_食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & " LEFT JOIN M_単位 WITH(NOLOCK) "
	xSql = xSql & "   ON TBL_食材.単価単位=M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業.企業CD"
    
	xSql = xSql & " LEFT JOIN M_中間企業管理 ﾛｹｰｼｮﾝ情報取得対象 WITH(NOLOCK) "
	xSql = xSql & "   ON ﾛｹｰｼｮﾝ情報取得対象.中間企業CD     = TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	xSql = xSql & "  AND ﾛｹｰｼｮﾝ情報取得対象.中間企業店舗CD = TBL_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
	xSql = xSql & "  AND ﾛｹｰｼｮﾝ情報取得対象.ロケーション情報取得対象フラグ = 1 "

	xSql = xSql & " LEFT JOIN (  "
	xSql = xSql & "     SELECT M_ﾛｹｰｼｮﾝ.仕入先CD "
	xSql = xSql & "          , M_ﾛｹｰｼｮﾝ.営業所CD "
	xSql = xSql & "          , M_ﾛｹｰｼｮﾝ設定.業者食材CD "
	xSql = xSql & "          , M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 "
	xSql = xSql & "          , M_ﾛｹｰｼｮﾝ.表示順 "
	xSql = xSql & "          , M_ﾛｹｰｼｮﾝ.棚番 "
	xSql = xSql & "     FROM M_ﾛｹｰｼｮﾝ WITH(NOLOCK) "
	xSql = xSql & "     INNER JOIN M_ﾛｹｰｼｮﾝ設定 WITH(NOLOCK) "
	xSql = xSql & "      ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD "
	xSql = xSql & "     AND M_ﾛｹｰｼｮﾝ設定.棚番     = M_ﾛｹｰｼｮﾝ.棚番 "
	xSql = xSql & " ) ﾛｹｰｼｮﾝﾏｽﾀ "
	xSql = xSql & "   ON ﾛｹｰｼｮﾝﾏｽﾀ.仕入先CD   = ﾛｹｰｼｮﾝ情報取得対象.仕入先CD "
	xSql = xSql & "  AND ﾛｹｰｼｮﾝﾏｽﾀ.営業所CD   = ﾛｹｰｼｮﾝ情報取得対象.仕入先営業所CD "
	xSql = xSql & "  AND ﾛｹｰｼｮﾝﾏｽﾀ.業者食材CD = TBL_食材.業者食材CD "
	
	'【WHERE】
	xSql = xSql & " WHERE"
	xSql = xSql & " TBL_食材.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)		
		
    If Cint(pKbn)=0 Then
    '仕入先の場合---------------------------------------------------------------------------
		xSql = xSql & " AND TBL_食材.配送部門CD=0"
	Else
	'配送の場合-----------------------------------------------------------------------------
		xSql = xSql & " AND TBL_食材.配送部門CD<>0"
	End If
	
	'①業態②店舗共通
	xSql = xSql & " AND ISNULL(OB表出力有無,1) =1"
    If Left(CLng(apstrHacchuCd),1) <> "0" Then       
       xSql = xSql & " AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & apstrHacchuCd & ")"  '発注分類CD
    End If
	xSql = xSql & " AND 取扱終了日>= ?"
	Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		
	
	'---nullが許可されていない為追加--------------------------
	If Cint(pKbn)=0 Then
	'(A)仕入先データ用
        xSql = xSql & " AND TBL_食材.仕入先CD IS NOT NULL "
        xSql = xSql & " AND M_企業仕入先.仕入先CD IS NOT NULL "
    End If
	'---------------------------------------------------------

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWk(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    aplngSVGRironZaikoInsertCnt = aplngSVGRironZaikoInsertCnt + xDBResult.RecordCnt
    
	Set xParameterList = Nothing
	afCreateWk=true

End Function
%>

<%
'************************************************************************
'*  関数名　　: afGetGatsudoEndDayFromKizyunDay() 
'*  機能概要　: 基準日より対象月度を求めその月度の終了日を算出し返却する
'*  引数　　　: 無し
'*  戻り値　　: 月度終了日(String)
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afGetGatsudoEndDayFromKizyunDay()
    Dim xstrGatsudo
    Dim xTemp

	'基準日より当月度を取得しその月度の終了日を求める
	Call csGetGetudo(apstrKizyunDay, apintKessanDay, apintGatsudoFlg, xstrGatsudo)
	Call csGetGetudoDate(xstrGatsudo, apintKessanDay, apintGatsudoFlg, xTemp, apstrKizyunDayGatsudoEndDay)

    afGetGatsudoEndDayFromKizyunDay = apstrKizyunDayGatsudoEndDay
End Function
%>

<%
'************************************************************************
'*  関数名　　: afRegistWGRironZaikoKakunin() 
'*  機能概要　: 一時ワークテーブル「WG_理論在庫確認_XXXX」の削除・登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afRegistWGRironZaikoKakunin()

    afRegistWGRironZaikoKakunin = False
    
	'-------------------------------------------------
    ' 「WG_理論在庫確認_在庫F」の削除・登録
    '-------------------------------------------------
    If Not afDeleteInsertWGRironZaikoKakunin_Zaiko() Then
        Exit Function
    End If
    
	'-------------------------------------------------
    ' 「WG_理論在庫確認_出庫F」の削除・登録
    '-------------------------------------------------
    If Not afDeleteInsertWGRironZaikoKakunin_Shukko() Then
        Exit Function
    End If
    
	'-------------------------------------------------
    ' 「WG_理論在庫確認_入荷データ」の削除・登録
    '-------------------------------------------------
    If Not afDeleteInsertWGRironZaikoKakunin_NyuukaData() Then
        Exit Function
    End If

	'-------------------------------------------------
    ' 「WG_理論在庫確認_出荷データ」の削除・登録
    '-------------------------------------------------
    If Not afDeleteInsertWGRironZaikoKakunin_ShukkaData() Then
        Exit Function
    End If

    afRegistWGRironZaikoKakunin = True

End Function    
%>

<%
'************************************************************************
'*  関数名　　: afDeleteInsertWGRironZaikoKakunin_Zaiko() 
'*  機能概要　: 一時ワークテーブル「WG_理論在庫確認_在庫F」の削除・登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afDeleteInsertWGRironZaikoKakunin_Zaiko()
    Dim xDBResult
    Dim xParameterList

    afDeleteInsertWGRironZaikoKakunin_Zaiko = False
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM WG_理論在庫確認_在庫F "
    xSql = xSql & "WHERE 作成日時 = ?"
    xSql = xSql & "  AND  AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_Zaiko(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "INSERT INTO WG_理論在庫確認_在庫F( "
    xSql = xSql & "  作成日時"
    xSql = xSql & "  , AspitID"
    xSql = xSql & "  , 企業CD"
    xSql = xSql & "  , 店舗CD"
    xSql = xSql & "  , 部門CD"
    xSql = xSql & "  , 企業食材CD"
    xSql = xSql & "  , 現在庫数"
    xSql = xSql & ")"
    xSql = xSql & " SELECT "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , G_在庫F.部門CD"
    xSql = xSql & "  , G_在庫F.企業食材CD"
    xSql = xSql & "  , G_在庫F.現在庫数 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT DISTINCT "
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "    , [AspitID]"
    xSql = xSql & "    , [企業CD]"
    xSql = xSql & "    , [店舗CD]"
    xSql = xSql & "    , [部門CD]"
    xSql = xSql & "    , [食材CD]"
    xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)    
    xSql = xSql & " ) 理論在庫確認ワーク "
    xSql = xSql & " INNER JOIN G_在庫F WITH(NOLOCK) "
    xSql = xSql & "   ON 理論在庫確認ワーク.企業CD = G_在庫F.企業CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.店舗CD = G_在庫F.店舗CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.部門CD = G_在庫F.部門CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.食材CD = G_在庫F.企業食材CD "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_Zaiko(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    afDeleteInsertWGRironZaikoKakunin_Zaiko = True

    Set xParameterList = Nothing

End Function    
%>

<%
'************************************************************************
'*  関数名　　: afDeleteInsertWGRironZaikoKakunin_Shukko() 
'*  機能概要　: 一時ワークテーブル「WG_理論在庫確認_出庫F」の削除・登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afDeleteInsertWGRironZaikoKakunin_Shukko()
    Dim xDBResult
    Dim xParameterList

    afDeleteInsertWGRironZaikoKakunin_Shukko = False
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM WG_理論在庫確認_出庫F "
    xSql = xSql & "WHERE 作成日時 = ?"
    xSql = xSql & "  AND  AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_Shukko(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "INSERT INTO WG_理論在庫確認_出庫F("
    xSql = xSql & "  作成日時"
    xSql = xSql & "  , AspitID"
    xSql = xSql & "  , 企業CD"
    xSql = xSql & "  , 店舗CD"
    xSql = xSql & "  , 部門CD"
    xSql = xSql & "  , 出庫日"
    xSql = xSql & "  , 企業食材CD"
    xSql = xSql & "  , 出庫数量"
    xSql = xSql & ")"
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , G_出庫F.部門CD"
    xSql = xSql & "  , G_出庫F.出庫日"
    xSql = xSql & "  , G_出庫F.企業食材CD"
    xSql = xSql & "  , G_出庫F.出庫数量"
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT DISTINCT "
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "    , [AspitID]"
    xSql = xSql & "    , [企業CD]"
    xSql = xSql & "    , [店舗CD]"
    xSql = xSql & "    , [部門CD]"
    xSql = xSql & "    , [食材CD]"
    xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND AspitID  = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)    
    xSql = xSql & " ) 理論在庫確認ワーク "
    xSql = xSql & " INNER JOIN G_出庫F WITH(NOLOCK) "
    xSql = xSql & "   ON 理論在庫確認ワーク.企業CD = G_出庫F.企業CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.店舗CD = G_出庫F.店舗CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.部門CD = G_出庫F.部門CD "
    xSql = xSql & "  AND 理論在庫確認ワーク.食材CD = G_出庫F.企業食材CD "
    xSql = xSql & " WHERE G_出庫F.出庫区分 = 1 " '出庫区分=入力出庫が対象
    xSql = xSql & "   AND G_出庫F.出庫日 >= ? "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)               '基準日, varchar(10)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_Shukko(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    afDeleteInsertWGRironZaikoKakunin_Shukko = True

    Set xParameterList = Nothing

End Function    
%>

<%
'************************************************************************
'*  関数名　　: afDeleteInsertWGRironZaikoKakunin_NyuukaData() 
'*  機能概要　: 一時ワークテーブル「WG_理論在庫確認_入荷データ」の削除・登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afDeleteInsertWGRironZaikoKakunin_NyuukaData()
    Dim xDBResult
    Dim xParameterList

    afDeleteInsertWGRironZaikoKakunin_NyuukaData = False
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM WG_理論在庫確認_入荷データ "
    xSql = xSql & "WHERE 作成日時 = ?"
    xSql = xSql & "  AND  AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_NyuukaData(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "INSERT INTO WG_理論在庫確認_入荷データ("
    xSql = xSql & "    作成日時"
    xSql = xSql & "  , AspitID"
    xSql = xSql & "  , 企業CD"
    xSql = xSql & "  , 店舗CD"
    xSql = xSql & "  , 部門CD"
    xSql = xSql & "  , 入荷日"
    xSql = xSql & "  , 検品ﾌﾗｸﾞ "
    xSql = xSql & "  , 企業食材CD"
    xSql = xSql & "  , 仕入数量"
    xSql = xSql & ")"
    '------------
    '--未検品分--
    '------------
    xSql = xSql & " SELECT  "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , S_入出荷予定伝票HF.精算仕入日"
    xSql = xSql & "  , S_入出荷予定伝票HF.検品ﾌﾗｸﾞ "
    xSql = xSql & "  , S_入出荷予定伝票MF.企業食材CD"
    xSql = xSql & "  , SUM(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * S_入出荷予定伝票MF.仕入数量) AS 仕入数量 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT DISTINCT "
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "    , [AspitID]"
    xSql = xSql & "    , [企業CD]"
    xSql = xSql & "    , [店舗CD]"
    xSql = xSql & "    , [部門CD]"
    xSql = xSql & "    , [仕入先CD]"
    xSql = xSql & "    , [食材CD]"
    xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND AspitID  = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)    
    xSql = xSql & " ) 理論在庫確認ワーク "
    xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "
    xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD   = 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  AND S_入出荷予定伝票HF.店舗CD   = 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  AND S_入出荷予定伝票HF.部門CD   = 理論在庫確認ワーク.部門CD "
    xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 理論在庫確認ワーク.仕入先CD"
    xSql = xSql & " INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票MF.企業CD"
    xSql = xSql & "  AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
    xSql = xSql & "  AND S_入出荷予定伝票MF.企業食材CD   = 理論在庫確認ワーク.食材CD "
    xSql = xSql & "  LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
    xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票ｻﾌﾞHF.企業CD"
    xSql = xSql & "  AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号"
    xSql = xSql & " WHERE S_入出荷予定伝票HF.検品ﾌﾗｸﾞ = 0 "
    xSql = xSql & "   AND S_入出荷予定伝票HF.精算仕入日 >= ? "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , S_入出荷予定伝票HF.精算仕入日"
    xSql = xSql & "  , S_入出荷予定伝票HF.検品ﾌﾗｸﾞ "
    xSql = xSql & "  , S_入出荷予定伝票MF.企業食材CD"
    '--------------
    '--検品済み分--
    '--------------
    xSql = xSql & " UNION ALL "
    xSql = xSql & " SELECT "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , S_仕入伝票HF.精算仕入日"
    xSql = xSql & "  , 1 AS 検品ﾌﾗｸﾞ "
    xSql = xSql & "  , S_仕入伝票MF.企業食材CD"
    xSql = xSql & "  , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * S_仕入伝票MF.仕入数量) AS 仕入数量 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT DISTINCT "
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "    , [AspitID]"
    xSql = xSql & "    , [企業CD]"
    xSql = xSql & "    , [店舗CD]"
    xSql = xSql & "    , [部門CD]"
    xSql = xSql & "    , [仕入先CD]"
    xSql = xSql & "    , [食材CD]"
    xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND AspitID  = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)    
    xSql = xSql & " ) 理論在庫確認ワーク "
    xSql = xSql & " INNER JOIN S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & "   ON S_仕入伝票HF.企業CD   = 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  AND S_仕入伝票HF.店舗CD   = 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  AND S_仕入伝票HF.部門CD   = 理論在庫確認ワーク.部門CD "
    xSql = xSql & "  AND S_仕入伝票HF.仕入先CD = 理論在庫確認ワーク.仕入先CD"
    xSql = xSql & " INNER JOIN S_仕入伝票MF WITH(NOLOCK) "
    xSql = xSql & "   ON S_仕入伝票HF.企業CD       = S_仕入伝票MF.企業CD"
    xSql = xSql & "  AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
    xSql = xSql & "  AND S_仕入伝票MF.企業食材CD   = 理論在庫確認ワーク.食材CD "
    xSql = xSql & " WHERE S_仕入伝票HF.精算仕入日 >= ? "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)              '基準日, varchar(10)
    xSql = xSql & "  GROUP BY "
    xSql = xSql & "    理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , S_仕入伝票HF.精算仕入日"
    xSql = xSql & "  , S_仕入伝票MF.企業食材CD"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_NyuukaData(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    afDeleteInsertWGRironZaikoKakunin_NyuukaData = True

    Set xParameterList = Nothing

End Function    
%>

<%
'************************************************************************
'*  関数名　　: afDeleteInsertWGRironZaikoKakunin_ShukkaData() 
'*  機能概要　: 一時ワークテーブル「WG_理論在庫確認_出荷データ」の削除・登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Function afDeleteInsertWGRironZaikoKakunin_ShukkaData()
    Dim xDBResult
    Dim xParameterList

    afDeleteInsertWGRironZaikoKakunin_ShukkaData = False
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "DELETE FROM WG_理論在庫確認_出荷データ "
    xSql = xSql & "WHERE 作成日時 = ?"
    xSql = xSql & "  AND  AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_ShukkaData(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    xParameterList.Clear()

    xSql = ""
    xSql = xSql & "INSERT INTO WG_理論在庫確認_出荷データ("
    xSql = xSql & "  作成日時"
    xSql = xSql & "  , AspitID"
    xSql = xSql & "  , 中間企業CD"
    xSql = xSql & "  , 中間企業店舗CD"
    xSql = xSql & "  , 中間企業部門CD"
    xSql = xSql & "  , 出荷日"
    xSql = xSql & "  , 中間企業食材CD"
    xSql = xSql & "  , 出荷数量"
    xSql = xSql & ")"
    xSql = xSql & " SELECT "
    xSql = xSql & "  理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , CASE WHEN ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') = ''"
    xSql = xSql & "         THEN ISNULL(S_入出荷予定伝票HF.精算仕入日, '')"
    xSql = xSql & "         ELSE S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 END AS 出荷日 "
    xSql = xSql & "  , S_入出荷予定伝票MF.業者食材CD"
    xSql = xSql & "  , SUM( CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN - 1 ELSE 1 END * S_入出荷予定伝票MF.出荷数量) AS 出荷数量"
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT DISTINCT "
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "    , [AspitID]"
    xSql = xSql & "    , [企業CD]"
    xSql = xSql & "    , [店舗CD]"
    xSql = xSql & "    , [部門CD]"
    xSql = xSql & "    , [食材CD]"
    xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 作成日時 = ? "
    xSql = xSql & "    AND AspitID = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)    
    xSql = xSql & " ) 理論在庫確認ワーク "
    xSql = xSql & "  INNER JOIN M_中間企業管理 WITH (NOLOCK)"
    xSql = xSql & "     ON 理論在庫確認ワーク.企業CD = M_中間企業管理.中間企業CD"
    xSql = xSql & "    AND 理論在庫確認ワーク.店舗CD = M_中間企業管理.中間企業店舗CD"
    xSql = xSql & "  INNER JOIN S_入出荷予定伝票HF WITH (NOLOCK)"
    xSql = xSql & "     ON M_中間企業管理.仕入先CD = S_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & "    AND M_中間企業管理.仕入先営業所CD = S_入出荷予定伝票HF.仕入先営業所CD"
    xSql = xSql & "  INNER JOIN S_入出荷予定伝票MF WITH (NOLOCK)"
    xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
    xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
    xSql = xSql & "    AND S_入出荷予定伝票MF.業者食材CD = 理論在庫確認ワーク.食材CD"
    xSql = xSql & "  INNER JOIN S_入出荷予定伝票ｻﾌﾞHF WITH (NOLOCK)"
    xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD"
    xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
    xSql = xSql & "  WHERE CASE WHEN ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') = ''"
    xSql = xSql & "             THEN ISNULL(S_入出荷予定伝票HF.精算仕入日, '')"
    xSql = xSql & "             ELSE S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 END = ? "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)              '基準日, varchar(10)
    xSql = xSql & "GROUP BY"
    xSql = xSql & "  理論在庫確認ワーク.作成日時"
    xSql = xSql & "  , 理論在庫確認ワーク.AspitID"
    xSql = xSql & "  , 理論在庫確認ワーク.企業CD"
    xSql = xSql & "  , 理論在庫確認ワーク.店舗CD"
    xSql = xSql & "  , 理論在庫確認ワーク.部門CD"
    xSql = xSql & "  , CASE WHEN ISNULL(S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') = ''"
    xSql = xSql & "         THEN ISNULL(S_入出荷予定伝票HF.精算仕入日, '')"
    xSql = xSql & "         ELSE S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 END "
    xSql = xSql & "  , S_入出荷予定伝票MF.業者食材CD "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteInsertWGRironZaikoKakunin_ShukkaData(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    afDeleteInsertWGRironZaikoKakunin_ShukkaData = True

    Set xParameterList = Nothing

End Function    
%>

<%
Function afUpdateKigyo()
'*******************************************************************************************************************
'*  関数名　　: afUpdateKigyo()
'*  機能概要　: 企業情報の更新
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'*******************************************************************************************************************
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    afUpdateKigyo = false
    objconn.BeginTrans
    Set xParameterList = New ParameterList
    
	xSql = ""	
	xSql = xSql & " UPDATE SVG_理論在庫確認 SET "
	xSql = xSql & "     企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "    ,企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & " FROM SVG_理論在庫確認 " & xstrJoinSql
	xSql = xSql & " WHERE SVG_理論在庫確認.作成日時 = ?"
	xSql = xSql & "   AND SVG_理論在庫確認.AspitID  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateKigyo(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        objConn.RollbackTrans    
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    objConn.CommitTrans
	afUpdateKigyo = true
End Function
%>

<%
Function afUpdateZaikoInfo()
'*******************************************************************************************************************
'*  関数名　　: afUpdateZaikoInfo()
'*  機能概要　: 在庫情報の更新
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'*******************************************************************************************************************
    Dim xDBResult
    Dim xSql
    Dim xParameterList

    afUpdateZaikoInfo = false

    Set xParameterList = New ParameterList

	xSql = ""	
	xSql = xSql & " UPDATE SVG_理論在庫確認 SET "
	xSql = xSql & "     当日理論在庫数     = SVG更新ワーク.前日在庫数 - SVG更新ワーク.当日出荷予定 + SVG更新ワーク.当日入荷予定  "
	xSql = xSql & "    ,当日出荷予定       = SVG更新ワーク.当日出荷予定 "
	xSql = xSql & "    ,当日入荷予定       = SVG更新ワーク.当日入荷予定 "
	xSql = xSql & "    ,翌日以降入荷予定   = SVG更新ワーク.翌日以降入荷予定 "
	xSql = xSql & "    ,前日在庫数         = SVG更新ワーク.前日在庫数 "
	xSql = xSql & "    ,現在庫数           = SVG更新ワーク.現在庫数 "
	xSql = xSql & "    ,当日以降出荷数     = SVG更新ワーク.当日以降出荷数 "
	xSql = xSql & "    ,当日以降入荷数     = SVG更新ワーク.当日以降入荷数 "
	xSql = xSql & " FROM (  " 
	xSql = xSql & "   SELECT " 
	xSql = xSql & "     SVG_理論在庫確認.作成日時 "
	xSql = xSql & "    ,SVG_理論在庫確認.AspitID "
	xSql = xSql & "    ,SVG_理論在庫確認.企業CD "
	xSql = xSql & "    ,SVG_理論在庫確認.店舗CD "
	xSql = xSql & "    ,SVG_理論在庫確認.部門CD "
	xSql = xSql & "    ,SVG_理論在庫確認.仕入先CD  "
	xSql = xSql & "    ,SVG_理論在庫確認.食材CD  "
	xSql = xSql & "    ,ISNULL(出荷データ.当日出荷予定数,0)     AS 当日出荷予定 "
	xSql = xSql & "    ,ISNULL(入荷データ.当日入荷予定数,0)     AS 当日入荷予定 "
	xSql = xSql & "    ,ISNULL(入荷データ.翌日以降入荷予定数,0) AS 翌日以降入荷予定 "
	xSql = xSql & "    ,ISNULL(在庫F.現在庫数,0) + ISNULL(出庫F.当日以降出荷数,0) - ISNULL(入荷データ.当日以降入荷予定数,0) AS 前日在庫数 "
	xSql = xSql & "    ,ISNULL(在庫F.現在庫数,0) AS 現在庫数 "
	xSql = xSql & "    ,ISNULL(出庫F.当日以降出荷数,0) AS 当日以降出荷数 "
	xSql = xSql & "    ,ISNULL(入荷データ.当日以降入荷予定数,0) AS 当日以降入荷数 "
	xSql = xSql & "   FROM SVG_理論在庫確認 WITH(NOLOCK) " 
    
    xSql = xSql & "   CROSS JOIN (SELECT ? AS 基準日) パラメータ "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
    xSql = xSql & "   LEFT JOIN WG_理論在庫確認_在庫F 在庫F WITH(NOLOCK) "
    xSql = xSql & "    ON 在庫F.作成日時   = SVG_理論在庫確認.作成日時"
    xSql = xSql & "   AND 在庫F.AspitID    = SVG_理論在庫確認.AspitID"
    xSql = xSql & "   AND 在庫F.企業CD     = SVG_理論在庫確認.企業CD"
    xSql = xSql & "   AND 在庫F.店舗CD     = SVG_理論在庫確認.店舗CD"
    xSql = xSql & "   AND 在庫F.部門CD     = SVG_理論在庫確認.部門CD"
    xSql = xSql & "   AND 在庫F.企業食材CD = SVG_理論在庫確認.食材CD"

    xSql = xSql & "  LEFT JOIN ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 企業CD"
    xSql = xSql & "      , 店舗CD"
    xSql = xSql & "      , 部門CD"
    xSql = xSql & "      , 企業食材CD"
    xSql = xSql & "      , SUM(CASE WHEN 出庫日 >= パラメータ.基準日 THEN 出庫数量 ELSE 0 END) AS 当日以降出荷数 "
    xSql = xSql & "    FROM WG_理論在庫確認_出庫F WITH(NOLOCK) "
    xSql = xSql & "    CROSS JOIN (SELECT ? AS 基準日) パラメータ "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
	xSql = xSql & "   WHERE 作成日時 = ?"
	xSql = xSql & "     AND AspitID  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 企業CD"
    xSql = xSql & "      , 店舗CD"
    xSql = xSql & "      , 部門CD"
    xSql = xSql & "      , 企業食材CD"
    xSql = xSql & "  ) 出庫F"
    xSql = xSql & "    ON 出庫F.作成日時   = SVG_理論在庫確認.作成日時"
    xSql = xSql & "   AND 出庫F.AspitID    = SVG_理論在庫確認.AspitID"
    xSql = xSql & "   AND 出庫F.企業CD     = SVG_理論在庫確認.企業CD"
    xSql = xSql & "   AND 出庫F.店舗CD     = SVG_理論在庫確認.店舗CD"
    xSql = xSql & "   AND 出庫F.部門CD     = SVG_理論在庫確認.部門CD"
    xSql = xSql & "   AND 出庫F.企業食材CD = SVG_理論在庫確認.食材CD"

    xSql = xSql & "  LEFT JOIN ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 企業CD"
    xSql = xSql & "      , 店舗CD"
    xSql = xSql & "      , 部門CD"
    xSql = xSql & "      , 企業食材CD"
    xSql = xSql & "      , SUM(CASE WHEN 入荷日  = パラメータ.基準日 THEN 仕入数量 ELSE 0 END) AS 当日入荷予定数 "
    xSql = xSql & "      , SUM(CASE WHEN 入荷日 >= パラメータ.基準日 "
    xSql = xSql & "                 THEN( CASE WHEN WG_理論在庫確認_入荷データ.検品フラグ = 1 THEN 仕入数量 ELSE 0 END) ELSE 0 "
    xSql = xSql & "            END ) AS 当日以降入荷予定数 "
    xSql = xSql & "      , SUM(CASE WHEN 入荷日 >  パラメータ.基準日 THEN 仕入数量 ELSE 0 END) AS 翌日以降入荷予定数 "
    xSql = xSql & "    FROM WG_理論在庫確認_入荷データ WITH(NOLOCK) "
    xSql = xSql & "    CROSS JOIN (SELECT ? AS 基準日) パラメータ "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
	xSql = xSql & "   WHERE 作成日時 = ?"
	xSql = xSql & "     AND AspitID  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 企業CD"
    xSql = xSql & "      , 店舗CD"
    xSql = xSql & "      , 部門CD"
    xSql = xSql & "      , 企業食材CD"
    xSql = xSql & "  ) 入荷データ"
    xSql = xSql & "    ON 入荷データ.作成日時   = SVG_理論在庫確認.作成日時"
    xSql = xSql & "   AND 入荷データ.AspitID    = SVG_理論在庫確認.AspitID"
    xSql = xSql & "   AND 入荷データ.企業CD     = SVG_理論在庫確認.企業CD"
    xSql = xSql & "   AND 入荷データ.店舗CD     = SVG_理論在庫確認.店舗CD"
    xSql = xSql & "   AND 入荷データ.部門CD     = SVG_理論在庫確認.部門CD"
    xSql = xSql & "   AND 入荷データ.企業食材CD = SVG_理論在庫確認.食材CD"

    xSql = xSql & "  LEFT JOIN ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 中間企業CD"
    xSql = xSql & "      , 中間企業店舗CD"
    xSql = xSql & "      , 中間企業部門CD"
    xSql = xSql & "      , 中間企業食材CD"
    xSql = xSql & "      , SUM(CASE WHEN 出荷日  = パラメータ.基準日 THEN 出荷数量 ELSE 0 END) AS 当日出荷予定数 "
    xSql = xSql & "    FROM WG_理論在庫確認_出荷データ WITH(NOLOCK) "
    xSql = xSql & "    CROSS JOIN (SELECT ? AS 基準日) パラメータ "
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
	xSql = xSql & "   WHERE 作成日時 = ?"
	xSql = xSql & "     AND AspitID  = ?"
	xSql = xSql & "     AND 出荷日   = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
    Call xParameterList.AddVarchar(apstrKizyunDay, 10)   '基準日, varchar(10)
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      作成日時"
    xSql = xSql & "      , AspitID"
    xSql = xSql & "      , 中間企業CD"
    xSql = xSql & "      , 中間企業店舗CD"
    xSql = xSql & "      , 中間企業部門CD"
    xSql = xSql & "      , 中間企業食材CD"
    xSql = xSql & "  ) 出荷データ"
    xSql = xSql & "    ON 出荷データ.作成日時       = SVG_理論在庫確認.作成日時"
    xSql = xSql & "   AND 出荷データ.AspitID        = SVG_理論在庫確認.AspitID"
    xSql = xSql & "   AND 出荷データ.中間企業CD     = SVG_理論在庫確認.企業CD"
    xSql = xSql & "   AND 出荷データ.中間企業店舗CD = SVG_理論在庫確認.店舗CD"
    xSql = xSql & "   AND 出荷データ.中間企業部門CD = SVG_理論在庫確認.部門CD"
    xSql = xSql & "   AND 出荷データ.中間企業食材CD = SVG_理論在庫確認.食材CD"

	xSql = xSql & "   WHERE SVG_理論在庫確認.作成日時 = ?"
	xSql = xSql & "     AND SVG_理論在庫確認.AspitID  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)   'AspitID, varchar(60)
	xSql = xSql & " ) SVG更新ワーク " 

	xSql = xSql & " WHERE SVG更新ワーク.作成日時   = SVG_理論在庫確認.作成日時 "
	xSql = xSql & "   AND SVG更新ワーク.AspitID    = SVG_理論在庫確認.AspitID "
	xSql = xSql & "   AND SVG更新ワーク.企業CD     = SVG_理論在庫確認.企業CD "
	xSql = xSql & "   AND SVG更新ワーク.店舗CD     = SVG_理論在庫確認.店舗CD "
	xSql = xSql & "   AND SVG更新ワーク.部門CD     = SVG_理論在庫確認.部門CD "
	xSql = xSql & "   AND SVG更新ワーク.仕入先CD   = SVG_理論在庫確認.仕入先CD  "
	xSql = xSql & "   AND SVG更新ワーク.食材CD     = SVG_理論在庫確認.食材CD  "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateZaikoInfo(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG 
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    Set xParameterList = Nothing
	afUpdateZaikoInfo = true
End Function
%>

<%
Function afCreateSql()
'************************************************************************
'*  関数名　　: afCreateSql
'*  機能概要　: ワークデータ取得SQLの作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
Dim vSql
Dim xDBResult

    afCreateSql = ""

    vSql = " SELECT SVG_理論在庫確認.*"
	vSql = vSql & " FROM SVG_理論在庫確認 WITH(NOLOCK)" 

    '----------------発注分類の使用開始日,終了日取得用-------------------
	vSql = vSql & " LEFT JOIN M_発注分類 AS 発注分類 WITH(NOLOCK) "
	vSql = vSql & "      ON 発注分類.企業CD = SVG_理論在庫確認.企業CD"
	vSql = vSql & "     AND 発注分類.発注分類CD = SVG_理論在庫確認.発注分類CD"
	vSql = vSql & "     AND 発注分類.店舗CD = SVG_理論在庫確認.店舗CD"
    vSql = vSql & " WHERE SVG_理論在庫確認.作成日時 = '" & apstrWorkCreateDate & "'"
    vSql = vSql & "   AND SVG_理論在庫確認.AspitID = '" & apstrAspitID & "'"

    If apstrKeppinOrFriwake = "true" Then
        vSql = vSql & "   AND SVG_理論在庫確認.当日理論在庫数 < 0 "
    End If
    
	vSql = vSql & " ORDER BY "
	vSql = vSql & "      改ページCD "
	vSql = vSql & "    , 第一優先順位 "
	If apintPreviewMode = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY then
		vSql = vSql & ", 仕入先CD "
	End If
	vSql = vSql & "    , 第二優先順位 "
	If apintPreviewMode = P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY then
	    vSql = vSql & ", 大分類CD "
	    vSql = vSql & ", 中分類CD "
	End If
	vSql = vSql & "    , 食材CD "

    '■SQL実行           
    Set xDBResult = cfIsExistData(vSql, Nothing, "afCreateSql(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCreateSql = vSql
    Case SQL_DATA_NONE
        aplngResultCode = P_CON_MEISAI_KENSAKU_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
    On Error Resume Next

	afOpenReportHTML = False

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'----------------------------------
	' SVFレイアウトファイル名の設定
	'----------------------------------	
    If apstrPhase = "" Then
        xobjSvf.pLayoutFileName = "tgr520.xml"
    Else
        xobjSvf.pLayoutFileName = "tgr520.xml"
    End If
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

    xobjSvf.AddItemAssign "出力順" , apintPreviewMode 
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing			
	    
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
		    var jOption
		    jOption = ''
		    jOption = jOption + 'width = 900'
		    jOption = jOption + ',height = 600'
		    jOption = jOption + ',left = 50'
		    jOption = jOption + ',top = 50'
		    jOption = jOption + ',menubar = no'
		    jOption = jOption + ',toolbar = no'
		    jOption = jOption + ',location = no'
		    jOption = jOption + ',status = no'
		    jOption = jOption + ',resizable = yes'
		    jOption = jOption + ',scrollbars = no'
		    SubPdfWin = window.open('../tgr520/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
		//-->
		</script>
<%		
        afOpenReportHTML = True
	End If	
End Function
%>