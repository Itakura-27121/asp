<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
Response.Buffer = TRUE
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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thr240/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'*              : Rev 23.3.28 V2A9-534 ピッキングリスト　検索実行時エラー対応(help-9176) by 末永
'************************************************************************
	'■変数宣言
	Dim xstrSystemdate              'システム日付
	Dim xstrSessionID               'セッションID
	
	Dim xstrKitenDay                '基点日
	Dim xintOutputPattern           '出力ﾊﾟﾀｰﾝ
	Dim xintTanni                   '単位
	Dim xintDay                     '日付指定
	Dim xstrShiteibi                '指定日
	Dim xstrKoushinbi               '更新日
	Dim xintHaisoubumonIdx          '配送部門インデックス
	Dim xintHaisoubumonCD           '配送部門CD
	Dim xintKamoku                  '科目CD
	Dim xstrChikuCD					'地区CD受渡し用
	Dim xintChiku                   '地区CD
	Dim xintTenpoIdx				'店舗インデックス
	Dim xintTenpoCD()               '店舗CD
	Dim xintHaisouPattern           '配送ﾊﾟﾀｰﾝCD 
	Dim xlngKanri                   '管理番号
	Dim xintHaisouSyuuyaku          '配送ﾊﾟﾀｰﾝでの集約区分(0:集約なし 1:集約あり)
	Dim xintSort                    '表示順
	Dim xlngKaiPage                 '改頁区分
	
	Dim xintKensaku				'検索処理結果
	'Dim objBASP
	
	'帳票用変数
	Dim rptServer
	Dim fName
    Dim bRunSuccess
    Dim iWhichRpt
    Dim bHeaderAdded
	
	
	'セッションIDの取得
	xstrSessionID = Session.SessionID
	
	'システム日付の取得
	xstrSystemdate = cfSetDatetime()
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	'Set objBASP = Server.CreateObject("BASP21")
	apstrLogName        = cfRequestToCStr("strLogName")
	xstrKitenDay        = cfRequestToCStr("strKitenDay")
	xintOutputPattern   = cfRequestToCInt("intOutputPattern", 0)
	xintTanni           = cfRequestToCInt("intTanni", 0)
	xintDay             = cfRequestToCInt("intDay", 0)
	xstrShiteibi        = cfRequestToCStr("strShiteibi")
	xstrKoushinbi       = cfRequestToCStr("strKoushinbi")
	xintHaisoubumonIdx  = cfRequestToCInt("intHaisoubumon", 0)
	xintKamoku          = cfRequestToCInt("intKamoku", 0)
	xstrChikuCD         = cfRequestToCStr("strChiku")
	xintTenpoIdx        = cfRequestToCStr("strTenpo")
	xintHaisouPattern   = cfRequestToCLng("intHaisouPattern", P_CON_NO_SELECT)
	xintSort            = cfRequestToCInt("intSort", 0)
	xlngKanri           = cfRequestToCLng("lngKanri","")
	xintHaisouSyuuyaku  = cfRequestToCInt("chkHaisouSyuuyaku", 0)
	xlngKaiPage         = cfRequestToCLng("lngKaiPage",0)
	
	'Set objBASP = Nothing
On Error GoTo 0
	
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
	' 操作監視履歴（検索開始）
	'--------------------------------------------------
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,xstrSystemdate)
	end if
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' 操作監視履歴（検索終了）
	'--------------------------------------------------
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,xstrSystemdate)
	end if
	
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
		Response.Write("")
	End Select
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************

    
    '地区CDを配列にセット
    If xstrChikuCD <> 0 then
    	xintChiku = Split(xstrChikuCD,",")
    End If
    
    'トランザクションの開始
    objConn.begintrans
    
    'ワークの作成
    If Not afInsertWorkData Then
        objConn.rollbacktrans	'ロールバック
        Exit Sub
    End If

    '帳票表示設定の取得
    If Not afGetRptDispConfKigyo(aplngLogonKigyoCd,apintLogonTenpoCd,apstrWkComType) then
        objConn.rollbacktrans	'ロールバック
        Exit Sub
    End If 
    
    'コミット
	objConn.committrans

    'レポートの表示
	call asOpenRpt

	xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	
	
End Sub

Function afInsertWorkData()
'************************************************************************
'*	関数名		: afInsertWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ作成処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'*              : Rev 23.3.28 V2A9-534 ピッキングリスト　検索実行時エラー対応(help-9176) by 末永
'************************************************************************
    Dim xObjSelectItem
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    Dim xintCnt

	afInsertWorkData = False
	
	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True
	xObjSelectItem.Select_ShiiresakiItem = True
	
		
	Set xParameterList = New ParameterList
	
	xSql = "INSERT INTO SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ ( "
	xSql = xSql & "SESSIONID,作成日時, "
	xSql = xSql & "企業CD, "
	xSql = xSql & "配送部門CD,配送部門名称, "
	xSql = xSql & "地区CD,地区名称, "
	xSql = xSql & "店舗CD,店舗名称, "
	xSql = xSql & "部門CD,部門名称, "
	xSql = xSql & "科目CD,科目名称, "
	xSql = xSql & "納品日,管理番号, "
	xSql = xSql & "棚番CD,棚番名称, "
	xSql = xSql & "食材CD,食材名称, "
	xSql = xSql & "規格,入数,数量, "
	xSql = xSql & "単位CD,単位名称, "
	xSql = xSql & "ﾋﾟｯｷﾝｸﾞ日, "
	xSql = xSql & "配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称)"		
	
	xSql = xSql & "SELECT ?,"
	     Call xParameterList.AddVarchar(xstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql = xSql & "?,"
	    Call xParameterList.AddVarchar(xstrSystemdate,19)	'システム日付…Varchar(19)
	xSql = xSql & "G_振替F.企業CD, "
	xSql = xSql & "G_振替F.振替元店舗CD,M_店舗_配送.店舗名称 振替元店舗名称, "
	xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
	xSql = xSql & "G_振替F.振替先店舗CD,M_店舗.店舗名称 振替先店舗名称, "
	xSql = xSql & "G_振替F.振替先部門CD,M_部門.部門名称 振替先部門名称, "
	xSql = xSql & "G_振替F.科目CD,M_科目.科目名称, "
	xSql = xSql & "G_振替F.振替日 納品日, "
	If xintOutputPattern = P_CON_OUTPUT_TENPO Then  '出力ﾊﾟﾀｰﾝが店舗別の場合
	    xSql = xSql & "G_振替F.管理番号, "
	Else                                            '出力ﾊﾟﾀｰﾝが食材別の場合
	    xSql = xSql & "0 AS 管理番号,"
	End If
	xSql = xSql & "F_企業店舗食材.棚番CD,M_棚番.棚番名称, "

	xSql = xSql & "F_企業店舗食材.企業食材CD,F_企業店舗食材.企業食材名称, "
	
	xSql = xSql & "F_企業店舗食材.規格, "
	xSql = xSql & "F_企業店舗食材.本部入数,SUM(G_振替F.振替数量) 数量, "
	If xintTanni = P_CON_TANNI_TANKA Then           '出力単位が"単価単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部在庫単位, "
	Else                                            '出力単位が"発注単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部発注単位, "
	End If
	xSql = xSql & "M_単位.単位名称,IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) AS ﾋﾟｯｷﾝｸﾞ日, "
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合
	    xSql = xSql & "IsNull(G_振替F.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD , "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN IsNull(G_振替F.配送ﾊﾟﾀｰﾝCD, 0) = 0 "
	    xSql = xSql & " THEN "
	    xSql = xSql & " '基本配送' "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	    xSql = xSql & " END AS 配送ﾊﾟﾀｰﾝ名称 "
	Else                                            '配送ﾊﾟﾀｰﾝで集約する場合
	    xSql = xSql & "0 AS 配送ﾊﾟﾀｰﾝCD, "
	    xSql = xSql & "NULL AS 配送ﾊﾟﾀｰﾝ名称 "   
	End If
	
	
	xSql = xSql & "FROM G_振替F "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & " ON G_振替F.企業CD = M_店舗.企業CD AND G_振替F.振替先店舗CD = M_店舗.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 9, xstrKitenDay, 0, xintTenpoIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_地区 "
	xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
	xSql = xSql & "INNER JOIN ( "
	xSql = xSql & "  SELECT * FROM M_店舗 "
	xSql = xSql & "  WHERE 企業CD = ? "
	     Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND 店舗区分 = 2 "
	xSql = xSql & ") M_店舗_配送 "
	xSql = xSql & " ON G_振替F.企業CD = M_店舗_配送.企業CD AND G_振替F.振替元店舗CD = M_店舗_配送.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 4, xstrKitenDay, 0, xintHaisoubumonIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗_配送 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗_配送.企業CD = WK_選択店舗_配送.企業CD AND M_店舗_配送.店舗CD = WK_選択店舗_配送.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
	xSql = xSql & ") AS F_企業店舗食材 "
	xSql = xSql & " ON G_振替F.企業CD = F_企業店舗食材.企業CD AND G_振替F.振替先店舗CD = F_企業店舗食材.店舗CD "
	xSql = xSql & " AND G_振替F.企業食材CD = F_企業店舗食材.企業食材CD "
	
	xSql = xSql & " AND "
	xSql = xSql & " (CASE WHEN IsNull(G_振替F.納品日,'') = ''  "
	xSql = xSql & " THEN G_振替F.振替日 "
	xSql = xSql & " ELSE G_振替F.納品日 "
	xSql = xSql & " END ) >= F_企業店舗食材.開始日 "
	xSql = xSql & " AND "
	xSql = xSql & " (CASE WHEN IsNull(G_振替F.納品日,'') = ''  "
	xSql = xSql & " THEN G_振替F.振替日 "
	xSql = xSql & " ELSE G_振替F.納品日 "
	xSql = xSql & " END ) < F_企業店舗食材.終了日 "
	
	xSql = xSql & "LEFT JOIN M_棚番 "
	xSql = xSql & " ON F_企業店舗食材.企業CD = M_棚番.企業CD AND F_企業店舗食材.棚番CD = M_棚番.棚番CD "
	xSql = xSql & "INNER JOIN M_単位 "
	If xintTanni = P_CON_TANNI_TANKA Then        '出力単位が"単価単位"の場合
	    xSql = xSql & " ON F_企業店舗食材.本部在庫単位 = M_単位.単位CD "
	Else                                         '出力単位が"発注単位"の場合
	    xSql = xSql & " ON F_企業店舗食材.本部発注単位 = M_単位.単位CD "
	End If 
	xSql = xSql & "LEFT JOIN M_部門 "
	xSql = xSql & " ON G_振替F.企業CD = M_部門.企業CD AND G_振替F.振替先店舗CD = M_部門.店舗CD "
	xSql = xSql & " AND G_振替F.振替先部門CD = M_部門.部門CD "
	xSql = xSql & "LEFT JOIN M_科目 "
	xSql = xSql & " ON G_振替F.企業CD = M_科目.企業CD AND G_振替F.科目CD = M_科目.科目CD "
	xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " ON G_振替F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD AND G_振替F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	
	xSql = xSql & "WHERE G_振替F.企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	
	If apstrWkComType <> CON_HONBU then      '配送部門ログイン時                           
	    xSql = xSql & "AND G_振替F.振替元店舗CD= ? "
	           Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'配送部門CD…Numeric(4, 0)
	End If
	If xstrChikuCD <> 0 Then                  '地区CDが選択されている場合
	    xSql = xSql & "AND M_地区.地区CD IN ("
	        For xIdx = 0 To Ubound(xintChiku)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xintChiku(xIdx))
	            xSql = xSql & "?,"
	            Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0)
	        Next
	    xVal = CInt(xintChiku(xIdx))
	    xSql = xSql & "?) "
	        Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0) 
	End If

	If xintKamoku <> 0 Then                 '科目CDが選択されている場合
	    xSql = xSql & "AND M_科目.科目CD = ? "
	        Call xParameterList.AddNumeric(xintKamoku,4,0)	'科目CD…Numeric(4,0)
	Else                                    '科目CDが選択されていない場合：表示業務区分が「全てで使用」のものを選択
	    xSql = xSql & "AND M_科目.表示業務区分 = " & G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU    
	End If
	select case xintDay
	case P_CON_DAY_JUCHU
	    xSql = xSql & " AND G_振替F.発注日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_NOUHIN
	    xSql = xSql & " AND G_振替F.振替日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_PICKING
	    xSql = xSql & " AND IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) = ? "
	    	Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	End select
	If xlngKanri <> "" Then                 '管理番号が入力されている場合
	    xSql = xSql & "AND G_振替F.管理番号 = ? "
	        Call xParameterList.AddNumeric(xlngKanri,10,0)	'管理番号…Numeric(10,0)
	End If
	If left(xstrKoushinbi,4)<>"9999" then
		xSql = xSql & " AND G_振替F.更新日付 >= ? "     '更新日が選択されている場合
		    Call xParameterList.AddVarchar(xstrKoushinbi,19) '更新日…Varchar(19)
	End If
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintHaisouPattern <> P_CON_NO_SELECT Then       '"配送ﾊﾟﾀｰﾝ単位で集約する"がチェックなしかつ配送ﾊﾟﾀｰﾝCDが選択されている場合
	    If xintHaisouPattern <> 0 Then      '「基本配送」以外を選択した場合
	        xSql = xSql & " AND G_振替F.配送ﾊﾟﾀｰﾝCD = ? "
	            Call xParameterList.AddNumeric(xintHaisouPattern,4,0)	'配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
	    Else
	        xSql = xSql & " AND IsNull(G_振替F.配送ﾊﾟﾀｰﾝCD,0) = 0 "
	    End If
	End If
	xSql = xSql & "GROUP BY "
	xSql = xSql & "G_振替F.企業CD, "
	xSql = xSql & "G_振替F.振替元店舗CD,M_店舗_配送.店舗名称, "
	xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
	xSql = xSql & "G_振替F.振替先店舗CD,M_店舗.店舗名称, "
	xSql = xSql & "G_振替F.振替先部門CD,M_部門.部門名称, "
	xSql = xSql & "G_振替F.科目CD,M_科目.科目名称, "
	xSql = xSql & "G_振替F.振替日, "
	If xintOutputPattern = P_CON_OUTPUT_TENPO Then  '出力ﾊﾟﾀｰﾝが店舗別の場合
	    xSql = xSql & "G_振替F.管理番号, "
	End If
	xSql = xSql & "F_企業店舗食材.棚番CD,M_棚番.棚番名称, "
	xSql = xSql & "F_企業店舗食材.企業食材CD,F_企業店舗食材.企業食材名称, "
	xSql = xSql & "F_企業店舗食材.規格, "
	xSql = xSql & "F_企業店舗食材.本部入数, "
	If xintTanni = P_CON_TANNI_TANKA Then                   '出力単位が"単価単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部在庫単位, "
	Else                                                    '出力単位が"発注単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部発注単位, "
	End If
	xSql = xSql & "M_単位.単位名称,IsNull(G_振替F.ﾋﾟｯｷﾝｸﾞ日,G_振替F.振替日) "
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合
	    xSql = xSql & ",G_振替F.配送ﾊﾟﾀｰﾝCD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	End If
	
    xSql = xSql & "UNION "

	xSql = xSql & "SELECT ?, "
	     Call xParameterList.AddVarchar(xstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql = xSql & "?, "
	    Call xParameterList.AddVarchar(xstrSystemdate,19)	'システム日付…Varchar(19)
	xSql = xSql & "G_入荷予定F.企業CD, "
	xSql = xSql & "G_入荷予定F.配送部門CD 振替元店舗CD,M_店舗_配送.店舗名称 振替元店舗名称, "
	xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
	xSql = xSql & "G_入荷予定F.店舗CD 振替先店舗CD,M_店舗.店舗名称 振替先店舗名称, "
	xSql = xSql & "G_入荷予定F.部門CD 振替先部門CD,M_部門.部門名称 振替先部門名称, "
	xSql = xSql & "G_入荷予定F.科目CD,M_科目.科目名称, "
	xSql = xSql & "G_入荷予定F.納品日,0 AS 管理番号, "
	xSql = xSql & "F_企業店舗食材.棚番CD,M_棚番.棚番名称, "

	xSql = xSql & "F_企業店舗食材.企業食材CD,F_企業店舗食材.企業食材名称, "
	xSql = xSql & "F_企業店舗食材.規格, "
	xSql = xSql & "F_企業店舗食材.本部入数,SUM(G_入荷予定F.発注数量) 数量, "
	If xintTanni = P_CON_TANNI_TANKA Then           '出力単位が"単価単位"の場合 
	    xSql = xSql & "F_企業店舗食材.本部在庫単位,"
	Else                                            '出力単位が"発注単位"の場合
	     xSql = xSql & "F_企業店舗食材.本部発注単位, "
	End If
	xSql = xSql & "M_単位.単位名称,IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日) ﾋﾟｯｷﾝｸﾞ日, "
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合
	    xSql = xSql & "IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) AS 配送ﾊﾟﾀｰﾝCD, "
	    xSql = xSql & " CASE "
	    xSql = xSql & " WHEN IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD, 0) = 0 "
	    xSql = xSql & " THEN "
	    xSql = xSql & " '基本配送' "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	    xSql = xSql & " END AS 配送ﾊﾟﾀｰﾝ名称 "
	Else                                            '配送ﾊﾟﾀｰﾝで集約する場合
	    xSql = xSql & "0 AS 配送ﾊﾟﾀｰﾝCD, "   
	    xSql = xSql & "NULL AS 配送ﾊﾟﾀｰﾝ名称 "
	End If
	
	
	xSql = xSql & "FROM G_入荷予定F "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗.企業CD AND G_入荷予定F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 9, xstrKitenDay, 0, xintTenpoIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_地区 "
	xSql = xSql & " ON M_店舗.企業CD = M_地区.企業CD AND M_店舗.地区CD = M_地区.地区CD "
	xSql = xSql & "INNER JOIN ( "
	xSql = xSql & "  SELECT * FROM M_店舗 "
	xSql = xSql & "  WHERE 企業CD = ? "
	     Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND 店舗区分 = 2 "
	xSql = xSql & ") M_店舗_配送 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_店舗_配送.企業CD AND G_入荷予定F.配送部門CD = M_店舗_配送.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(0, aplngLogonKigyoCd, apstrLogonUserId, 4, xstrKitenDay, 0, xintHaisoubumonIdx, xParameterList)
    xSql = xSql & " ) WK_選択店舗_配送 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗_配送.企業CD = WK_選択店舗_配送.企業CD AND M_店舗_配送.店舗CD = WK_選択店舗_配送.店舗CD "
	xSql = xSql & "INNER JOIN("
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
	xSql = xSql & ") AS F_企業店舗食材 "
	xSql = xSql & " ON G_入荷予定F.企業CD = F_企業店舗食材.企業CD AND G_入荷予定F.店舗CD = F_企業店舗食材.店舗CD "
	xSql = xSql & " AND G_入荷予定F.企業食材CD = F_企業店舗食材.企業食材CD "
	xSql = xSql & " AND F_企業店舗食材.開始日 <= G_入荷予定F.納品日 "
	xSql = xSql & " AND F_企業店舗食材.終了日 > G_入荷予定F.納品日 "
	xSql = xSql & "LEFT JOIN M_棚番 "
	xSql = xSql & " ON F_企業店舗食材.企業CD = M_棚番.企業CD AND F_企業店舗食材.棚番CD = M_棚番.棚番CD "
	xSql = xSql & "INNER JOIN M_単位 "
	If xintTanni = P_CON_TANNI_TANKA Then        '出力単位が"単価単位"の場合
	    xSql = xSql & " ON F_企業店舗食材.本部在庫単位 = M_単位.単位CD "
	Else                                         '出力単位が"発注単位"の場合
	    xSql = xSql & " ON F_企業店舗食材.本部発注単位 = M_単位.単位CD "
	End If 
	xSql = xSql & "LEFT JOIN M_部門 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_部門.企業CD AND G_入荷予定F.店舗CD = M_部門.店舗CD "
	xSql = xSql & " AND G_入荷予定F.部門CD = M_部門.部門CD "
	xSql = xSql & "LEFT JOIN M_科目 "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_科目.企業CD AND G_入荷予定F.科目CD = M_科目.科目CD "
	xSql = xSql & "LEFT JOIN M_配送ﾊﾟﾀｰﾝ "
	xSql = xSql & " ON G_入荷予定F.企業CD = M_配送ﾊﾟﾀｰﾝ.企業CD AND G_入荷予定F.配送ﾊﾟﾀｰﾝCD = M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

	xSql = xSql & "WHERE G_入荷予定F.企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "AND G_入荷予定F.振替確定ﾌﾗｸﾞ =0 "
	If apstrWkComType <> CON_HONBU Then      '配送部門ログイン時
	    xSql = xSql & "AND G_入荷予定F.配送部門CD= ? "
	           Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'配送部門CD…Numeric(4, 0)
	End If
	If xstrChikuCD <> 0 Then                  '地区CDが選択されている場合
	    xSql = xSql & "AND M_地区.地区CD IN ("
	    For xIdx = 0 To Ubound(xintChiku)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xintChiku(xIdx))
	            xSql = xSql & "?,"
	            Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0)
	        Next
	    xVal = CInt(xintChiku(xIdx))
	    xSql = xSql & "?) "
	        Call xParameterList.AddNumeric(xVal,4,0)	'地区CD…Numeric(4,0) 
	End If
	If xintKamoku <> 0 Then                 '科目CDが選択されている場合
	    xSql = xSql & "AND M_科目.科目CD = ? "
	        Call xParameterList.AddNumeric(xintKamoku,4,0)	'科目CD…Numeric(4,0)
	Else                                    '科目CDが選択されていない場合：表示業務区分が「全てで使用」のものを選択
	    xSql = xSql & "AND M_科目.表示業務区分 = " & G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU   
	End If
	select case xintDay
	case P_CON_DAY_JUCHU
	    xSql = xSql & " AND G_入荷予定F.受注日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_NOUHIN
	    xSql = xSql & " AND G_入荷予定F.納品日 = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	case P_CON_DAY_PICKING
	    xSql = xSql & " AND IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日) = ? "
	        Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日…Varchar(10)
	End select
	if left(xstrKoushinbi,4)<>"9999" then
		xSql = xSql & " AND G_入荷予定F.更新日付 >= ? "
		    Call xParameterList.AddVarchar(xstrKoushinbi,19) '更新日…Varchar(19)
	end if
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU and xintHaisouPattern <> P_CON_NO_SELECT Then       '"配送ﾊﾟﾀｰﾝ単位で集約する"がチェックなしかつ配送ﾊﾟﾀｰﾝCDが選択されている場合
	    If xintHaisouPattern <> 0 Then  '「基本配送」以外を選択した場合
	        xSql = xSql & " AND G_入荷予定F.配送ﾊﾟﾀｰﾝCD = ? "
	            Call xParameterList.AddNumeric(xintHaisouPattern,4,0)	'配送ﾊﾟﾀｰﾝCD…Numeric(4,0)
	    Else
	        xSql = xSql & " AND IsNull(G_入荷予定F.配送ﾊﾟﾀｰﾝCD,0) = 0 "
	    End If
	End If
	xSql = xSql & "GROUP BY "
	xSql = xSql & "G_入荷予定F.企業CD, "
	xSql = xSql & "G_入荷予定F.配送部門CD,M_店舗_配送.店舗名称, "
	xSql = xSql & "M_地区.地区CD,M_地区.地区名称, "
	xSql = xSql & "G_入荷予定F.店舗CD,M_店舗.店舗名称, "
	xSql = xSql & "G_入荷予定F.部門CD,M_部門.部門名称, "
	xSql = xSql & "G_入荷予定F.科目CD,M_科目.科目名称, "
	xSql = xSql & "G_入荷予定F.納品日, "
	xSql = xSql & "F_企業店舗食材.棚番CD,M_棚番.棚番名称, "
	xSql = xSql & "F_企業店舗食材.企業食材CD,F_企業店舗食材.企業食材名称, "
	xSql = xSql & "F_企業店舗食材.規格, "
	xSql = xSql & "F_企業店舗食材.本部入数, "
	If xintTanni = P_CON_TANNI_TANKA Then           '出力単位が"単価単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部在庫単位, "
	Else                                            '出力単位が"発注単位"の場合
	    xSql = xSql & "F_企業店舗食材.本部発注単位, "
	End IF
	xSql = xSql & "M_単位.単位名称,IsNull(G_入荷予定F.ﾋﾟｯｷﾝｸﾞ日,G_入荷予定F.納品日) "
	If xintHaisouSyuuyaku = P_CON_NOT_SYUYAKU then  '配送ﾊﾟﾀｰﾝで集約しない場合
	    xSql = xSql & ",G_入荷予定F.配送ﾊﾟﾀｰﾝCD,M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
	End If
	
	If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsertWorkData(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Exit Function
	End If
    
    If xintCnt = 0 Then
        Set xParameterList = Nothing
        xintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertWorkData = True

End Function

Function afGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn)
'*******************************************************************************************************************
'*  関数名　　: Sub afGetRptDispConfKigyo()
'*  機能概要　: 帳票表示設定を取得し、企業Lを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴  : Rev 13.8.27 新規作成 by森川
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt                'UPDATE用データ件数
	Dim xDataCnt            'SELECT用データ件数
	Dim xDataTbl()          '検索結果格納用配列
	Dim xNull
	Dim xKigyoL_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	
	Dim xParameterList
	
	afGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"
	
	    
	
	Set xParameterList = New ParameterList
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = ? "
	    	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = ? "
	        Call xParameterList.AddNumeric(vKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = ? "
	        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql,xParameterList, xDataCnt, xDataTbl,"afGetRptDispConfKigyo(meisai_ajax_search.asp)",apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		    Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
	End Select
	
	Set xParameterList = Nothing
	
	'結合SQLの作成
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
	
	xSql = xSql & "   Where " & xTableName1 & ".SESSIONID = ? "
	    Call xParameterList.AddVarchar(xstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql = xSql & "   and " & xTableName1 & ".作成日時  = ? "
	    Call xParameterList.AddVarchar(xstrSystemdate,19)	'システム日付…Varchar(19)
	xSql = xSql & "   group by 	 SESSIONID, 作成日時 "

	xSql2 = ""	
	xSql2 = xSql2 & "UPDATE SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ set "
	xSql2 = xSql2 & " 企業CDL=WK_企業CDL"
	xSql2 = xSql2 & ",企業名称L=WK_企業名称L"
		
	xSql2 = xSql2 & " FROM ("
	xSql2 = xSql2 & " select SESSIONID,作成日時,WK_TBL.企業CD"
	xSql2 = xSql2 & "," & xItemKigyoL_CD & " WK_企業CDL"

	xSql2 = xSql2 & "," & xItemKigyoL_NM & " WK_企業名称L"
	xSql2 = xSql2 & " from SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ " & xTableName1 & " "
	xSql2 = xSql2 & xSql
		
	xSql2 = xSql2 & " 	," & xTableName1 & ".企業CD "
	xSql2 = xSql2 & " 	,WK_企業_L.企業CD " 
	if xItemKigyoL_NM <> xNull then
		xSql2 = xSql2 & " 	," & xKigyoL_NM
	end if
		
	xSql2 = xSql2 & ") " & xTableName2 & " "

	xSql2 = xSql2 & " WHERE " & xTableName2 & ".SESSIONID=SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID"
	xSql2 = xSql2 & "   and " & xTableName2 & ".作成日時= SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時"
	xSql2 = xSql2 & "   and " & xTableName2 & ".企業CD=SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.企業CD"
	xSql2 = xSql2 & "   and SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID = ? "
	    Call xParameterList.AddVarchar(xstrSessionID,20)	'SESSIONID…Varchar(20)
	xSql2 = xSql2 & "   and SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時  = ? "
	    Call xParameterList.AddVarchar(xstrSystemdate,19)	'システム日付…Varchar(19)
		
	If Not cfExecSql_Param(xSql2,xParameterList,xCnt,"afGetRptDispConfKigyo(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Exit Function
	End If
					
	
	Set xParameterList = Nothing
	
	afGetRptDispConfKigyo = True
	
End Function

Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	Dim xSql	    'SQL文
	Dim xSql2       '店舗別表示時並べ替え用SQL
	Dim xSql3       '食材別表示時並べ替え用SQL
	Dim xobjSvf		'帳票エンジン
    
	
	
	xSql = " SELECT *," & xintHaisouSyuuyaku & " AS 集約フラグ "
	xSql = xSql & "," & xintSort & " AS 表示順 "
	select case xlngKaiPage
	case 1		'ピッキング日
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END AS 改ページキー "
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 10     '納品日
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS 改ページキー "
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",納品日,ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 100    '配送ﾊﾟﾀｰﾝ
	    xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",配送ﾊﾟﾀｰﾝCD,ピッキング日,納品日,科目CD,管理番号"
		
		xSql3 = ",配送ﾊﾟﾀｰﾝCD,ピッキング日,納品日,科目CD"
	
	case 1000   '科目
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",科目CD,ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,管理番号"
		
		xSql3 = ",科目CD,ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD"
		
	case 10000  '管理番号
	    xSql = xSql & ",RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",管理番号,ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 11     'ピッキング日＆納品日
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS 改ページキー "
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 101    'ピッキング日＆配送ﾊﾟﾀｰﾝ
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,納品日,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,納品日,科目CD"
	
	case 1001   'ピッキング日＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,科目CD,納品日,配送ﾊﾟﾀｰﾝCD,管理番号"
		
		xSql3 = ",ピッキング日,科目CD,納品日,配送ﾊﾟﾀｰﾝCD"
	
	case 10001  'ピッキング日＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,管理番号,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 110    '納品日＆配送ﾊﾟﾀｰﾝ
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,配送ﾊﾟﾀｰﾝCD,ピッキング日,科目CD,管理番号"
		
		xSql3 = ",納品日,配送ﾊﾟﾀｰﾝCD,ピッキング日,科目CD"
	
	case 1010   '納品日＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,科目CD,ピッキング日,配送ﾊﾟﾀｰﾝCD,管理番号"
		
		xSql3 = ",納品日,科目CD,ピッキング日,配送ﾊﾟﾀｰﾝCD"
	
	case 10010  '納品日＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,管理番号,ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD"
		
		xSql3 = ",納品日,ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD"
	    
	case 1100   '配送ﾊﾟﾀｰﾝ＆科目
	    xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日,納品日,管理番号"
		
		xSql3 = ",配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日,納品日"
	
	case 10100  '配送ﾊﾟﾀｰﾝ＆管理番号
	    xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",配送ﾊﾟﾀｰﾝCD,管理番号,ピッキング日,納品日,科目CD"
		
		xSql3 = ",配送ﾊﾟﾀｰﾝCD,ピッキング日,納品日,科目CD"
	    	
	case 11000  '科目＆管理番号
	    xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ヘッダーキー "
		
		xSql2 = ",科目CD,管理番号,ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD"
		
		xSql3 = ",科目CD,ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD"
	
	case 111    'ピッキング日＆納品日＆配送ﾊﾟﾀｰﾝ
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	    	
	case 1011   'ピッキング日＆納品日＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,科目CD,配送ﾊﾟﾀｰﾝCD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,科目CD,配送ﾊﾟﾀｰﾝCD"
	
	case 10011  'ピッキング日＆納品日＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,管理番号,配送ﾊﾟﾀｰﾝCD,科目CD"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 1101   'ピッキング日＆配送ﾊﾟﾀｰﾝ＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD,納品日,管理番号"
		
		xSql3 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD,納品日"
	
	case 10101  'ピッキング日＆配送ﾊﾟﾀｰﾝ＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,管理番号,納品日,科目CD"
		
		xSql3 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,納品日,科目CD"
	    	
	case 11001  'ピッキング日＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ヘッダーキー "
		
		xSql2 = ",ピッキング日,科目CD,管理番号,納品日,配送ﾊﾟﾀｰﾝCD"
		
		xSql3 = ",ピッキング日,科目CD,納品日,配送ﾊﾟﾀｰﾝCD"
	
	case 1110   '納品日＆配送ﾊﾟﾀｰﾝ＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日,管理番号"
		
		xSql3 = ",納品日,配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日"
	
	case 10110  '納品日＆配送ﾊﾟﾀｰﾝ＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",納品日,配送ﾊﾟﾀｰﾝCD,管理番号,ピッキング日,科目CD"
		
		xSql3 = ",納品日,配送ﾊﾟﾀｰﾝCD,ピッキング日,科目CD"
	
	case 11010  '納品日＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ヘッダーキー "
		
		xSql2 = ",納品日,科目CD,管理番号,ピッキング日,配送ﾊﾟﾀｰﾝCD"
		
		xSql3 = ",納品日,科目CD,ピッキング日,配送ﾊﾟﾀｰﾝCD"
	
	case 11100  '配送ﾊﾟﾀｰﾝ＆科目＆管理番号
	    xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS 改ヘッダーキー "
		
		xSql2 = ",配送ﾊﾟﾀｰﾝCD,科目CD,管理番号,ピッキング日,納品日"
		
		xSql3 = ",配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日,納品日"
	
	case 1111   'ピッキング日＆納品日＆配送ﾊﾟﾀｰﾝ＆科目
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 10111  'ピッキング日＆納品日＆配送ﾊﾟﾀｰﾝ＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,管理番号,科目CD"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 11011  'ピッキング日＆納品日＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) AS 改ヘッダーキー "
		
		xSql2 = ",ピッキング日,納品日,科目CD,管理番号,配送ﾊﾟﾀｰﾝCD"
		
		xSql3 = ",ピッキング日,納品日,科目CD,配送ﾊﾟﾀｰﾝCD"
	
	case 11101  'ピッキング日＆配送ﾊﾟﾀｰﾝ＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END AS 改ヘッダーキー "
		
		xSql2 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号,納品日"
		
		xSql3 = ",ピッキング日,配送ﾊﾟﾀｰﾝCD,科目CD,納品日"
	
	case 11110  '納品日＆配送ﾊﾟﾀｰﾝ＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
	    xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
	    xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END AS 改ヘッダーキー "
		
		xSql2 = ",納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号,ピッキング日"
		
		xSql3 = ",納品日,配送ﾊﾟﾀｰﾝCD,科目CD,ピッキング日"
	
	case 11111  'ピッキング日＆納品日＆配送ﾊﾟﾀｰﾝ＆科目＆管理番号
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ページキー"
		xSql = xSql & ",'0' AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	
	case 0      '指定なし
	    xSql = xSql & ",'0' AS 改ページキー"
	    xSql = xSql & ",CASE WHEN REPLACE(ISNULL(ﾋﾟｯｷﾝｸﾞ日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(ﾋﾟｯｷﾝｸﾞ日,'/','') END + "
		xSql = xSql & " CASE WHEN REPLACE(ISNULL(納品日,''),'/','')='' "
		xSql = xSql & "      THEN '0' ELSE REPLACE(納品日,'/','') END + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,配送ﾊﾟﾀｰﾝCD), 4) + "
		xSql = xSql & " RIGHT('0000' + CONVERT(VARCHAR,科目CD), 4) + "
		xSql = xSql & " RIGHT('0000000000' + CONVERT(VARCHAR,管理番号), 10) AS 改ヘッダーキー"
		
		xSql2 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD,管理番号"
		
		xSql3 = ",ピッキング日,納品日,配送ﾊﾟﾀｰﾝCD,科目CD"
	    
	End Select
	xSql = xSql & " FROM SVH_配送部門用ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	xSql = xSql & " WHERE SESSIONID = '" & xstrSessionID & "' AND"
	xSql = xSql & " 作成日時='" & xstrSystemdate & "'"
	
	If xintOutputPattern = P_CON_OUTPUT_TENPO  Then '出力ﾊﾟﾀｰﾝが"店舗別"の場合
	    xSql = xSql & " ORDER BY 地区CD,配送部門CD,店舗CD,部門CD"
	    xSql = xSql & xSql2
	    Select case xintSort
	    case P_CON_SORT_TANACD      '棚番コード
    	    xSql = xSql & ",棚番CD,食材CD"
	    case P_CON_SORT_TANANM      '棚番名称
    	    xSql = xSql & ",棚番名称,食材CD"
	    case P_CON_SORT_SYOKUZAI    '食材コード
    	    xSql = xSql & ",食材CD,棚番CD"
	    End Select
	
	Else                                            '出力ﾊﾟﾀｰﾝが"食材別"の場合
	    xSql = xSql & " ORDER BY 配送部門CD"
	    xSql = xSql & xSql3
	    Select case xintSort
	    case P_CON_SORT_TANACD      '棚番コード
    	    xSql = xSql & ",棚番CD,食材CD"
	    case P_CON_SORT_TANANM      '棚番名称
    	    xSql = xSql & ",棚番名称,食材CD"
	    case P_CON_SORT_SYOKUZAI    '食材コード
    	    xSql = xSql & ",食材CD"
	    End Select
	    
	    xSql = xSql & ",店舗CD,部門CD"
	End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
	Case SQL_NG
		'SQLエラー
		Call csOutputLogTxt(err.number, "asOpenRpt(meisai_ajax_search.asp)" & err.Description & "【SQL】" & xSql, "Error","thr240")
	    xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		exit sub
	Case SQL_DATA_NONE
		'データ無し
		xintKensaku = P_CON_MEISAI_KENSAKU_NONE
		exit sub
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If xintOutputPattern = P_CON_OUTPUT_TENPO  Then '出力ﾊﾟﾀｰﾝが"店舗別"の場合
	    xobjSvf.pLayoutFileName = "thr240_1.xml"
	Else                                            '出力ﾊﾟﾀｰﾝが"食材別"の場合
	    xobjSvf.pLayoutFileName = "thr240_2.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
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
		    SubPdfWin = window.open('../thr240/pop_pdf.asp?hidPdfName=<%=fName%>&hidTitle=<%=xintOutputPattern%>', '', jOption)
			
		//-->
		</script>
<%	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	
End Sub

%>
