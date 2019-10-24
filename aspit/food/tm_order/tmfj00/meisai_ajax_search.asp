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
<!--#INCLUDE FILE="../tmfj00/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
	'■変数宣言
	
	Dim apstrPGID				'TGR420;通常 TGR421;FCｼﾞｰ TGR422;FCｻﾞｰ TGR423;SVR
	Dim apintResult				'SQLの結果を返す
	Dim apstrSysDate			'ｼｽﾃﾑ日付
	
	Dim apintKamokuSelector 	'選択データ：科目CD
	Dim apstrDaiBunruiSelector	'選択データ：大分類CD
	Dim apstrChuBunruiSelector	'選択データ：中分類CD
	Dim apstrSelDateF			'更新日
	Dim apintSelYearF			'更新日(年)
	Dim apintRdoShokuzai		'企業食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
	Dim apstrShokuzaiCdF		'企業食材コードFROM
	Dim apstrShokuzaiCdT		'企業食材コードTO
	Dim apstrSyokuzaiNm			'企業食材名称
	Dim apintHanseihin			'半製品区分
	Dim apintRosuKanri			'ロス管理
	Dim apstrShiiresaki			'選択データ：仕入先CD

	Dim apListTbl()				'SQL,SELECTの結果が格納される配列
	
	Dim objBASP

	Dim apintPattern_RcdCount	'検索結果全レコード数	
	Dim apintPageHoukou			'初回(=0)、次ページ処理(=1)、前ページ処理(=2)	
	Dim apWkKousin_KigyoCD  	'ワークテーブル更新対象(企業CD)
	Dim apArrWkKousin_Rosu  	'ワークテーブル更新対象(ロス管理)
	Dim apstrWkKousin_Rosu  	'ワークテーブル更新対象(SESSIONID)
	Dim apWkSystemTime			'WK作成日時保持用
	Dim apintHyouziKensu		'表示されていた件数(更新用)
	
	Dim apintModeFlug			'１：検索実行、２：ページ遷移ボタンによる更新、３：更新ボタン
		
	Dim apintPattern_MaxCount	'1ページ最大表示件数
	Dim aplngPattern_RcdNumber	'レコード位置
		
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	
	apstrPGID     			= cfRequestToCStr("hidPGID")      					'SQL実行時に必要？？？
	apstrLogName     		= cfRequestToCStr("strLogName")						'ログ出力用名称
	
	apintKamokuSelector	    = cfRequestToCInt("strKamokuSelector",0)				'科目コード
	apstrDaiBunruiSelector  = cfRequestToCStr("strDaiBunruiSelector")			'大分類(,区切りされているため文字型)
	apstrChuBunruiSelector  = cfRequestToCStr("strChuBunruiSelector")	 		'中分類
	apstrSelDateF 			= cfRequestToCStr("intselYearF") & "/" & cfRequestToCStr("intselMonthF") & "/" & cfRequestToCStr("intselDayF") 	'更新日
	apintSelYearF 			= cfRequestToCInt("intselYearF",0)					'更新日の年のみ
	apintRdoShokuzai     	= cfRequestToCInt("hidrdoShokuzai",0)				'食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
	apstrShokuzaiCdF 		= cfRequestToCStr("hidShokuzaiCdF")					'食材コードFROM
	apstrShokuzaiCdT 		= cfRequestToCStr("hidShokuzaiCdT")					'食材コードTO
	apstrSyokuzaiNm         = cfRequestToCStrWithBASP("strSyokuzaiNm", objBASP) '食材名称
	apintHanseihin	     	= cfRequestToCInt("intHanseihin",2)					'半製品区分(2:全部, 0:食材, 1:半製品)
	apintRosuKanri	     	= cfRequestToCInt("intRosuKanri",3)					'ロス管理対象区分(3:全部, 1:対象(棚ロス・廃棄ロス), 2:対象(廃棄ロスのみ)、3:対象外)
	apstrShiiresaki   		= cfRequestToCStr("strShiiresaki")					'仕入先

	apintModeFlug      		= cfRequestToCInt("ModeFlug", 0) 					'１：検索実行、２：ページ遷移ボタンによる更新、３：更新ボタン
	apWkKousin_KigyoCD 		= cfRequestToCStr("strCheckDataList")				'WK更新対象(企業CD)
    apArrWkKousin_Rosu 		= cfRequestToCStr("strCheckDataList2")				'WK更新対象(ロス管理)
    apstrWkKousin_Rosu 		= cfRequestToCStr("strCheckDataList3")				'WK更新対象(SESSIONID)
    apWkSystemTime			= cfRequestToCStr("strCheckDataList4")				'WK更新対象(作成日時)
 
	apintPageHoukou        	= cfRequestToCInt("intPageHoukou", 0)				'初回(=0)、次ページ処理(=1)、前ページ処理(=2)
	apintHyouziKensu		= cfRequestToCInt("HyouziKensu",0)					'表示されていた件数(更新用)
	apintPattern_MaxCount 	= cfRequestToCInt("OnePageKensu",0)					'1ページ最大表示件数
	aplngPattern_RcdNumber	= cfRequestToCInt("lngRcdNumber", 0)				'レコード位置
	
	Set objBASP = Nothing
On Error GoTo 0

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):セッションチェックエラー", "Error", xstrPGID)	
		Response.End
	End If
		
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):DB接続エラー", "Error", xstrPGID)	
		Response.End
	End If
		
	'----------------------------------------------
	'　ワークテーブル・明細表示
	'----------------------------------------------
	'◆検索ボタン押下				
	If apintModeFlug = 0 Then			        
		If Not(afMakeWk()) Then             'ワークテーブル作成 
			Call asSetErrResult()	
		End If
		
		If Not(afMeisai_Hyouji()) Then      '明細表示データ作成
		    Call asSetErrResult()	
	    End If
	
	'◆更新ボタン押下押下
	ElseIf apintModeFlug = 1 Then
	
		'WK更新対象データを配列に変換		        
	   	apWkKousin_KigyoCD = split(apWkKousin_KigyoCD,",")
	   	apArrWkKousin_Rosu = split(apArrWkKousin_Rosu,",")

	   	
	    If Not(afUpdateWk()) Then    		'ワークテーブル更新
		    Call asSetErrResult()	
	    End If
	    
	    afUpdateTbl_Select()	'ワークテーブルから更新するものをSELECT       
		
		'▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
	    If Not(afUpdateTbl()) Then    		'M_企業食材にUPDATE
	    	'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call asSetErrResult()
	    End If
	    '***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	
	'◆その他WK更新関係ボタン押下
	ElseIf apintModeFlug = 2 Then
	
		'WK更新対象データを配列に変換		        
	    apWkKousin_KigyoCD = split(apWkKousin_KigyoCD,",")
	    apArrWkKousin_Rosu = split(apArrWkKousin_Rosu,",")

	    
		If Not(afUpdateWk()) Then           'ワークテーブル更新
			Call asSetErrResult()	
		End If											 
		

		If Not(afMeisai_Hyouji()) Then      '明細表示データ作成
			Call asSetErrResult()
		End if
	End if
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintModeFlug = 1 Then
		Response.Clear()
		Response.Write("kousin")
		Response.End
	Else
		Response.Clear()
		Call asCreateHtml_Meisai_Search()
	End If
	
%>	
	
<%
Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.8.29 新規作成 by安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub
%>	
	
<%
function afMakeWk()
'************************************************************************
'*  関数名      : function afMakeWk() 
'*  機能概要    : ワークテーブル作成
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	
	
	afMakeWk = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xIdx
	Dim xPara
	Dim xstrArrCd				'大分類・中分類・仕入先の選択されているものを配列として格納する変数

    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = cfSetDatetime()
    apWkSystemTime = apstrSysDate	'WK作成日時を保持

	Set xParameterList = New ParameterList

   'ワークテーブル
    xSql = ""
    xSql = xSql & "insert into WM_ロス管理対象選択("
    xSql = xSql & "				 SESSIONID"
    xSql = xSql & "				,作成日時"
    xSql = xSql & "				,企業CD"
    xSql = xSql & "				,企業食材CD"
    xSql = xSql & "				,企業食材名称"
    xSql = xSql & "				,ロス管理対象区分"
    xSql = xSql & "				,大分類名称"
    xSql = xSql & "				,規格"
    xSql = xSql & "				,仕入先名"
    xSql = xSql & "				,半製品区分) "
    
    xSql = xSql & "select " & Session.sessionid
	xSql = xSql & "     , ? "
	Call xParameterList.AddVarchar(apstrSysDate, 19)
    xSql = xSql & "		  ," & aplngLogonKigyoCd
    xSql = xSql & "		  ,M_企業食材.企業食材CD"
    xSql = xSql & "		  ,M_企業食材.企業食材名称"
    xSql = xSql & "		  ,M_企業食材.ロス管理対象区分"
    xSql = xSql & "		  ,M_大分類.大分類名称"
    xSql = xSql & "		  ,M_業者企業食材.規格"
    xSql = xSql & "		  ,M_企業仕入先.仕入先略称 "
    xSql = xSql & "		  ,M_企業食材.半製品区分 "
    
	xSql = xSql & "	  from M_企業食材 "

	xSql = xSql & "   left join M_業者企業食材 "
	xSql = xSql & "on (case when M_企業食材.新仕入先開始日 <= ? "
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	xSql = xSql & "			then M_企業食材.新食材ID "
	xSql = xSql & "			else M_企業食材.旧食材ID end) = M_業者企業食材.食材ID "

	xSql = xSql & "	  left join M_大分類 on M_企業食材.企業CD = M_大分類.企業CD "
	xSql = xSql & "	   					and M_企業食材.大分類CD = M_大分類.大分類CD "

	xSql = xSql & "	  left join M_企業仕入先 on M_業者企業食材.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "							and M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "

	xSql = xSql & "where M_企業食材.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

		
	'◆大分類選択あり
	xPara = ""
	xstrArrCd = ""
	If Left(apstrDaiBunruiSelector, 1) <> "0" Then
			xstrArrCd = Split(apstrDaiBunruiSelector, ",")

			For xIdx = 0 To UBound(xstrArrCd)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddNumeric(xstrArrCd(xIdx), 4, 0)
			Next

			xSql = xSql & " AND M_企業食材.大分類CD in (" & xPara & ")"		
		End If


	
	'◆中分類選択あり
	xPara = ""
	xstrArrCd = ""
	If Left(apstrChuBunruiSelector, 1) <> "0" Then
			xstrArrCd = Split(apstrChuBunruiSelector, ",")

			For xIdx = 0 To UBound(xstrArrCd)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddNumeric(xstrArrCd(xIdx), 4, 0)
			Next

			xSql = xSql & " AND M_企業食材.中分類CD in (" & xPara & ")"		
		End If		
	
	'◆企業食材CD指定あり
	'食材コード
	Select Case apintRdoShokuzai
	Case 0
		'[値指定]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND M_企業食材.企業食材CD = ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF, 13)
		End If	
		
	Case 1 
		xPara = ""
		xstrArrCd = ""
		'[複数指定]
		IF (apstrShokuzaiCdF <> "") Then
			xstrArrCd = Split(apstrShokuzaiCdF, ",")

			For xIdx = 0 To UBound(xstrArrCd)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddVarchar(xstrArrCd(xIdx), 13)
			Next

			xSql = xSql & " AND M_企業食材.企業食材CD in (" & xPara & ")"		
		End If	
		
		
	Case 2
		'[前方一致]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND M_企業食材.企業食材CD LIKE ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF & "%", 14)
		End If
		
	Case 3
		'[範囲指定]
		IF (apstrShokuzaiCdF <> "") Then
		   xSql = xSql & " AND M_企業食材.企業食材CD >= ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdF, 13)
		End If

		IF (apstrShokuzaiCdT <> "") Then
		   xSql = xSql & " AND M_企業食材.企業食材CD <= ? "
		   Call xParameterList.AddVarchar(apstrShokuzaiCdT, 13)
		End If
	End Select
	
	'◆企業食材名称指定あり
	IF (apstrSyokuzaiNm <> "") Then
		xSql = xSql & " AND M_企業食材.企業食材名称 LIKE ? "
		Call xParameterList.AddVarchar("%" & apstrSyokuzaiNm & "%", 52)
    End If
	'◆半製品区分指定あり
	IF (apintHanseihin <> "2") Then
		   xSql = xSql & " AND M_企業食材.半製品区分 = ? "
		   	Call xParameterList.AddNumeric(apintHanseihin, 1, 0)
	End If
	
	'◆ロス管理対象区分指定あり
	IF (apintRosuKanri <> "3") Then
		   xSql = xSql & " AND M_企業食材.ロス管理対象区分 = ? "
		   	Call xParameterList.AddNumeric(apintRosuKanri, 1, 0)
	End If
	
	'◆仕入先選択あり
	xPara = ""
	xstrArrCd = ""
	If Left(apstrShiiresaki,1) <> "0" Then
			xstrArrCd = Split(apstrShiiresaki, ",")

			For xIdx = 0 To UBound(xstrArrCd)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddNumeric(xstrArrCd(xIdx), 8, 0)
			Next

			xSql = xSql & " AND M_業者企業食材.業者CD in (" & xPara & ")"		
		End If		
		
	'◆科目選択あり
	If apintKamokuSelector <> P_CON_NO_SELECT then
		xSql = xSql & " and M_大分類.科目CD = ? "
		Call xParameterList.AddNumeric(apintKamokuSelector, 4, 0)
	End If

	'◆更新日指定あり
	If apintSelYearF <> P_CON_NO_SELECT then
		xSql = xSql & " and M_企業食材.更新日付 >= ? "
		Call xParameterList.AddVarchar(apstrSelDateF, 10)
	End If
	xSql = xSql & " order by M_企業食材.企業食材CD "
		
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afMakeWk(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If

	Set xParameterList = Nothing    
	afMakeWk = true
End function
%>

<%
function afUpdateWk()
'************************************************************************
'*  関数名      : afUpdateWk 
'*  機能概要    : ワークテーブル更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	

	afUpdateWk = false

	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList

	for xIdx = 0 to apintHyouziKensu
		xParameterList.Clear()
	  
   		'ワークテーブル更新
        xSql = ""
    	xSql = xSql & "update WM_ロス管理対象選択 "
    	xSql = xSql & " set ロス管理対象区分 = ? "
    	Call xParameterList.AddNumeric(apArrWkKousin_Rosu(xIdx), 1, 0)
    	xSql = xSql & " where 企業食材CD = ? " 
    	Call xParameterList.AddVarchar(apWkKousin_KigyoCD(xIdx), 13) 
    	xSql = xSql & " and SESSIONID = ? "
    	Call xParameterList.AddVarchar(apstrWkKousin_Rosu, 20)  	
    	xSql = xSql & " and 作成日時 =  ? "
    	Call xParameterList.AddVarchar(apWkSystemTime, 19)
    
   	 	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afUpdateWk(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			'DBアクセスエラー
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			exit function
		End If
 	Next
	Set xParameterList = Nothing
	afUpdateWk = true

End function
%>

<%
function afUpdateTbl_Select()
'************************************************************************
'*  関数名      : afUpdateTbl_Select 
'*  機能概要    : 更新対象一覧を取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	

	afUpdateTbl_Select = false

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	
	Set xParameterList = New ParameterList
	xParameterList.Clear()
	
	xSql = ""
	xSql = xSql & " select "
	xSql = xSql & "			企業CD"
	xSql = xSql & "		   ,企業食材CD"
	xSql = xSql & "		   ,ロス管理対象区分"
	xSql = xSql & "		   ,半製品区分"
	
	xSql = xSql & "   from WM_ロス管理対象選択 WM"
	
	xSql = xSql & "  where exists(select 'X' from M_企業食材 M"
	xSql = xSql & " 			   where WM.企業CD = M.企業CD"
	xSql = xSql & " 				 and WM.企業食材CD = M.企業食材CD"
	xSql = xSql & " 				 and WM.ロス管理対象区分 <> M.ロス管理対象区分"
	xSql = xSql & " 				 and WM.作成日時 > M.更新日付"
	xSql = xSql & " 				 and WM.SESSIONID = ? "
	Call xParameterList.AddVarchar(Session.sessionid, 20)
	xSql = xSql & " 				 and WM.作成日時 = ? "
	Call xParameterList.AddVarchar(apWkSystemTime, 19)
	xSql = xSql & " 				 and WM.企業CD = ? )"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL_NG:異常終了,SQL_DATA_NONE:ﾃﾞｰﾀ無し, SQL_SUCCESS:成功
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apListTbl, "afUpdateTbl_Select(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG 'エラー発生
		Set xParameterList = Nothing  
		Response.Clear()
		Response.Write("err")
		Response.End
	End Select
	apintPattern_RcdCount = xListCnt -1
	Set xParameterList = Nothing   
	afUpdateTbl_Select = true

End function
%>

<%
function afUpdateTbl()
'************************************************************************
'*  関数名      : function afUpdateTbl 
'*  機能概要    : テーブル更新
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	
	
	afUpdateTbl = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim ErrCd

	Set xParameterList = New ParameterList
	
	 'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
     apstrSysDate = cfSetDatetime()

	for xIdx = 0 to apintPattern_RcdCount
		xParameterList.Clear()
	
		xSql = ""
		xSql = xSql & " update "
		xSql = xSql & "			M_企業食材"
	
		xSql = xSql & "   set ロス管理対象区分 = ? "
		Call xParameterList.AddNumeric(apListTbl(P_CON_COL_UPDATE_ROSUKANRI,xIdx), 1, 0)
		xSql = xSql & "   , ユーザID = ? "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
		xSql = xSql & "   , 更新日付 = ? "
		Call xParameterList.AddVarchar(apstrSysDate, 19)
	
		xSql = xSql & "  where 企業CD = ? "
		Call xParameterList.AddNumeric(apListTbl(P_CON_COL_UPDATE_KIGYOU_CD,xIdx), 8, 0)
		xSql = xSql & "    and 企業食材CD = ? "
		Call xParameterList.AddVarchar(apListTbl(P_CON_COL_UPDATE_KIGYOUSYOKUZAI_CD,xIdx), 13)

		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afUpdateTbl(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
			'DBアクセスエラー
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
			Set xParameterList = Nothing   
			apintResult = SQL_NG
			exit function
		Else
			call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
		End If
		
		
		'▼▼▼▼▼ストアドプロシージャ「PM_レシピ関連食材設定変更」の呼び出し▼▼▼▼▼
		'ｵﾌﾞｼﾞｪｸﾄ生成
		Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
		'TMP_レシピ展開_半製品削除処理
		With apobjCommand
			'ｺﾈｸﾄ
			Set .ActiveConnection = objConn
			'TimeOut時間の設定
			.CommandTimeout = SQL_TIMEOUT
			'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
			.CommandType = 4
			'ｽﾄｱﾄﾞ名設定	
			.CommandText = "PM_レシピ関連食材設定変更"
			'ﾊﾟﾗﾒｰﾀ設定
			.Parameters.Append .CreateParameter("R_value",3,4)												'戻り値
			.Parameters.Append .CreateParameter("strSessionID",200,1,19,Session.SessionID)					'セッション
			.Parameters.Append .CreateParameter("numKigyoCd",3,1,,aplngLogonKigyoCd)								'企業CD
			.Parameters.Append .CreateParameter("numTenpoCd",3,1,,0)							'店舗CD
			.Parameters.Append .CreateParameter("strKigyoFoodCd",200,1,13,apListTbl(P_CON_COL_UPDATE_KIGYOUSYOKUZAI_CD,xIdx))	'半製品企業食材CD
			.Parameters.Append .CreateParameter("numHanseihinKubun",3,1,,apListTbl(P_CON_COL_UPDATE_HNSEIHIN,xIdx))									'半製品区分（0:食材 1:半製品）
			.Parameters.Append .CreateParameter("strMstChgDateTime",200,1,19,apstrSysDate)			'マスタ変更日時
			.Parameters.Append .CreateParameter("numChgKubun",3,1,,0)										'変更区分  （0:食材マスタ 1:レシピ）

			'実行
			.Execute
		end with
		'エラーｺｰﾄﾞｾｯﾄ
		ErrCd = apobjCommand.Parameters("R_value").value
		'エラーチェック
		If ErrCd=0 and ErrCd<>"" Then
		
		Else
			'エラー		
			Response.Write("err")
			call csOutputSqlLogError("afCallRecipeDll","afDelTMPHanseihinRecipe(meisai_ajax_search.asp) ErrCd:" & ErrCd)
			Set apobjCommand = Nothing  
			Exit function
		End if
		'▲▲▲▲▲ストアドプロシージャ▲▲▲▲▲
		
	Next
	
	Set xParameterList = Nothing
	Set apobjCommand = Nothing  
	
	afUpdateTbl = true
End function
%>

<%
function afMeisai_Hyouji()
'************************************************************************
'*  関数名      : function afMeisai_Hyouji()
'*  機能概要    : 明細表示
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	

	afMeisai_Hyouji = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
 '   apstrSysDate = Left(cfSetDatetime(), 10)
	
	Set xParameterList = New ParameterList
	xParameterList.Clear()
	
   '明細
    xSql = ""
    xSql = xSql & "select "
    xSql = xSql & "		  ロス管理対象区分"
    xSql = xSql & "		  ,企業食材CD"
    xSql = xSql & "		  ,企業食材名称"
    xSql = xSql & "		  ,大分類名称"
    xSql = xSql & "		  ,規格"
    xSql = xSql & "		  ,仕入先名 "
    xSql = xSql & "		  , SESSIONID"
    xSql = xSql & "		  ,作成日時"
    
	xSql = xSql & "	  from WM_ﾛｽ管理対象選択 "
	
	xSql = xSql & " where SESSIONID = ? " 
	Call xParameterList.AddVarchar(Session.sessionid, 20)
	xSql = xSql & " and   作成日時 = ? "
	Call xParameterList.AddVarchar(apWkSystemTime, 19)
	xSql = xSql & " order by 企業食材CD "

	apintResult = cfMkSearchTbl_Param(xSql,xParameterList,apintPageHoukou, apintPattern_MaxCount,aplngPattern_RcdNumber, xListCnt, apListTbl,"afMeisai_Hyouji(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	apintPattern_RcdCount = xListCnt 
	
	Set xParameterList = Nothing    
    
	afMeisai_Hyouji = true

End function
%>

<%	
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : asCreateHtml_Meisai_Search()
'*  機能概要    : 明細表示HTML
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　　: Rev 13.8.29 新規作成 by安田
'************************************************************************	
%>
<%
	Select Case apintResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Response.Clear()
		Response.Write("data_none")
		Response.End
		Exit Sub
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Response.Clear()
		Response.Write("data_none")
		Response.End
		Exit Sub
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Response.Clear()
		Response.Write("err")
		Response.End
		Exit Sub
	Case Else
	End Select
	
	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置（指定ページNo）
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	xMaxCount = apintPattern_MaxCount
	xRcdNumber = aplngPattern_RcdNumber
	xRcdCount = apintPattern_RcdCount
	xSearchResult = apintResult
	
' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
<div id="divPageButtons">
	<table style="width:1320px;">
	<tr>
		<td width="450px" class="cell_right">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPattern_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPattern_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selPattern_Page" class="selNum4" onchange="asPageMove_Pattern(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = xRcdCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPattern_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPattern_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_Pattern(this);" />
		</td>
		<td width="70px">&nbsp;
		</td>
		<td width="400px" class="cell_left">
			表示件数
			<select id="selPattern_MaxCount" class="selNum3" onchange="onChange_Pattern_MaxCount(this.value);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>

	<input type="hidden" id="hidPattern_MaxCount"      value="<% = apintPattern_MaxCount %>" />
	<input type="hidden" id="hidPattern_RcdNumber"     value="<% = aplngPattern_RcdNumber %>" />
	<input type="hidden" id="hidPattern_PageMax"       value="<% = xPageMax %>" />
</div>

<%
'◆◆◆検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<table class="tbl_radius tbl_shadow tbl_border" style="width:1320px;">
<colgroup>
	<col width="365px">
	<col width="95px">
	<col width="300px">
	<col width="140px">
	<col width="140px">
	<col width="215px">
</colgroup>
<tr>
	<td class="cell_header cell_center">
		ロス管理対象
	</td>
	<td class="cell_header cell_center">
		食材コード
	</td>
	<td class="cell_header cell_center">
		食材名称
	</td>
	<td class="cell_header cell_center">
		大分類名
	</td>
	<td class="cell_header cell_center">
		規格
	</td>
	<td class="cell_header cell_center">
		仕入先名
	</td>
</tr>

<%
for xIdx = 0 to ubound(apListTbl, 2)%>

<tr>
	<td class="cell_field">
	<Div class = input.chkPatternMain_Flg>
		<input type="radio" value="1" name="rdoRosuKanri_<% = xIdx %>" id="rdoRosuKanri1_<% = xIdx %>" <% = cfCompareToChecked(apListTbl( P_CON_COL_ROSUKANRI,xIdx), 1) %>>
			<label for="rdoRosuKanri1_<% = xIdx %>">対象(棚ロス・廃棄ロス)</label>
		<input type="radio" value="2" name="rdoRosuKanri_<% = xIdx %>" id="rdoRosuKanri2_<% = xIdx %>" <% = cfCompareToChecked(apListTbl( P_CON_COL_ROSUKANRI,xIdx), 2) %>>
			<label for="rdoRosuKanri2_<% = xIdx %>">対象(廃棄ロスのみ)</label>
		<input type="radio" value="0" name="rdoRosuKanri_<% = xIdx %>" id="rdoRosuKanri0_<% = xIdx %>" <% = cfCompareToChecked(apListTbl( P_CON_COL_ROSUKANRI,xIdx), 0) %>>
			<label for="rdoRosuKanri0_<% = xIdx %>">対象外</label>
	</Div>
	</td>
	<td class="cell_field cell_right">
		<%= apListTbl(P_CON_COL_SHOKUZAI_CD,xIdx)%>
		<input type="hidden" id="hidSyokuzai_Code_<% = xIdx %>" value="<%= apListTbl(P_CON_COL_SHOKUZAI_CD,xIdx)%>" />
	</td>
	<td class="cell_field cell_left">
		<%= apListTbl(P_CON_COL_SHOKUZAI_NM,xIdx)%>
	</td>
	<td class="cell_field cell_left">
		<%= apListTbl(P_CON_COL_DAIBUNRUI_NM,xIdx)%>
	</td>
	<td class="cell_field cell_left">
		<%= apListTbl(P_CON_COL_KIKAKU,xIdx)%>
	</td>
	<td class="cell_field cell_left">
		<%= apListTbl(P_CON_COL_SHIIRESAKI,xIdx)%>
	</td>
</tr>

<%Next%>
</table>
表示順：食材コード
	<input type="hidden" name="hidSESSIONID_0" 		id="hidSESSIONID_0"      value="<% = apListTbl(P_CON_COL_SESSIONID,0) %>" />
	<input type="hidden" name="hidSAKUSEI_NITIJI_0"  id="hidSAKUSEI_NITIJI_0"      value="<% = apListTbl(P_CON_COL_SAKUSEI_NITIJI,0) %>" />
    <input type="hidden" name="hidDetailListCnt" id="hidnDetailListCnt"      value="<% = ubound(apListTbl, 2) %>" />
</form>
</div>
<%
End Sub
%>

