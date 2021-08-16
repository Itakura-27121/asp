<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf100/include_ajax.asp"-->

<!--#INCLUDE FILE="../thf100/comment_ajax_html.asp"-->
<!--#INCLUDE FILE="../thf100/comment_ajax_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : comment_ajax.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.10.23 MonitorLog出力 by 森川
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.3.31  IE10以降において、発注コメント改行使用時に文字化けが発生する不具合を修正 by 末永
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 部門選択対応 by 吉村
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
	'■変数宣言
	Dim xintErrorCd							'エラーコード
    Dim xstrReqShiiresakiMeisho             '仕入先名称
    Dim xstrReqHaisoPatternMeisho           '配送パターン名称
	Dim apstrHattyuCommentHyojiTbl()		'表示用配列
	
	Const P_CON_COMMENT_READ   = 0			'発注コメント入力不可
	Const P_CON_COMMENT_INPUT  = 1			'発注コメント入力可
	
    Call csMonitorLog("comment_ajax.asp", "START")
	
	xintErrorCd = 0
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		call asReturn("err")
	End If
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_COMMENT_INITIAL
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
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
	if xintErrorCd <> 0 then
		if apintDefault_ShoriMode = P_CON_SHORI_MODE_COMMENT_INITIAL then
		'初期時はHTML表示
			call asErrHtml()
		else
			Response.Clear()
			call asReturn(xintErrorCd)
		end if
	end if
	
    Call csMonitorLog("comment_ajax.asp", "END" & vbCrLf)
    
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'************************************************************************
Sub asMain()

    Call csMonitorLog("comment_ajax.asp", "asMain")
    
	'■引継情報セット
	apstrLogName                                = cfRequestToCStr("hidCommentLogName")
	apintReqTenpoCd                             = CLng(Request("hidCommentTenpoCd"))                                '店舗コード
	apintReqBumonCd                             = CLng(Request("hidCommentBumonCd"))                                '部門コード
	apstrReqShiiresakiCD                        = CLng(Request("lngCommentShiiresakiCD"))                           '仕入先CD
	apstrReqHaisoPatternCD                      = CLng(Request("intCommentHaisoPatternCD"))                         '配送パターンCD
	apstrReqWorkCreateDateTime_THF100           = cfRequestToCStr("strCommentCreateDateTime")                       'ワーク作成日時
	apstrHachubi                                = cfRequestToCStr("strCommentHachubi")                              '発注日
	apstrBaseDay                                = cfRequestToCStr("hidCommentBaseDay")                              '基点日
	
	if apintDefault_ShoriMode = P_CON_SHORI_MODE_COMMENT_INITIAL then
	'初期時のみ取得必要
	    Dim objBASP
	    Set objBASP = Server.CreateObject("BASP21")
	    
		apstrReqTenpoMeisho                         = cfRequestToCStrWithBASP("hidCommentTenpoMeisho", objBASP)         '店舗名称
		apstrReqBumonMeisho                         = cfRequestToCStrWithBASP("hidCommentBumonMeisho", objBASP)         '部門名称
		xstrReqShiiresakiMeisho                     = cfRequestToCStrWithBASP("strCommentShiiresakiMeisho", objBASP)    '仕入先名称
		xstrReqHaisoPatternMeisho                   = cfRequestToCStrWithBASP("strCommentHaisoPatternMeisho", objBASP)  '配送パターン名称
		
		Set objBASP = Nothing
	end if
	
    	
	'メイン処理
	select case apintDefault_ShoriMode
	case P_CON_SHORI_MODE_COMMENT_INITIAL
	    '■■■■■操作ログ出力(画面起動)■■■■■
	    Call asPutUserActionLog_Start(apintReqTenpoCd,apintReqBumonCd,apstrReqShiiresakiCD,apstrReqHaisoPatternCD,cfRequestToCStr("strCommentHatchuSoteibi"))
	
		'表示データ取得
		if Not(afGetHattyuComment) then exit sub
		
        '■■■■■操作ログ出力(検索終了時)■■■■■
        Call asPutUserActionLog_Search_End()
            
		'画面表示
		call asCreateHtml_Comment
	
	case P_CON_SHORI_MODE_COMMENT_UPDATE
        Call csCollectOperationLog("コメント更新")
        
	    '■■■■■操作ログ出力(更新開始)■■■■■
	    Call asPutUserActionLog_Update_Start
	    
		'更新処理
		if Not(afUpdateComment) then exit sub
	end select
	
End Sub

function afGetHattyuComment()
'************************************************************************
'*  関数名      : afGetHattyuComment() 
'*  機能概要    : 発注コメント情報取得
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        : タブレット・スマホは入力件数も取得
'*              : 通常設定のｺﾒﾝﾄ（追加配送区分=0）のみ取得する
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 部門選択対応 by 吉村
'*              : Rev 21.8.11   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xTempCnt
Dim xNouhinDate
Dim xIdx
    
    afGetHattyuComment = False
    
    Call csMonitorLog("comment_ajax.asp", "afGetHattyuComment")
    
    Set xParameterList = New ParameterList
    xSql = ""
    For xIdx = 0 To 7
        If xIdx = 0 Then
            xNouhinDate = apstrBaseDay
        Else
            xNouhinDate = DateAdd("d", xIdx, apstrBaseDay)
            
            xSql = xSql & " "
            xSql = xSql & "UNION"   'MEMO:UNION ALLでよいような？
            xSql = xSql & " "
        End If
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS 納品日"
        Call xParameterList.AddVarchar(xNouhinDate, 10)     '<納品日, varchar(10),>
        If xIdx = 0 Then
            xSql = xSql & ",WH_発注状況一覧2014.当日納品日 AS 納品可能状態"
        Else
            xSql = xSql & ",WH_発注状況一覧2014.納品日" & xIdx & " AS 納品可能状態"
        End If
        xSql = xSql & ",H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ"
        xSql = xSql & ",H_発注ｺﾒﾝﾄF.更新日付"
        xSql = xSql & ",H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID"
        xSql = xSql & ",H_発注ｺﾒﾝﾄF.締日時"
        xSql = xSql & ",H_発注ｺﾒﾝﾄF.ID"
        If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
            xSql = xSql & ",COUNT(入力件数用F.企業CD) AS 入力件数"
        End If
        xSql = xSql & " FROM WH_発注状況一覧2014 WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN H_発注ｺﾒﾝﾄF WITH(NOLOCK)"
        xSql = xSql & " ON WH_発注状況一覧2014.企業CD = H_発注ｺﾒﾝﾄF.企業CD"
        xSql = xSql & " AND WH_発注状況一覧2014.店舗CD = H_発注ｺﾒﾝﾄF.店舗CD"
        xSql = xSql & " AND WH_発注状況一覧2014.部門CD = H_発注ｺﾒﾝﾄF.部門CD"
        xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD = H_発注ｺﾒﾝﾄF.仕入先CD"
        xSql = xSql & " AND WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD = H_発注ｺﾒﾝﾄF.配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & " AND WH_発注状況一覧2014.追加配送区分 = H_発注ｺﾒﾝﾄF.追加配送区分"
        xSql = xSql & " AND H_発注ｺﾒﾝﾄF.納品日 = ?"
        Call xParameterList.AddVarchar(xNouhinDate, 10)     '<納品日, varchar(10),>
        If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
            xSql = xSql & " LEFT JOIN H_発注ｺﾒﾝﾄF AS 入力件数用F WITH (NOLOCK)"
            xSql = xSql & " ON WH_発注状況一覧2014.企業CD = 入力件数用F.企業CD"
            xSql = xSql & " AND WH_発注状況一覧2014.店舗CD = 入力件数用F.店舗CD"
            xSql = xSql & " AND WH_発注状況一覧2014.部門CD = 入力件数用F.部門CD"
            xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD = 入力件数用F.仕入先CD"
            xSql = xSql & " AND WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD = 入力件数用F.配送ﾊﾟﾀｰﾝCD"
            xSql = xSql & " AND WH_発注状況一覧2014.追加配送区分 = 入力件数用F.追加配送区分"
            xSql = xSql & " AND 入力件数用F.納品日 = ?"
            Call xParameterList.AddVarchar(xNouhinDate, 10) '<納品日, varchar(10),>
        End if
        xSql = xSql & " WHERE WH_発注状況一覧2014.作成日時 = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.AspitID = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.仕入先CD = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.配送ﾊﾟﾀｰﾝCD = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.企業CD = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.店舗CD = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.部門CD = ?"
        xSql = xSql & " AND WH_発注状況一覧2014.追加配送区分 = 0"
        Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '<作成日時, varchar(19),>
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  '<AspitID, nvarchar(60),>
        Call xParameterList.AddNumeric(apstrReqShiiresakiCD, 9, 0)              '<仕入先CD, numeric(9,0),>
        Call xParameterList.AddNumeric(apstrReqHaisoPatternCD, 4, 0)            '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '<企業CD, numeric(8,0),>
        Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)                   '<店舗CD, numeric(4,0),>
        Call xParameterList.AddNumeric(apintReqBumonCd, 8, 0)                   '<部門CD, numeric(4,0),>
        If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
            xSql = xSql & " GROUP BY"
            If xIdx = 0 Then
                xSql = xSql & " WH_発注状況一覧2014.当日納品日"
            Else
                xSql = xSql & " WH_発注状況一覧2014.納品日" & xIdx
            End If
            xSql = xSql & ",H_発注ｺﾒﾝﾄF.発注ｺﾒﾝﾄ"
            xSql = xSql & ",H_発注ｺﾒﾝﾄF.更新日付"
            xSql = xSql & ",H_発注ｺﾒﾝﾄF.ﾕｰｻﾞID"
            xSql = xSql & ",H_発注ｺﾒﾝﾄF.締日時"
            xSql = xSql & ",H_発注ｺﾒﾝﾄF.ID"
        End If
    Next
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 1"  'MEMO:納品日？
    xSql = xSql & ",7"  'MEMO:ID？
    
    Call csSQLMonitorLog("comment_ajax.asp", "afGetHattyuComment", xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, apstrHattyuCommentHyojiTbl, "afGetHattyuComment(comment_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetHattyuComment(comment_ajax.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        xintErrorCd = P_CON_AJAX_RESULT_ERROR
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
            xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            xintErrorCd = P_CON_AJAX_RESULT_ERROR
        End If
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afGetHattyuComment = True
    
end function

Function afUpdateComment()
'************************************************************************
'*  関数名      : Function afUpdateComment
'*  機能概要    : データの更新
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim xTempCnt
Dim xIdx
Dim xTemp
Dim objBASP
Dim xlngCommentDataCount			'発注コメント明細行数
Dim xstrComment						'発注コメント
Dim xstrCommentNouhinBi				'納品日
Dim xstrCommentKoushinBi			'更新日
Dim xstrCommentID					'H_発注ｺﾒﾝﾄF_ID
Dim xintCommentChangeFlg			'変更フラグ
Dim xstrCommentRep                  '発注コメント 登録用変換後
Dim xstrCommentDelBr				'発注コメント 改行のみ時用
Dim xKoushinDataUmuFlg				'更新データ有無フラグ(0:無し、1:有り)
Dim xUpdDate						'更新日付 締時間跨ぎﾁｪｯｸ・更新時使用
Dim xUpdateCount					'更新件数
Dim xShimeJikan						'締時間
Dim xHaisoPatternList_Shiiresaki()	'仕入先配送ﾊﾟﾀｰﾝ配列
Dim xHaisoPatternCount_Shiiresaki	'仕入先配送ﾊﾟﾀｰﾝ配列数
Dim xDummy

	afUpdateComment = false
	
	Call csMonitorLog("comment_ajax.asp", "afUpdateComment")
	
	xlngCommentDataCount       = Clng(request("lngCommentDataCount"))			'発注コメント明細行数
	xKoushinDataUmuFlg = 0
	xUpdateCount = 0
	Set xParameterList = New ParameterList


'********** 他ユーザチェック（始）**********

	'更新日付
	xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	
	
'********** 発注時間日跨ぎチェック（始）**********
	
    '【発注関連共通関数用】
    Dim apObjVbs_Order
    Set apObjVbs_Order = New vbs_order_cpt
    Call apObjVbs_Order.SetRequiredItem(Request("strLogName"),apblnConst_DebugMode)
	    
	'仕入先データ取得
	xHaisoPatternCount_Shiiresaki = apObjVbs_Order.cfGetShiiresakiHaisoPatternDetail(Session("Wk_ComCd") _
	                                                                         ,apintReqTenpoCd _
	                                                                         ,apintReqBumonCd _
	                                                                         ,apstrHachubi _
	                                                                         ,apstrReqShiiresakiCD _
	                                                                         ,apstrReqHaisoPatternCD _
	                                                                         ,"" _
	                                                                         ,xHaisoPatternList_Shiiresaki)

	Select Case xHaisoPatternCount_Shiiresaki
	Case -99    '処理エラー
		xintErrorCd = P_CON_AJAX_RESULT_ERROR
        Exit Function
	Case 0      'データ無し
			'マスタが変更されています
		xintErrorCd = P_CON_AJAX_RESULT_OTHERMASTERUPDATE
        Exit Function
	Case Else   'データ有り  
	End Select
	
    '締時間取得
    xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime(Session("Wk_ComCd") _
                                      ,apintReqTenpoCd _
                                      ,xHaisoPatternList_Shiiresaki(0,0) _
                                      ,xHaisoPatternList_Shiiresaki(6,0) _
                                      ,xHaisoPatternList_Shiiresaki(1,0) _
                                      ,apstrHachubi _
                                      ,xDummy)
    Select Case xShimeJikan
    Case SQL_NG
		xintErrorCd = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_AJAX_RESULT_ERROR)
        Exit Function
	Case "0"      'データ無し
		'マスタが変更されています
		xintErrorCd = P_CON_AJAX_RESULT_OTHERMASTERUPDATE
        Exit Function
	Case Else   'データ有り
    End Select
	
	'締時間跨ぎチェック
    If Not apObjVbs_Order.cfCheckShimeTimeOver(xShimeJikan _
                                              ,apstrReqWorkCreateDateTime_THF100 _
                                              ,xUpdDate) Then
        '■■■■■チェックログ出力(締時間跨ぎチェック)■■■■■
        Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","NG")
		xintErrorCd = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_AJAX_RESULT_HIMATAGI)
        Exit Function
    End If
	
	'********** 発注時間日跨ぎチェック（終）**********
	
	'●●●トランザクション
	objConn.BeginTrans
	
	for xIdx = 0 to xlngCommentDataCount -1
		
    	xParameterList.Clear()
	
		xintCommentChangeFlg = CLng(request("intCommentChangeFlg" & xIdx))
		'変更があったもののみ更新対象
		if xintCommentChangeFlg = "1" then
		    Set objBASP = Server.CreateObject("BASP21")
			xstrComment   =cfRequestToCStrWithBASP("strComment" & xIdx, objBASP)
		    Set objBASP = Nothing
		    
			xstrCommentNouhinBi  = cfRequestToCStr("strCommentNouhinBi" & xIdx)
			xstrCommentKoushinBi = cfRequestToCStr("strCommentKoushinBi" & xIdx)
			xstrCommentID        = cfRequestToCStr("strCommentID" & xIdx)
		

			'--- 発注コメント入力の改行コードを処理(パラメータ化クエリにより処理不要)
			xstrCommentRep = Replace(xstrComment, vbCrLf, vbNewLine)
			if xstrCommentRep = xstrComment then
				xstrCommentRep = Replace(xstrComment, vbCr, vbNewLine)
			end if
			if xstrCommentRep = xstrComment then
				xstrCommentRep = Replace(xstrComment, vbLf, vbNewLine)
			end if
			'--- 改行コードのみの場合の処理
			xstrCommentDelBr = Replace(xstrComment, vbCrLf, "")
			if xstrCommentDelBr = xstrComment then
				xstrCommentDelBr = Replace(xstrComment, vbCr, "")
			end if
			if xstrCommentDelBr = xstrComment then
				xstrCommentDelBr = Replace(xstrComment, vbLf, "")
			end if
			if Trim(xstrCommentDelBr) = "" then 
				xstrComment	= ""
                xstrCommentRep = ""
			end if
		
			if xstrCommentID = "" then
	    	'◆◆◆アクションログ出力(発注コメントデータ登録直前)
				'チェック
				xSql = "SELECT 更新日付 FROM H_発注ｺﾒﾝﾄF "
				xSql = xSql & " WHERE 企業CD = ?"
				xSql = xSql & " AND 店舗CD = ?"
				xSql = xSql & " AND 部門CD = ?"
				xSql = xSql & " AND 仕入先CD = ?"
				xSql = xSql & " AND 配送パターンCD = ?"
				xSql = xSql & " AND 追加配送区分 = 0"
				xSql = xSql & " AND 当日ﾌﾗｸﾞ = 0"
				xSql = xSql & " AND 納品日 = ?"
				xSql = xSql & " AND 締ﾌﾗｸﾞ = 0"
				
				Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)			'企業CD
				Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)				'店舗CD
				Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)				'部門CD
				Call xParameterList.AddNumeric(apstrReqShiiresakiCD, 8, 0)			'仕入先CD
				Call xParameterList.AddNumeric(apstrReqHaisoPatternCD, 4, 0)		'配送ﾊﾟﾀｰﾝCD
				Call xParameterList.AddVarchar(xstrCommentNouhinBi, 10)				'納品日
				
                xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afUpdateComment(comment_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                    '他のユーザに新規登録されている
                    Set xParameterList = Nothing
                    xintErrorCd = P_CON_AJAX_RESULT_OTHERCOMMENTUPDATE
                    objConn.RollbackTrans
                    '■■■■■チェックログ出力(他ユーザ更新チェック)■■■■■
                    Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")
                    Exit Function
                Case SQL_DATA_NONE
                Case Else
                    'SQL_NG
                    Set xParameterList = Nothing
                    If cfSystemRetryPossible(xResultCode) Then
                        xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        xintErrorCd = P_CON_AJAX_RESULT_ERROR
                    End If
                    objConn.RollbackTrans
                    Exit Function
                End Select
	    		
	    		xParameterList.Clear()
	    	
			'◆登録処理
				xSql = "INSERT INTO H_発注ｺﾒﾝﾄF(企業CD"
				xSql = xSql & ",店舗CD"
				xSql = xSql & ",部門CD"
				xSql = xSql & ",仕入先CD"
				xSql = xSql & ",営業所CD"
				xSql = xSql & ",配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & ",当日ﾌﾗｸﾞ"
				xSql = xSql & ",納品日"
				xSql = xSql & ",発注ｺﾒﾝﾄ"
				xSql = xSql & ",発注日"
				xSql = xSql & ",締ﾌﾗｸﾞ"
				xSql = xSql & ",締日時"
				xSql = xSql & ",追加配送区分"
				xSql = xSql & ",ﾕｰｻﾞID"
				xSql = xSql & ",更新日付"
				xSql = xSql & " )VALUES(?"	'企業CD
				xSql = xSql & ",?"	'店舗CD
				xSql = xSql & ",?"	'部門CD
				xSql = xSql & ",?"	'仕入先CD
				xSql = xSql & ",0"	'営業所CD
				xSql = xSql & ",?"	'配送ﾊﾟﾀｰﾝCD
				xSql = xSql & ",0"	'当日ﾌﾗｸﾞ 使用していないので 0 を登録
				xSql = xSql & ",?"	'納品日
				xSql = xSql & ",?"	'発注ｺﾒﾝﾄ
				xSql = xSql & ",?"	'発注日
				xSql = xSql & ",0"	'締ﾌﾗｸﾞ
				xSql = xSql & ",''"	'締日時
				xSql = xSql & ",0"	'追加配送区分 (thf100から登録できるのは通常分のｺﾒﾝﾄのみ)
				xSql = xSql & ",?"	'ﾕｰｻﾞID
				xSql = xSql & ",?"	'更新日付
				xSql = xSql & ")"
				
				Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)			'企業CD
				Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)				'店舗CD
				Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)				'部門CD
				Call xParameterList.AddNumeric(apstrReqShiiresakiCD, 8, 0)			'仕入先CD
				Call xParameterList.AddNumeric(apstrReqHaisoPatternCD, 4, 0)		'配送ﾊﾟﾀｰﾝCD
				Call xParameterList.AddVarchar(xstrCommentNouhinBi, 10)				'納品日
				Call xParameterList.AddVarchar(xstrCommentRep, 200)					'発注ｺﾒﾝﾄ
				Call xParameterList.AddVarchar(apstrHachubi, 10)					'発注日
				Call xParameterList.AddVarchar(Session("LogonID"), 8)				'ﾕｰｻﾞID
				Call xParameterList.AddVarchar(xUpdDate, 19)						'更新日付
				
				'■■■■■操作ログ出力(登録)■■■■■
				call asPutUserActionLog_Update(apstrReqHaisoPatternCD,xstrCommentNouhinBi,xstrComment,0)
				xUpdateCount = xUpdateCount + 1
					
                xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateComment(comment_ajax.asp):insert", Request("strLogName"),apblnConst_DebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    Set xParameterList = Nothing
                    If cfSystemRetryPossible(xResultCode) Then
                        xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        xintErrorCd = P_CON_AJAX_RESULT_ERROR
                    End If
                    objConn.RollbackTrans
                    Exit Function
                End Select
	            
	            xKoushinDataUmuFlg = 1
			else
			'◆更新・削除処理
				
				'他ユーザチェック
				xSql = " SELECT 更新日付 FROM"
				xSql = xSql & " H_発注ｺﾒﾝﾄF WITH (NOLOCK) "
				xSql = xSql & " WHERE ID       = ?"

				Call xParameterList.AddNumeric(xstrCommentID, 32, 0)			'H_発注ｺﾒﾝﾄF_ID
				
				
                xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afUpdateComment(comment_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case SQL_DATA_NONE
                    'データ削除されている
                    Set xParameterList = Nothing
                    xintErrorCd = P_CON_AJAX_RESULT_OTHERCOMMENTUPDATE
                    objConn.RollbackTrans
                    '■■■■■チェックログ出力(他ユーザ更新チェック)■■■■■
                    Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")
                    Exit Function
                Case Else
                    'SQL_NG
                    Set xParameterList = Nothing
                    If cfSystemRetryPossible(xResultCode) Then
                        xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        xintErrorCd = P_CON_AJAX_RESULT_ERROR
                    End If
                    objConn.RollbackTrans
                    Exit Function
                End Select

				'他で更新されていないかのチェック
				if xstrCommentKoushinBi < xTemp then
					Set xParameterList = Nothing
					xintErrorCd = P_CON_AJAX_RESULT_OTHERCOMMENTUPDATE
					objConn.RollbackTrans
       				'■■■■■チェックログ出力(他ユーザ更新チェック)■■■■■
                	Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")
					exit function
				end if

    			xParameterList.Clear()
    			
    			if xstrComment <> "" then
    			'◆更新処理
	    			'◆◆◆アクションログ出力(発注コメントデータ更新直前)
			
					xSql = "UPDATE H_発注ｺﾒﾝﾄF SET"
					xSql = xSql & " 発注ｺﾒﾝﾄ = ?"
					xSql = xSql & ",ﾕｰｻﾞID   = ?"
					xSql = xSql & ",更新日付 = ?"
					xSql = xSql & " WHERE ID = ?"
					
					Call xParameterList.AddVarchar(xstrCommentRep, 200)				'発注ｺﾒﾝﾄ
					Call xParameterList.AddVarchar(Session("LogonID"), 8)			'ﾕｰｻﾞID
					Call xParameterList.AddVarchar(xUpdDate, 19)					'更新日付
					Call xParameterList.AddNumeric(xstrCommentID, 32, 0)			'H_発注ｺﾒﾝﾄF_ID
								
					'■■■■■操作ログ出力(更新)■■■■■
					call asPutUserActionLog_Update(apstrReqHaisoPatternCD,xstrCommentNouhinBi,xstrComment,1)
					xUpdateCount = xUpdateCount + 1
					
                    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateComment(comment_ajax.asp):update", Request("strLogName"),apblnConst_DebugMode)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case Else
                        'SQL_NG
                        Set xParameterList = Nothing
                        If cfSystemRetryPossible(xResultCode) Then
                            xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Else
                            xintErrorCd = P_CON_AJAX_RESULT_ERROR
                        End If
                        objConn.RollbackTrans
                        Exit Function
                    End Select
			    else
    			'◆削除処理
	    			'◆◆◆アクションログ出力(発注コメントデータ削除直前)
			
					xSql = "DELETE FROM H_発注ｺﾒﾝﾄF "
					xSql = xSql & " WHERE ID = ?"
					
					Call xParameterList.AddNumeric(xstrCommentID, 32, 0)			'H_発注ｺﾒﾝﾄF_ID
					
					'■■■■■操作ログ出力(登録)■■■■■
					call asPutUserActionLog_Update(apstrReqHaisoPatternCD,xstrCommentNouhinBi,xstrComment,2)
					xUpdateCount = xUpdateCount + 1
					
                    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateComment(comment_ajax.asp):update", Request("strLogName"),apblnConst_DebugMode)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case Else
                        'SQL_NG
                        Set xParameterList = Nothing
                        If cfSystemRetryPossible(xResultCode) Then
                            xintErrorCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Else
                            xintErrorCd = P_CON_AJAX_RESULT_ERROR
                        End If
                        objConn.RollbackTrans
                        Exit Function
                    End Select
			    end if
			    
	            xKoushinDataUmuFlg = 1
	            
			end if		
		end if
		
	next
	
	'●●●コミット
	objConn.CommitTrans
	
	'■■■■■操作ログ出力(更新終了)■■■■■
    Call asPutUserActionLog_Update_End(xUpdateCount)
	
	Set xParameterList = Nothing
	
	afUpdateComment = true
	
End Function

%>