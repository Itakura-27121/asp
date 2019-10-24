<!-- meisai.asp Revision 18.1.19 -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'*          　    : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　    : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'*          　    : Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./common.asp"-->
<!--#INCLUDE FILE="./meisai_js.asp"-->

<%
Dim apstrFromDate			'売上日From(yyyy/mm/dd)
Dim apstrToDate				'売上日To(yyyy/mm/dd)
Dim apstrUpdDateFromDate	'更新日付From(yyyy/mm/dd)
Dim apstrUpdDateToDate		'更新日付To(yyyy/mm/dd)
Dim apintKoushinCnt			'更新行数
Dim apintRcdNum
Dim apintKensakuHoukou
Dim apstrUserId
Dim apblnResultFlg
Dim apintDataCnt          '検索結果データ件数
Dim apstrTblData()
Dim apBlnBackBtn
Dim apBlnNextBtn
Dim apstrSessionId
Dim apConfirmError
Dim apUpdCheckTime		'他ユーザ更新チェック用時間
Dim apArrErrDetailTbl()	'更新時エラー詳細内容テーブル
Dim apErrCnt
Dim apintChkCount	
Dim apintDefChkCount	
Dim apblnIsDispChkDelReImport
	'メイン
	call asMeisaiMain

Sub asMeisaiMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'初期処理
	call asGetInitData
	
	Select case cstr(agintPhase)
		case P_CON_SEARCH	'初回
			'検索一度目の時間を取得他ユーザ更新チェック用(+ WK作成日時用)
			apUpdCheckTime = cfSetDatetime()
			
			call afDel_WK				'作業データ削除				
				
			'明細データ取得
			if afGetData = false then
				call asDisplayMsg(agintError)
				exit sub
			end if

			'前へ/次へボタン表示制御
			Call asSetPreNextBtnDisp()
		
			'HTML文作成
			call asEditHTML
			
		case P_CON_RE_SEARCH	'次･前データ移動時
			'入力作業データ編集
			if afEdit_WK = false then
				call asDisplayMsg(agintError)
				exit sub
			end if			
			'明細データ取得
			if afGetData = false then
				call asDisplayMsg(agintError)
				exit sub
			end if

			'前へ/次へボタン表示制御
			Call asSetPreNextBtnDisp()
		
			'HTML文作成
			call asEditHTML			
				
		case P_CON_COMFIRM	'確認画面表示
			'入力作業データ編集
			if afEdit_WK = false then
				call asDisplayMsg(agintError)
				exit sub
			end if	
			
			if apMenuStrPhase = P_CON_URIAGEBI_PHASE then
			'売上日更新のみ
				'確認画面用データ作成
				if afEditConfirmData = false then
					call asDisplayMsg(agintError)
					exit sub
				end if
			end if
					
			'確認画面用データ取得
			if afGetConfirmData = false then
				call asDisplayMsg(agintError)
				exit sub
			end if
				
			call asConfirmDispHtml	'確認画面表示
			
		case P_CON_RTN	'戻る時
			'明細データ取得
			if afGetData = false then
				call asDisplayMsg(agintError)
				exit sub
			end if

			'前へ/次へボタン表示制御
			Call asSetPreNextBtnDisp()
		
			'HTML文作成
			call asEditHTML			
				
		case P_CON_UPDATE	'データ更新
            
            'ワークテーブル更新（メニュー設定区分）
			if afUpdateWork_MenuKbn = false then	
				call asDisplayMsg(agintError)			
				exit sub
			end if

			'データ取得
			if afGetKoushinData = false then	
				call asDisplayMsg(agintError)			
				exit sub
			end if

			'データ更新
			call asKoushin

			'画面表示
			if apErrCnt > 0 then
				'エラー内容表示
				call asProcedureErrorDetailHtml
			else
				'作業データ削除
				call afDel_WK 
				'更新完了表示
				call asDisplayMsg(3)
			end if
		case else
	end select
		
end sub

function afDel_WK()
'************************************************************************
'*  関数名　　: function afDel_WK() 
'*  版数　　　: 001
'*  機能概要　: 作業データ削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim xStr
Dim xRecCnt

	afDel_WK = false
	
	'データベース接続・トランザクション開始
	call cfConnectDatabase

	xStr = "DELETE FROM WAK_履歴F"
	xStr = xStr & " WHERE SESSIONID = '" & session.SessionID & "' AND 作成日時 = '" & apUpdCheckTime & "'"

	objConn.execute xStr, xRecCnt
		    
	If err<>0 Then
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDel_WK(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
		call cfCloseDatabase
		Exit Function
	End If

	call cfCloseDatabase

	afDel_WK = true
End function

function afEdit_WK()
'************************************************************************
'*  関数名　　: function afEdit_WK() 
'*  版数　　　: 001
'*  機能概要　: 入力情報ﾃｰﾌﾞﾙ編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
dim xIdx
dim xFlg
dim xNew
dim xTbl()
dim xStr
Dim xRecCnt
Dim xSyoriFlg

	afEdit_WK = false

	on error resume next

	'if apintKoushinCnt > 0 then
		'データベース接続
		call cfConnectDatabase
		'トランザクション開始
		objConn.BeginTrans

		'表示行数分繰り返し
		for xIdx = 0 to apintKoushinCnt
	
			'入力値取得
			xFlg = false
			xSyoriFlg = 0
			if Request("chkDel" & xIdx) = "true" then
				xFlg = true
				xNew = "9999/99/99"
				xSyoriFlg = 2
            elseif Request("chkDelReimport" & xIdx) = "true" then
				xFlg = true
				xNew = "9999/99/99"
				xSyoriFlg = 3
			else
				if isdate(Request("selYY" & xIdx) & "/" & Request("selMM" & xIdx) & "/" & Request("selDD" & xIdx)) = true then
					xFlg = True
					xNew = Request("selYY" & xIdx) & "/" & Request("selMM" & xIdx) & "/" & Request("selDD" & xIdx)
				end if		
			end if
			
			if Request("chkMath" & xIdx) = "true" then
				xSyoriFlg = 1
			end if
			
			redim preserve xTbl(5, xIdx) 
			xTbl(0, xIdx) = Request("hidKigyoCd" & xIdx)
			xTbl(1, xIdx) = Request("hidTenpoCd" & xIdx)
			xTbl(2, xIdx) = Request("hidUriYmd" & xIdx)
			if xFlg = true then
				xTbl(3, xIdx) = xNew
			else
				xTbl(3, xIdx) = ""	
			end if
			xTbl(4, xIdx) = Request("hidJyunUriage" & xIdx)
			xTbl(5, xIdx) = Request("hidSouUriage" & xIdx)

			'既存(UPDATE)・新規(INSERT)判定
			xStr = "SELECT COUNT(*) as 件数 FROM WAK_履歴F"
			xStr = xStr & " WHERE 企業CD = " & clng(xTbl(0, xIdx)) & " AND 店舗CD = " & Clng(xTbl(1, xIdx)) & " AND 旧売上日 = '" & xTbl(2, xIdx) & "'"
			xStr = xStr & " AND SESSIONID = '" & session.SessionID & "' AND 作成日時 = '" & apUpdCheckTime & "'"
			objRS.Open xStr,objConn
			if objRs.EOF = true then
				If err<>0 Then
					Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDel_WK(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
					objConn.RollbackTrans	'ロールバック
					call cfCloseDatabase
					Exit Function
				End If
			else
				if objRS("件数") = 0 then
					xStr = "INSERT INTO WAK_履歴F (SESSIONID,作成日時,企業CD,店舗CD,旧売上日,新売上日,売上額,総売上,処理ﾌﾗｸﾞ,ﾕｰｻﾞｰID,更新日付) VALUES( "
					xStr = xStr & "'" & session.SessionID & "','" & apUpdCheckTime & "'"
					xStr = xStr & "," & clng(xTbl(0, xIdx)) & ", " & Clng(xTbl(1, xIdx)) & ", '" & xTbl(2, xIdx) & "'"
					xStr = xStr & ", '" & xTbl(3, xIdx) & "'," & ccur(xTbl(5, xIdx)) & "," & ccur(xTbl(4, xIdx)) & "," & xSyoriFlg & ", '" & agstrUserId & "', '*" & left(session.SessionID,18) & "')"

					objConn.execute xStr, xRecCnt
				else
					xStr = "UPDATE WAK_履歴F SET 新売上日 = '" & xTbl(3, xIdx) & "', 処理ﾌﾗｸﾞ = " & xSyoriFlg & ", ﾕｰｻﾞｰID = '" & agstrUserId & "', 更新日付 = '*" & left(session.SessionID,18) & "'"
					xStr = xStr & " WHERE 企業CD = " & clng(xTbl(0, xIdx)) & " AND 店舗CD = " & Clng(xTbl(1, xIdx)) & " AND 旧売上日 = '" & xTbl(2, xIdx) & "'"
					xStr = xStr & " AND SESSIONID = '" & session.SessionID & "' AND 作成日時 = '" & apUpdCheckTime & "'"

					objConn.execute xStr, xRecCnt
				end if
			end if
						    
			If err<>0 Then
				Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDel_WK(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
				objConn.RollbackTrans	'ロールバック
				call cfCloseDatabase
				Exit Function
			End If
			objRS.close
		next
	
		'コミット
		objConn.CommitTrans
		'データベース接続解除
		call cfCloseDatabase
	'end if

	afEdit_WK = true
	
End function

sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData() 
'*  機能概要　: 初期処理
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************   

	'システム日付取得(yyyy/mm/dd)
	apStrSysDate=left(cfSetDatetime(),10)
	agstrUserId = CStr(Session("LogonID"))
	agintPhase  = Request("hidPhase")	'ﾌｪｰｽﾞ
	apintHyojiKensu = request("selKensu")		'表示件数
	aplngSelKigyoCd   = Cstr(request("hidSelKigyoCd"))
	apintSelTenpoCd   = Cstr(request("hidSelTenpoCd"))
	
	if Trim(Request("selYearFrom")) <> "" then
		apintSelYearFrom  = Clng(Request("selYearFrom"))
		apintSelMonthFrom = Clng(Request("selMonthFrom"))
		apintSelDayFrom   = Clng(Request("selDayFrom"))
		apstrFromDate     = right("0000" & apintSelYearFrom,4) & "/" & right("00" & apintSelMonthFrom,2) & "/" & right("00" & apintSelDayFrom,2)
	else
		apintSelYearFrom  = ""
		apintSelMonthFrom = ""
		apintSelDayFrom   = ""
		apstrFromDate    = ""
	end if
	
	if Trim(Request("selYearTo")) <> "" then
		apintSelYearTo    = Clng(Request("selYearTo"))
		apintSelMonthTo   = Clng(Request("selMonthTo"))
		apintSelDayTo     = Clng(Request("selDayTo"))	
		apstrToDate       = right("0000" & apintSelYearTo,4) & "/" & right("00" & apintSelMonthTo,2) & "/" & right("00" & apintSelDayTo,2)
	else
		apintSelYearTo    = ""
		apintSelMonthTo   = ""
		apintSelDayTo     = ""
		apstrToDate       = ""
	end if

	if Trim(CStr(Request("hidMenuPhase"))) <> "" then
	  apMenuStrPhase   = Clng(Request("hidMenuPhase"))
	else
	  apMenuStrPhase		   = 0	  
	end if
	if Clng(apMenuStrPhase) = 0 then
		apstrMainTable   = "AK_日別売上F" 
	else
		apstrMainTable   = "A_日別売上F" 
	end if	
	if Clng(apMenuStrPhase) = 1 and Trim(CStr(Session("ComType"))) = CON_ASPIT then
		if Trim(Request("selUpdDateYearFrom")) <> "" then
			apintSelUpdDateYearFrom  = Clng(Request("selUpdDateYearFrom"))
			apintSelUpdDateMonthFrom = Clng(Request("selUpdDateMonthFrom"))
			apintSelUpdDateDayFrom   = Clng(Request("selUpdDateDayFrom"))
			apstrUpdDateFromDate     = right("0000" & apintSelUpdDateYearFrom,4) & "/" & right("00" & apintSelUpdDateMonthFrom,2) & "/" & right("00" & apintSelUpdDateDayFrom,2) & " 00:00:00"
		else
			apintSelUpdDateYearFrom  = ""
			apintSelUpdDateMonthFrom = ""
			apintSelUpdDateDayFrom   = ""
			apstrUpdDateFromDate     = ""
		end if
		if Trim(Request("selUpdDateYearTo")) <> "" then
			apintSelUpdDateYearTo    = Clng(Request("selUpdDateYearTo"))
			apintSelUpdDateMonthTo   = Clng(Request("selUpdDateMonthTo"))
			apintSelUpdDateDayTo     = Clng(Request("selUpdDateDayTo"))
			apstrUpdDateToDate       = right("0000" & apintSelUpdDateYearTo,4) & "/" & right("00" & apintSelUpdDateMonthTo,2) & "/" & right("00" & apintSelUpdDateDayTo,2) & " 99:99:99"
		else
			apintSelUpdDateYearTo    = ""
			apintSelUpdDateMonthTo   = ""
			apintSelUpdDateDayTo     = ""
			apstrUpdDateToDate       = ""
		end if
	else
		apintSelUpdDateYearFrom  = ""
		apintSelUpdDateMonthFrom = ""
		apintSelUpdDateDayFrom   = ""
		apstrUpdDateFromDate     = ""
		apintSelUpdDateYearTo    = ""
		apintSelUpdDateMonthTo   = ""
		apintSelUpdDateDayTo     = ""
		apstrUpdDateToDate       = ""
	end if
	
	if Request("hidKoushinCnt")="" then	'画面ﾚｺｰﾄﾞ件数
		apintKoushinCnt = 0	
	else
		apintKoushinCnt = Clng(Request("hidKoushinCnt"))
	end if	
	apintRcdNum = Request("hidRcdNumber")	'ﾚｺｰﾄﾞ番号
	if Request("hidKensakuHoukou")="" then
		apintKensakuHoukou = 0	
	else
		apintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	apstrUserId = Session("LogonID")		'ﾕｰｻﾞID
	
	if Trim(request("hidSessionID")) <> "" then
		apstrSessionId = request("hidSessionID")
	else
		apstrSessionId = left(session.SessionID,18)
	end if
	
	apUpdCheckTime = Request("hidUpdCheckTime")
	if Trim(Request("hidChkCount")) <> "" then
		apintChkCount = Request("hidChkCount")
	else
		apintChkCount = 0
	end if

    '管理者ﾛｸﾞｲﾝ時のみ「再取込可能削除」を表示
    apblnIsDispChkDelReImport = false
	if Trim(CStr(Session("ComType"))) = CON_ASPIT Then  
        apblnIsDispChkDelReImport = true
    end if

	apConfirmError = false
End sub

Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData() 
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
	
	afGetData = false
	
	on error resume next
	
	xStr = "SELECT " & apstrMainTable & ".企業CD, 企業略称, " & apstrMainTable & ".店舗CD, 店舗名称, " & apstrMainTable & ".売上日, " & apstrMainTable & ".総売上, " & apstrMainTable & ".純売上, isnull(WAK_履歴F.新売上日,''),isnull(WAK_履歴F.処理ﾌﾗｸﾞ,0)"
    xStr = xStr & " ,CASE WHEN A_日報事前入力F.企業CD IS NULL THEN '' ELSE '有' END"
	xStr = xStr & " FROM " & apstrMainTable & " WITH(NOLOCK)"
	xStr = xStr & " LEFT JOIN M_企業 WITH(NOLOCK) ON M_企業.企業CD = " & apstrMainTable & ".企業CD"
	xStr = xStr & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD = " & apstrMainTable & ".企業CD AND M_店舗.店舗CD = " & apstrMainTable & ".店舗CD"
    xStr = xStr & " LEFT JOIN A_日報事前入力F WITH(NOLOCK)"
    xStr = xStr & " ON A_日報事前入力F.企業CD = " & apstrMainTable & ".企業CD"
    xStr = xStr & " AND A_日報事前入力F.店舗CD = " & apstrMainTable & ".店舗CD"
    xStr = xStr & " AND A_日報事前入力F.売上日 = " & apstrMainTable & ".売上日"
	xStr = xStr & " LEFT JOIN (SELECT * FROM WAK_履歴F WITH(NOLOCK) WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "' AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "') AS WAK_履歴F"
	xStr = xStr & " ON WAK_履歴F.企業CD = " & apstrMainTable & ".企業CD AND WAK_履歴F.店舗CD = " & apstrMainTable & ".店舗CD AND WAK_履歴F.旧売上日 = " & apstrMainTable & ".売上日"
    xStr = xStr & " WHERE 1=1 " 
    if aplngSelKigyoCd<>"0" then
		xStr = xStr & " AND " & apstrMainTable & ".企業CD=" & aplngSelKigyoCd
    end if
    if apintSelTenpoCd<>"0" then
		xStr = xStr & " AND " & apstrMainTable & ".店舗CD=" & apintSelTenpoCd
    end if
    if apstrFromDate <> "" then
		xStr = xStr & " AND " & apstrMainTable & ".売上日 >= '" & apstrFromDate & "'"
    end if
    if apstrToDate <> "" then
		xStr = xStr & " AND " & apstrMainTable & ".売上日 <= '" & apstrToDate & "'"
    end if
    if apstrUpdDateFromDate <> "" then
		xStr = xStr & " AND " & apstrMainTable & ".更新日付 >= '" & apstrUpdDateFromDate & "'"
    end if
    if apstrUpdDateToDate <> "" then
		xStr = xStr & " AND " & apstrMainTable & ".更新日付 <= '" & apstrUpdDateToDate & "'"
    end if
    
    if Request("rdoJyoken")="1" then
		xStr = xStr & " ORDER BY " & apstrMainTable & ".企業CD," & apstrMainTable & ".店舗CD," & apstrMainTable & ".売上日"
    else
 		xStr = xStr & " ORDER BY " & apstrMainTable & ".売上日," & apstrMainTable & ".企業CD," & apstrMainTable & ".店舗CD"
   end if

    apblnResultFlg=cfMkSearchTbl(xStr,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,apintDataCnt,apstrTblData,true)

	select case apblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
		agintError = SQL_DATA_NONE
		exit function
	case SQL_NG
		agintError = SQL_NG			'エラー処理
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afGetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		exit function
	case else						
	end select

	afGetData = True
    
End Function

Function afUpdateWork_MenuKbn()
'************************************************************************
'*  関数名      : Function afUpdateWork_MenuKbn
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*          　  : Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
    Dim xSql

    Dim xResultCode
    Dim xResultCnt

    Dim xIdx

    Dim xArray_KigyoCd
    Dim xArray_TenpoCd
    Dim xArray_ShoriKbn
    Dim xArray_MenuKbn

    afUpdateWork_MenuKbn = False
    
    Call cfConnectDatabase

    xArray_KigyoCd = Split(Request("hidMeisai_KigyoCd"), ",")
    xArray_TenpoCd = Split(Request("hidMeisai_TenpoCd"), ",")
    xArray_ShoriKbn = Split(Request("hidMeisai_ShoriKbn"), ",")
    xArray_MenuKbn = Split(Request("hidMeisai_MenuKbn"), ",")

	'表示行数分繰り返し
	For xIdx = 0 To apintChkCount - 1

        '①処理内容：削除の場合は更新する必要なし
        If (xArray_ShoriKbn(xIdx) <> 2 AND xArray_ShoriKbn(xIdx) <> 3) Then

            '店舗CDが同じ場合は、同じ値で更新してやる必要あり
            If (Clng(xArray_MenuKbn(xIdx)) <> P_CON_MENU_KBN_TENPOSAME) Then
                'SQL文
                xSql = ""
                xSql = xSql & "UPDATE [WAK_履歴F] SET "
                xSql = xSql & "[ﾒﾆｭｰ設定区分] = " & xArray_MenuKbn(xIdx)

                xSql = xSql & " WHERE [SESSIONID] ='" & session.SessionID & "'"
                xSql = xSql & " AND [作成日時] = '" & apUpdCheckTime & "'"
                xSql = xSql & " AND [企業CD] = " & xArray_KigyoCd(xIdx)
                xSql = xSql & " AND [店舗CD] = " & xArray_TenpoCd(xIdx)

                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xResultCnt, "afUpdateWork_MenuKbn(meisai.asp)", SESSION("PROCID"), False)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
                        agintError = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Call cfCloseDatabase
                        Exit Function
                    Else
                        agintError = G_CON_RESULT_CODE_NG
                        Call cfCloseDatabase
                        Exit Function
                    End If
                End Select
            End If

        End If
    Next

    Call cfCloseDatabase

    afUpdateWork_MenuKbn = True
    
End Function



Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
Dim xIntIdx


  '明細画面用Javascript作成
  Call asCreateMeisaiJavascript()
	
		%>
  <br>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
    <table width="958px">
      <tr>
        <td class="cell_left" width="210px">
          <img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" class="img_button" id="btnPrevData" alt="前のデータ"
               onclick="if(afjChkUpdate()){asjMovePrevPage();}" style="visibility:<%= apBlnBackBtn %>">
        </td>
        <td class="cell_center">
          <table width="470px">
            <tr>
              <td class="cell_header cell_center" nowrap>
                件数：<%= apIntDataCnt %>件 (
				<select id="selPage" name="selPage" onchange="if(afjChkUpdate()){asjMoveSelPage(this.value);}else{asjSetPreData();}" onfocus="asjGetPreData(this.value)">
				<% For xIntIdx = 1 to (Clng(apIntDataCnt) + Clng(apintHyojiKensu)-1)\Clng(apintHyojiKensu)
				     If xIntIdx = Clng(apintRcdNum) / Clng(apintHyojiKensu) + 1 Then
			    %><option value="<%= xIntIdx %>" selected><%= xIntIdx %></option><%
				     Else
				%><option value="<%= xIntIdx %>"><%= xIntIdx %></option><%
				     End If
				   Next%>
				</select>
				/ <% = (apIntDataCnt + Clng(apintHyojiKensu) - 1) \ Clng(apintHyojiKensu) %>ページ）
              </td>
            </tr>
          </table>
        </td>
        <td class="cell_right" width="210px">
          <img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" class="img_button" id="btnNextData" alt="次のデータ"
               onclick="if(afjChkUpdate()){asjMoveNextPage();}" style="visibility:<%= apBlnNextBtn %>">
        </td>
      </tr>
    </table>
	<%
	'検索結果データ表示
	call asKekkaTbl
	%>
    <input type="hidden" id="selKensu" name="selKensu" value="<%=apintHyojiKensu%>">
    <input type="hidden" id="hidPhase" name="hidPhase">
    <input type="hidden" id="hidKensakuHoukou">
    <input type="hidden" id="hidSessionID" value="">
    <input type="hidden" id="hidRcdNumber" value="<%=apintRcdNum%>">
    <input type="hidden" id="hidPageChangeFlg" name="hidPageChangeFlg" value="<%= Request("hidPageChangeFlg") %>">
    <input type="hidden" id="rdoJyoken" name="rdoJyoken" value="<%= Request("rdoJyoken") %>">
    <input type="hidden" id="selYearFrom" value="<%=apintSelYearFrom%>">
    <input type="hidden" id="selMonthFrom" value="<%=apintSelMonthFrom%>">
    <input type="hidden" id="selDayFrom" value="<%=apintSelDayFrom%>">
    <input type="hidden" id="selYearTo" value="<%=apintSelYearTo%>">
    <input type="hidden" id="selMonthTo" value="<%=apintSelMonthTo%>">
    <input type="hidden" id="selDayTo" value="<%=apintSelDayTo%>">
    <input type="hidden" id="selUpdDateYearFrom" value="<%=apintSelUpdDateYearFrom%>">
    <input type="hidden" id="selUpdDateMonthFrom" value="<%=apintSelUpdDateMonthFrom%>">
    <input type="hidden" id="selUpdDateDayFrom" value="<%=apintSelUpdDateDayFrom%>">
    <input type="hidden" id="selUpdDateYearTo" value="<%=apintSelUpdDateYearTo%>">
    <input type="hidden" id="selUpdDateMonthTo" value="<%=apintSelUpdDateMonthTo%>">
    <input type="hidden" id="selUpdDateDayTo" value="<%=apintSelUpdDateDayTo%>">
    <input type="hidden" id="hidUpdCheckTime" value="<%=apUpdCheckTime%>">
	<input type="hidden" id="hidKoushinCnt" name="hidKoushinCnt" value="<%= Ubound(apstrTblData,2)%>">
	
    <input type="hidden" id="hidChkCount" name="hidChkCount" value="<%=apintChkCount%>">
    <input type="hidden" id="hidDefChkCount" name="hidDefChkCount" value="<%=apintDefChkCount%>">
    <input type="hidden" id="hidChkCountTemp" name="hidChkCountTemp">
    <input type="hidden" id="hidSelPagePreData" name="hidSelPagePreData">
    <input type="hidden" id="hidErrorCd" name="hidErrorCd" value="0">
    
    <br>
	</form>
  <script Language="JavaScript">
  <!--
$(function () {
var xMaxLoop
var xLoop
	xMaxLoop = <%= Ubound(apstrTblData,2)%>;
	if(xMaxLoop == ""){
		xMaxLoop = 0;
	}
	
	for(xLoop = 0; xLoop <= xMaxLoop; xLoop++)
    {
		//alert(xLoop);
		asSetActCol(xLoop);
		afGetYoubi();
    }
})
  -->
</script>
<%
end sub
%>
<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'*          　: Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
Dim xIntIdx
'--- 初期表示納品日
Dim xYear	'--- 年
Dim xMonth	'--- 月
Dim xDay	'--- 日


dim apintIndx 
dim apstrDisabled
dim xIdx
dim xNewYY
dim xNewMM
dim xNewDD
dim xNewDEL

	xYear	= Year(now)
	xMonth	= Month(now)
    xDay	= Day(now)
    
    apintDefChkCount = 0
 
	%>
    <table width="990px" id="tblMeisai" class="tbl_radius tbl_shadow tbl_border">
      <tr>
        <td class="cell_header cell_center" width="60px" nowrap>
          店舗CD
        </td>
        <td class="cell_header cell_center" width="240px" nowrap>
          店舗名称
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          売上日
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          総売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          純売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          日報事前<br>入力データ
        </td>
        <td class="cell_header cell_center" width="260px" nowrap>
          新売上日
        </td>
        <td class="cell_header cell_center" width="60px" nowrap>
          合算    
        </td>
        <td class="cell_header cell_center" width="60px" nowrap>
          削除
        </td>
          <% if (apblnIsDispChkDelReImport) then %>
            <td class="cell_header cell_center" width="60px" nowrap>
              削除<br><font size="1">(再取込可)</font>
            </td>
          <% end if %>
      </tr>
      
      <% xIntIdx = 0 
      
        Dim xMotoKigyoCd
        Dim xMathCheckFlg
        Dim xDellCheckFlg
        Dim xDellReimportCheckFlg
        
		xMotoKigyoCd = "0"
		
         For xIntIdx = 0 To Ubound(apstrTblData,2) 
         
			if (xIntIdx = 0) or (xMotoKigyoCd <> cstr(apstrTblData(0,xIntIdx))) then%>
				<tr>
                    <%if (apblnIsDispChkDelReImport) then%>
				        <td class="common_search_cell_header sub_cell_header2 cell_left" nowrap colspan="10">
                    <% else %>
				        <td class="common_search_cell_header sub_cell_header2 cell_left" nowrap colspan="9">
                    <% end if %>
				    <label id="txtKigyoCd<%= xIntIdx %>" >
				    <%= apstrTblData(0,xIntIdx) %>&nbsp;<%= apstrTblData(1,xIntIdx) %>
				    </label>
				  </td>
				</tr>
				
		<%	end if
         %>
      <div id="MeisaiDetai<%= xIntIdx %>">
      <tr>
        <td class="cell_field tbl_border cell_right" nowrap>
          <label id="txtTenpoCd<%= xIntIdx %>" >
          <%= apstrTblData(2,xIntIdx) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_left">
          <label id="txtTenpoNm<%= xIntIdx %>" >
          <%= apstrTblData(3,xIntIdx) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_center" nowrap>
          <label id="txtUriagebi<%= xIntIdx %>" >
          <a href="javascript:ajDateSet(frmMeisai.selYY<%=xIntIdx%>,frmMeisai.selMM<%=xIntIdx%>,frmMeisai.selDD<%=xIntIdx%>,'<% = apstrTblData(4,xIntIdx) %>',<%=xIntIdx%>);">
          <%= apstrTblData(4,xIntIdx) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_right" nowrap>
          <label id="txtSouUriage<%= xIntIdx %>" >
          <%= formatnumber(apstrTblData(5,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_right" nowrap>
          <label id="txtJyunUriage<%= xIntIdx %>" >
          <%= formatnumber(apstrTblData(6,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_center" nowrap>
          <label id="txtInputDataExistKubunOld<%cwStr(xIntIdx)%>" >
          <%cwStr(apstrTblData(9,xIntIdx))%>
          </label>
        </td>
        <%
        
	xNewYY	= left(apstrTblData(7,xIntIdx),4)
	xNewMM	= mid(apstrTblData(7,xIntIdx),6,2)
    xNewDD	= right(apstrTblData(7,xIntIdx),2)

    xMathCheckFlg = ""
    xDellCheckFlg = ""
    xDellReimportCheckFlg = ""
    select case Clng(apstrTblData(8,xIntIdx))
		case 1
			xMathCheckFlg = "checked"
			xDellCheckFlg = "disabled"
            xDellReimportCheckFlg = "disabled"
		case 2
			xMathCheckFlg = "disabled"
			xDellCheckFlg = "checked"
            xDellReimportCheckFlg = "disabled"
		case 3
			xMathCheckFlg = "disabled"
			xDellCheckFlg = "disabled"
            xDellReimportCheckFlg = "checked"
		case else			
	end select
		
	if isdate(apstrTblData(7,xIntIdx)) then
		'新売上日に日付が入っている時
		apintDefChkCount = Clng(apintDefChkCount) + 1
	else
		if Clng(apstrTblData(8,xIntIdx)) = 2 or _
            Clng(apstrTblData(8,xIntIdx)) = 3 then
			'削除または削除(再取込)にチェックが入っている時
			apintDefChkCount = Clng(apintDefChkCount) + 1
		end if
	end if
        %>
        <td class="cell_field tbl_border cell_left" nowrap>
			<span id="id_NewDate<%= xIntIdx %>">
				<% '--- 新売上日年 %>
				<select id="idSelYY<%= xIntIdx %>" name="selYY<%= xIntIdx %>" class="selNum4" onchange="afChgDate(<%= xIntIdx %>)">
					<% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, cfZeroFmt(cstr(xNewYY),4), 0, false) %>
				</select>
				年
				<% '--- 新売上日月 %>
				<select id="idSelMM<%= xIntIdx %>" name="selMM<%= xIntIdx %>" class="selNum2" onchange="afChgDate(<%= xIntIdx %>)">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(cstr(xNewMM),2), 0, false) %>
				</select>
				月
				<% '--- 新売上日日 %>
				<select id="idSelDD<%= xIntIdx %>" name="selDD<%= xIntIdx %>" class="selNum2" onchange="afChgDate(<%= xIntIdx %>)">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(cstr(xNewDD),2), 0, false) %>
				</select>
				日
				<span id="Youbi<%= xIntIdx %>"></span>&nbsp;
			      <img src="<%=G_CON_IMG_CALENDER%>" id="idNewUribi<%= xIntIdx %>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
			           onclick="asNewUribiCalClick(<%= xIntIdx %>);">
			</span>
        </td>
        <%
    
        %>
        <td class="cell_field tbl_border cell_center" nowrap>
          <label id="txtMath<%= xIntIdx %>" >
          <input type="checkbox" id="chkMath<%= xIntIdx %>" name="chkMath<%= xIntIdx %>"  style="height:15px;" <%=xMathCheckFlg%> onclick="chkMathClick(<%= xIntIdx %>)">
          </label>
        </td>
        <td class="cell_field tbl_border cell_center" nowrap>
          <label id="txtDel<%= xIntIdx %>" >
          <input type="checkbox" id="chkDel<%= xIntIdx %>" name="chkDel<%= xIntIdx %>"  style="height:15px;" <%=xDellCheckFlg%> onclick="chkDelClick(<%= xIntIdx %>)">
          </label>
        </td>  
        <% if (apblnIsDispChkDelReImport) then %>
            <td class="cell_field tbl_border cell_center" nowrap>
              <label id="txtDelReimport<%= xIntIdx %>" >
              <input type="checkbox" id="chkDelReimport<%= xIntIdx %>" name="chkDelReimport<%= xIntIdx %>"  style="height:15px;" <%=xDellReimportCheckFlg%> onclick="chkDelReimportClick(<%= xIntIdx %>)">
              </label>
            </td>        
        <% end if %>      
      </tr>
      <% xMotoKigyoCd = cstr(apstrTblData(0,xIntIdx))%>
      

		<input type="hidden" id="hidKigyoCd<%=xIntIdx%>" name="hidKigyoCd<%=xIntIdx%>" value=<% = apstrTblData(0,xIntIdx) %>>
		<input type="hidden" id="hidTenpoCd<%=xIntIdx%>" name="hidTenpoCd<%=xIntIdx%>" value=<% = apstrTblData(2,xIntIdx) %>>
		<input type="hidden" id="hidUriYmd<%=xIntIdx%>" name="hidUriYmd<%=xIntIdx%>" value=<% = apstrTblData(4,xIntIdx) %>>
		<input type="hidden" id="hidJyunUriage<%=xIntIdx%>" name="hidJyunUriage<%=xIntIdx%>" value=<% = apstrTblData(5,xIntIdx) %>>
		<input type="hidden" id="hidSouUriage<%=xIntIdx%>" name="hidSouUriage<%=xIntIdx%>" value=<% = apstrTblData(6,xIntIdx) %>>
      </div>
      <% Next %>
      <input type="hidden" id="hidActCol" name="hidActCol">
    </table>
	※売上日をクリックすると新売上日に売上日を設定します

<%	
end sub
Sub asSetPreNextBtnDisp()
'************************************************************************
'*  関数名　　: asSetPreNextBtnDisp() 
'*  機能概要　: 前へ/次へボタン表示制御
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
  '前へ/次へボタン初期化
  apBlnBackBtn = "hidden"
  apBlnNextBtn = "hidden"

  Select Case apblnResultFlg
  'ボタン表示なし
  Case BUTTON_NONE
    apBlnBackBtn = "hidden"
    apBlnNextBtn = "hidden"
    '最後のページのとき
    Case BUTTON_BACK
      apBlnBackBtn = "visible"
      apBlnNextBtn = "hidden"
    '途中のページのとき
    Case BUTTON_BOTH
      apBlnBackBtn = "visible"
      apBlnNextBtn = "visible"
    '最初のページのとき
    Case BUTTON_NEXT
      apBlnBackBtn = "hidden"
      apBlnNextBtn = "visible"
    End Select
End Sub


Function afGetConfirmData()
'************************************************************************
'*  関数名　　: Function afGetConfirmData() 
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
	Dim xStr
	Dim xCnt
	
	afGetConfirmData = false
	
	on error resume next
	if apMenuStrPhase = P_CON_EIGYOUBI_PHASE then
	'営業日確定
	
		xStr = " SELECT WAK_履歴F.企業CD, 企業略称, WAK_履歴F.店舗CD, 店舗名称 "
		xStr = xStr & " ,WAK_履歴F.旧売上日, WAK_履歴F.総売上, WAK_履歴F.売上額 AS 純売上 "
		xStr = xStr & " ,WAK_履歴F.新売上日,処理ﾌﾗｸﾞ "
		xStr = xStr & " ,ISNULL(SUM_WAK_履歴F.総売上,0) AS SUM_AK新総売上, ISNULL(SUM_WAK_履歴F.純売上,0) AS SUM_AK新純売上 "
		xStr = xStr & " ,A_日別売上F.総売上 AS A総売上 ,A_日別売上F.純売上 AS A純売上 "

		xStr = xStr & " ,IsNull(MNT_企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,IsNull(MNT_全企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)) AS MNT_ｻｰﾊﾞ優先ﾌﾗｸﾞ "
		xStr = xStr & " ,M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ AS 売上ﾃﾞｰﾀ取込_ﾒﾆｭｰ設定区分 "
		xStr = xStr & " ,M_企業修正.ﾒﾆｭｰ設定区分 as 企業修正_ﾒﾆｭｰ設定区分 "
	
		xStr = xStr & " ,CASE WHEN M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD IS NOT NULL AND 店舗設定.店舗CD IS NULL THEN 1 ELSE 0 END AS 全店準拠ﾌﾗｸﾞ "
		xStr = xStr & " ,全店設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ "
		xStr = xStr & " ,CASE WHEN 日報事前入力F_旧売上日.企業CD IS NULL THEN '' ELSE '有' END AS 旧売上日_事前入力データ存在区分ラベル"
		xStr = xStr & " ,ISNULL(M_企業修正.日報事前入力データ登録区分,1) AS 入力データ登録区分"
		xStr = xStr & " ,CASE WHEN 日報事前入力F_新売上日.合算済み区分 IS NULL THEN -1"
		xStr = xStr & "  ELSE 日報事前入力F_新売上日.合算済み区分 END AS 日報事前入力データ存在区分"
		xStr = xStr & " ,日報事前入力F_新売上日.総売上 AS 総売上_入力"
		xStr = xStr & " ,日報事前入力F_新売上日.純売上 AS 純売上_入力"
		xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
		xStr = xStr & " LEFT JOIN ( "
		xStr = xStr & " SELECT WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 AS 売上日 "
		xStr = xStr & " ,SUM(総売上) AS 総売上,SUM(売上額) AS 純売上 "
		xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
		xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
		xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
		xStr = xStr & " AND WAK_履歴F.新売上日<>'' "
		if apMenuStrPhase = P_CON_URIAGEBI_PHASE then
			xStr = xStr & " AND WAK_履歴F.旧売上日 <> WAK_履歴F.新売上日 "
		end if
		xStr = xStr & " AND 処理ﾌﾗｸﾞ=1 "
		xStr = xStr & " GROUP BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 "
		xStr = xStr & " ) SUM_WAK_履歴F "
		xStr = xStr & " ON WAK_履歴F.企業CD = SUM_WAK_履歴F.企業CD "
		xStr = xStr & " AND WAK_履歴F.店舗CD = SUM_WAK_履歴F.店舗CD "
		xStr = xStr & " AND WAK_履歴F.新売上日 = SUM_WAK_履歴F.売上日 "
	
		xStr = xStr & " LEFT JOIN M_企業 WITH(NOLOCK) ON M_企業.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD = WAK_履歴F.企業CD AND M_店舗.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " LEFT JOIN A_日別売上F WITH(NOLOCK) ON A_日別売上F.企業CD = WAK_履歴F.企業CD AND A_日別売上F.店舗CD = WAK_履歴F.店舗CD AND A_日別売上F.売上日 = WAK_履歴F.新売上日 "
		xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_旧売上日 WITH(NOLOCK)"
		xStr = xStr & " ON 日報事前入力F_旧売上日.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " AND 日報事前入力F_旧売上日.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " AND 日報事前入力F_旧売上日.売上日 = WAK_履歴F.旧売上日"
		xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_新売上日 WITH(NOLOCK)"
		xStr = xStr & " ON 日報事前入力F_新売上日.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " AND 日報事前入力F_新売上日.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " AND 日報事前入力F_新売上日.売上日 = WAK_履歴F.新売上日"
		xStr = xStr & "  LEFT JOIN( "
		xStr = xStr & "     SELECT "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.企業CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.店舗CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.POS種別 "
		xStr = xStr & "     FROM M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK)"
		xStr = xStr & "     UNION "
		xStr = xStr & "     SELECT "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "
		xStr = xStr & "     FROM "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
		xStr = xStr & "     ) WK_取込管理 "
		xStr = xStr & "     ON WK_取込管理.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND WK_取込管理.店舗CD = WAK_履歴F.店舗CD "

		xStr = xStr & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ AS MNT_全企業設定 WITH(NOLOCK)"
		xStr = xStr & "     ON	MNT_全企業設定.企業CD = 0 "
		xStr = xStr & "     AND	MNT_全企業設定.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN ( "
		xStr = xStr & "     SELECT  企業CD,POS種別,"
		xStr = xStr & "             MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ " 
		xStr = xStr & "     FROM MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ WITH(NOLOCK)"
		xStr = xStr & "     GROUP BY 企業CD,POS種別 "
		xStr = xStr & " ) AS MNT_企業設定 "		
        xStr = xStr & "     ON	MNT_企業設定.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "  AND MNT_企業設定.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN M_企業修正 WITH(NOLOCK)"
		xStr = xStr & "     ON	M_企業修正.企業CD = WAK_履歴F.企業CD "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK)"
        xStr = xStr & "     ON	M_売上ﾃﾞｰﾀ取込管理.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND	M_売上ﾃﾞｰﾀ取込管理.店舗CD = WAK_履歴F.店舗CD "
		xStr = xStr & "     AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
        xStr = xStr & "     ON	M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND	M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD = WAK_履歴F.店舗CD "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 全店設定 WITH(NOLOCK)"
        xStr = xStr & "     ON	全店設定.企業CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD "
		xStr = xStr & "     AND	全店設定.店舗CD = 0 "
		xStr = xStr & "     AND	全店設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 店舗設定 WITH(NOLOCK)"
        xStr = xStr & "     ON	店舗設定.企業CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD "
		xStr = xStr & "     AND	店舗設定.店舗CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD "
		xStr = xStr & "     AND	店舗設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "


		xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
		xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
		    
		if Request("rdoJyoken")="1" then
			xStr = xStr & " ORDER BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,WAK_履歴F.旧売上日 "
		else
 			xStr = xStr & " ORDER BY WAK_履歴F.旧売上日 ,WAK_履歴F.企業CD,WAK_履歴F.店舗CD"
		end if
	else
	'売上日更新
		xStr = " SELECT WAK_履歴F.企業CD, 企業略称, WAK_履歴F.店舗CD, 店舗名称 "
		xStr = xStr & " ,WAK_履歴F.旧売上日, WAK_履歴F.総売上, WAK_履歴F.売上額 AS 純売上 "
		xStr = xStr & " ,WAK_履歴F.新売上日,処理ﾌﾗｸﾞ "
		xStr = xStr & " ,WAK_履歴F2.総売上 AS WK2_総売上,WAK_履歴F2.純売上 AS WK2_純売上"
		xStr = xStr & " ,ISNULL(WAK_履歴F.ｴﾗｰﾌﾗｸﾞ,0),ISNULL(WAK_履歴F.ﾃﾞｰﾀ区分,1) "

		xStr = xStr & " ,IsNull(MNT_企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,IsNull(MNT_全企業設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ,0)) AS MNT_ｻｰﾊﾞ優先ﾌﾗｸﾞ "
		xStr = xStr & " ,M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ AS 売上ﾃﾞｰﾀ取込_ﾒﾆｭｰ設定区分 "
		xStr = xStr & " ,M_企業修正.ﾒﾆｭｰ設定区分 as 企業修正_ﾒﾆｭｰ設定区分 "

		xStr = xStr & " ,CASE WHEN M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD IS NOT NULL AND 店舗設定.店舗CD IS NULL THEN 1 ELSE 0 END AS 全店準拠ﾌﾗｸﾞ "
		xStr = xStr & " ,全店設定.ｻｰﾊﾞ優先ﾌﾗｸﾞ "
		xStr = xStr & " ,CASE WHEN 日報事前入力F_旧売上日.企業CD IS NULL THEN '' ELSE '有' END AS 旧売上日_事前入力データ存在区分ラベル"
		xStr = xStr & " ,ISNULL(M_企業修正.日報事前入力データ登録区分,1) AS 入力データ登録区分"
		xStr = xStr & " ,CASE WHEN 日報事前入力F_新売上日.合算済み区分 IS NULL THEN -1"
		xStr = xStr & "  ELSE 日報事前入力F_新売上日.合算済み区分 END AS 日報事前入力データ存在区分"
		xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
		xStr = xStr & " LEFT JOIN WAK_履歴F2 WITH(NOLOCK)"
		xStr = xStr & " ON WAK_履歴F.SESSIONID = WAK_履歴F2.SESSIONID "
		xStr = xStr & " AND WAK_履歴F.作成日時 = WAK_履歴F2.作成日時 "
		xStr = xStr & " AND WAK_履歴F.企業CD = WAK_履歴F2.企業CD "
		xStr = xStr & " AND WAK_履歴F.店舗CD = WAK_履歴F2.店舗CD "
		xStr = xStr & " AND WAK_履歴F.新売上日 = WAK_履歴F2.売上日 "
		xStr = xStr & " LEFT JOIN M_企業 WITH(NOLOCK) ON M_企業.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD = WAK_履歴F.企業CD AND M_店舗.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " LEFT JOIN A_日別売上F WITH(NOLOCK) ON A_日別売上F.企業CD = WAK_履歴F.企業CD AND A_日別売上F.店舗CD = WAK_履歴F.店舗CD AND A_日別売上F.売上日 = WAK_履歴F.新売上日 "
		xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_旧売上日 WITH(NOLOCK)"
		xStr = xStr & " ON 日報事前入力F_旧売上日.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " AND 日報事前入力F_旧売上日.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " AND 日報事前入力F_旧売上日.売上日 = WAK_履歴F.旧売上日"
		xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_新売上日 WITH(NOLOCK)"
		xStr = xStr & " ON 日報事前入力F_新売上日.企業CD = WAK_履歴F.企業CD"
		xStr = xStr & " AND 日報事前入力F_新売上日.店舗CD = WAK_履歴F.店舗CD"
		xStr = xStr & " AND 日報事前入力F_新売上日.売上日 = WAK_履歴F.新売上日"
		xStr = xStr & "  LEFT JOIN( "
		xStr = xStr & "     SELECT "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.企業CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.店舗CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理.POS種別 "
		xStr = xStr & "     FROM M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK)"
		xStr = xStr & "     UNION "
		xStr = xStr & "     SELECT "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD, "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "
		xStr = xStr & "     FROM "
		xStr = xStr & "         M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
		xStr = xStr & "     ) WK_取込管理 "
		xStr = xStr & "     ON WK_取込管理.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND WK_取込管理.店舗CD = WAK_履歴F.店舗CD "

		xStr = xStr & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ AS MNT_全企業設定 WITH(NOLOCK)"
		xStr = xStr & "     ON	MNT_全企業設定.企業CD = 0 "
		xStr = xStr & "     AND	MNT_全企業設定.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN ( "
		xStr = xStr & "     SELECT  企業CD,POS種別,"
		xStr = xStr & "             MAX(ｻｰﾊﾞ優先ﾌﾗｸﾞ) AS ｻｰﾊﾞ優先ﾌﾗｸﾞ " 
		xStr = xStr & "     FROM MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ WITH(NOLOCK)"
		xStr = xStr & "     GROUP BY 企業CD,POS種別 "
		xStr = xStr & " ) AS MNT_企業設定 "		
        xStr = xStr & "     ON	MNT_企業設定.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "  AND MNT_企業設定.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN M_企業修正 WITH(NOLOCK)"
		xStr = xStr & "     ON	M_企業修正.企業CD = WAK_履歴F.企業CD "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK)"
        xStr = xStr & "     ON	M_売上ﾃﾞｰﾀ取込管理.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND	M_売上ﾃﾞｰﾀ取込管理.店舗CD = WAK_履歴F.店舗CD "
		xStr = xStr & "     AND M_売上ﾃﾞｰﾀ取込管理.POS種別 = WK_取込管理.POS種別 "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
        xStr = xStr & "     ON	M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD = WAK_履歴F.企業CD "
		xStr = xStr & "     AND	M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD = WAK_履歴F.店舗CD "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 全店設定 WITH(NOLOCK)"
        xStr = xStr & "     ON	全店設定.企業CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD "
		xStr = xStr & "     AND	全店設定.店舗CD = 0 "
		xStr = xStr & "     AND	全店設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "

		xStr = xStr & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理 店舗設定 WITH(NOLOCK)"
        xStr = xStr & "     ON	店舗設定.企業CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD "
		xStr = xStr & "     AND	店舗設定.店舗CD = M_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD "
		xStr = xStr & "     AND	店舗設定.POS種別 = M_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 "

		xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
		xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
		    
		if Request("rdoJyoken")="1" then
			xStr = xStr & " ORDER BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,WAK_履歴F.旧売上日 "
		else
 			xStr = xStr & " ORDER BY WAK_履歴F.旧売上日 ,WAK_履歴F.企業CD,WAK_履歴F.店舗CD"
		end if
	end if

    Select Case cfMkArraySearchData(xStr,xCnt,apstrTblData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
		agintError = SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & " afGetConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		exit function
	case SQL_NG
		agintError = SQL_NG			'エラー処理
		exit function
	case else						
	end select

	afGetConfirmData = True
    
End Function

Function afEditConfirmData()
'************************************************************************
'*  関数名　　: Function afEditConfirmData() 
'*  機能概要　: 確認画面用データの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: ﾃﾞｰﾀ区分: 0 登録済、1 登録可(削除や売上日更新後のデータ時)、2 削除はさみの合算
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
	Dim xStr
	Dim xCnt
	Dim xIntIdx
	Dim xRecCnt	
	Dim xTemp()
	Dim xTemp2()
	Dim xTyohukuFlg
	Dim xKoushinSouuriage
	Dim xKoushinJyunuriage
	Dim xOldDateData
	Dim xIdx
	
	
	afEditConfirmData = false
	
	on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'確認画面金額表示用データクリア
	xStr = " UPDATE WAK_履歴F SET "
	xStr = xStr & " ｴﾗｰﾌﾗｸﾞ = NULL "
	xStr = xStr & " ,ﾃﾞｰﾀ区分 = NULL "
	xStr = xStr & " FROM WAK_履歴F "
	xStr = xStr & "	WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & "	AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
								 
	objConn.execute xStr, xRecCnt
		
	If err<>0 Then
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
		agintError = SQL_NG			'エラー処理
		call cfCloseDatabase
		Exit Function
	End If		
	
	'確認画面金額表示用データクリア
	xStr = " DELETE FROM WAK_履歴F2  "
	xStr = xStr & "	WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & "	AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
								 
	objConn.execute xStr, xRecCnt
		
	If err<>0 Then
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
		agintError = SQL_NG			'エラー処理
		call cfCloseDatabase
		Exit Function
	End If		
			
	xStr = " SELECT WAK_履歴F.企業CD, 企業略称, WAK_履歴F.店舗CD, 店舗名称 "
	xStr = xStr & " ,WAK_履歴F.旧売上日, WAK_履歴F.総売上, WAK_履歴F.売上額 AS 純売上 "
	xStr = xStr & " ,WAK_履歴F.新売上日,処理ﾌﾗｸﾞ "
	xStr = xStr & " ,ISNULL(SUM_WAK_履歴F.総売上,0) AS SUM_AK新総売上, ISNULL(SUM_WAK_履歴F.純売上,0) AS SUM_AK新純売上 "
	xStr = xStr & " ,A_日別売上F.総売上 AS A総売上 ,A_日別売上F.純売上 AS A純売上 "
	xStr = xStr & " ,CASE WHEN DELETE_DATA_TBL.企業CD IS NULL THEN 0 ELSE 1 END  AS 削除ﾌﾗｸﾞ "
	xStr = xStr & " ,CASE WHEN WAK_履歴F.旧売上日=GASSAN_SENTO_DATA.MIN_旧売上日 THEN 1 ELSE 0 END AS 合算先頭ﾌﾗｸﾞ "
	xStr = xStr & "  "
	xStr = xStr & " FROM WAK_履歴F "
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & " SELECT WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 AS 売上日 "
	xStr = xStr & " ,SUM(総売上) AS 総売上,SUM(売上額) AS 純売上 "
	xStr = xStr & " FROM WAK_履歴F "
	xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
	xStr = xStr & " AND WAK_履歴F.新売上日<>'' "
	if apMenuStrPhase = P_CON_URIAGEBI_PHASE then
		xStr = xStr & " AND WAK_履歴F.旧売上日 <> WAK_履歴F.新売上日 "
	end if
	xStr = xStr & " AND 処理ﾌﾗｸﾞ=1 "
	xStr = xStr & " GROUP BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 "
	xStr = xStr & " ) SUM_WAK_履歴F "
	xStr = xStr & " ON WAK_履歴F.企業CD = SUM_WAK_履歴F.企業CD "
	xStr = xStr & " AND WAK_履歴F.店舗CD = SUM_WAK_履歴F.店舗CD "
	xStr = xStr & " AND WAK_履歴F.新売上日 = SUM_WAK_履歴F.売上日 "
	
	xStr = xStr & " LEFT JOIN M_企業 ON M_企業.企業CD = WAK_履歴F.企業CD"
	xStr = xStr & " LEFT JOIN M_店舗 ON M_店舗.企業CD = WAK_履歴F.企業CD AND M_店舗.店舗CD = WAK_履歴F.店舗CD"
	xStr = xStr & " LEFT JOIN A_日別売上F ON A_日別売上F.企業CD = WAK_履歴F.企業CD AND A_日別売上F.店舗CD = WAK_履歴F.店舗CD AND A_日別売上F.売上日 = WAK_履歴F.新売上日 "

	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "  SELECT "
	xStr = xStr & "   WAK_履歴F.企業CD , WAK_履歴F.店舗CD , 旧売上日 , 新売上日 "
	xStr = xStr & " FROM WAK_履歴F  "
	xStr = xStr & " WHERE "
	xStr = xStr & " WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
	xStr = xStr & " AND WAK_履歴F.新売上日 <> ''  "
	xStr = xStr & " AND WAK_履歴F.処理ﾌﾗｸﾞ= 2 "
	xStr = xStr & " ) AS DELETE_DATA_TBL "
	xStr = xStr & " ON WAK_履歴F.企業CD = DELETE_DATA_TBL.企業CD "
	xStr = xStr & " AND WAK_履歴F.店舗CD = DELETE_DATA_TBL.店舗CD "
	xStr = xStr & " AND WAK_履歴F.新売上日 = DELETE_DATA_TBL.旧売上日 "
	xStr = xStr & " AND WAK_履歴F.旧売上日 < DELETE_DATA_TBL.旧売上日 "
	xStr = xStr & " AND WAK_履歴F.処理ﾌﾗｸﾞ = 1 "
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "    SELECT WAK_履歴F.企業CD, WAK_履歴F.店舗CD, MIN(旧売上日) AS MIN_旧売上日, 新売上日  "
	xStr = xStr & "     FROM WAK_履歴F  "
	xStr = xStr & "     WHERE "
	xStr = xStr & "       WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & "       AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
	xStr = xStr & "       AND WAK_履歴F.処理ﾌﾗｸﾞ = 1 "
	xStr = xStr & " 	GROUP BY  "
	xStr = xStr & "       WAK_履歴F.企業CD, WAK_履歴F.店舗CD, 新売上日  "
	xStr = xStr & " ) AS GASSAN_SENTO_DATA "
	xStr = xStr & "     ON WAK_履歴F.企業CD = GASSAN_SENTO_DATA.企業CD  "
	xStr = xStr & "     AND WAK_履歴F.店舗CD = GASSAN_SENTO_DATA.店舗CD  "
	xStr = xStr & "     AND WAK_履歴F.新売上日 = GASSAN_SENTO_DATA.新売上日  "
	xStr = xStr & "     AND WAK_履歴F.処理ﾌﾗｸﾞ = 1  "

	xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
        
    if Request("rdoJyoken")="1" then
		xStr = xStr & " ORDER BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,WAK_履歴F.旧売上日 "
    else
 		xStr = xStr & " ORDER BY WAK_履歴F.旧売上日 ,WAK_履歴F.企業CD,WAK_履歴F.店舗CD"
    end if
    
    Select Case cfMkArraySearchData(xStr,xCnt,apstrTblData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
		agintError = SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & " afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
		exit function
	case SQL_NG
		agintError = SQL_NG			'エラー処理
		exit function
	case else						
	end select

	for xIntIdx = 0 to Ubound(apstrTblData,2)
		if apstrTblData(7,xIntIdx) <> "" then
			select case Clng(apstrTblData(8,xIntIdx))
				case 1
				'◆◆◆◆【処理ﾌﾗｸﾞ：合算】◆◆◆◆
					if Clng(apstrTblData(14,xIntIdx)) = 1 then
					'新売上日毎一番古い旧売上日のデータのみ更新対象
					
						if Clng(apstrTblData(13,xIntIdx)) = 0 then							
							
							'							
							'新売上日データ存在チェック
							xStr = " SELECT WAK_履歴F.総売上,WAK_履歴F.売上額,旧売上日,ISNULL(A_日別売上F.総売上,0) AS A総売上,ISNULL(A_日別売上F.純売上,0) AS A純売上 FROM WAK_履歴F "
							xStr = xStr & " LEFT JOIN A_日別売上F ON A_日別売上F.企業CD = WAK_履歴F.企業CD AND A_日別売上F.店舗CD = WAK_履歴F.店舗CD AND A_日別売上F.売上日 = WAK_履歴F.新売上日 "
							xStr = xStr & "		WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "		AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "		AND WAK_履歴F.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "		AND WAK_履歴F.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & "     AND WAK_履歴F.新売上日 = '" & apstrTblData(7,xIntIdx) & "'"
							xStr = xStr & "     AND WAK_履歴F.処理ﾌﾗｸﾞ = 1"
							xStr = xStr & "  ORDER BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,旧売上日"

							Select Case cfMkArraySearchData(xStr,xCnt,xTemp2,false)
								Case SQL_NG
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									exit function			
								Case SQL_SUCCESS		
							end select
							
							for xIdx = 0 to ubound(xTemp2,2)
								xOldDateData = false
								'旧売上日ﾃﾞｰﾀ
								xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
								xStr = xStr & " 	FROM WAK_履歴F2  "
								xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
								xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
								xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
								xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
								xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & xTemp2(2,xIdx) & "'"
					
								Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
									Case SQL_NG
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										exit function
									Case SQL_DATA_NONE							
										xKoushinSouuriage = xTemp2(0,xIdx)
										xKoushinJyunuriage = xTemp2(1,xIdx)
									Case SQL_SUCCESS			
										xOldDateData = true
										xKoushinSouuriage = xTemp(0,0)
										xKoushinJyunuriage = xTemp(1,0)
										
								end select
								
								if xIdx = 0 then
								'ﾃﾞｰﾀの存在チェックは一度のみ
									'新売上日データ存在チェック
									xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
									xStr = xStr & " 	FROM WAK_履歴F2  "
									xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
									xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
									xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
									xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
									xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
					
									Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
										Case SQL_NG
											agintError = SQL_NG			'エラー処理
											call cfCloseDatabase
											exit function
										Case SQL_DATA_NONE
											'登録処理
											xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
											xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
											xStr = xStr & " 	,'" & apstrTblData(7,xIntIdx) & "'"
											if apstrTblData(7,xIntIdx) <> xTemp2(2,xIdx) then
												xStr = xStr & " 	," & ccur(xTemp2(3,xIdx)) + xKoushinSouuriage & "," & ccur(xTemp2(4,xIdx)) + xKoushinJyunuriage & ",0,0) "
											else
												xStr = xStr & " 	," & xKoushinSouuriage & "," & xKoushinJyunuriage & ",0,0) "
											end if
		
											objConn.execute xStr, xRecCnt					
											If err<>0 Then
												Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
												agintError = SQL_NG			'エラー処理
												call cfCloseDatabase
												Exit Function
											End If	
										Case SQL_SUCCESS
											'更新処理
											xStr = " UPDATE WAK_履歴F2 SET "
											xStr = xStr & "  総売上 = 総売上 + " & xKoushinSouuriage
											xStr = xStr & " ,純売上 = 純売上 + " & xKoushinJyunuriage
											xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
											xStr = xStr & " ,ﾃﾞｰﾀ区分 = 0 "
											xStr = xStr & " 	FROM WAK_履歴F2  "
											xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
											xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
											xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
											xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
											xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"

											objConn.execute xStr, xRecCnt					
											If err<>0 Then
												Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
												agintError = SQL_NG			'エラー処理
												call cfCloseDatabase
												Exit Function
											End If	
									end select
								else
								'二回目以降は、新売上日のデータは作成されているので、アップデートを行う
									'更新処理
									xStr = " UPDATE WAK_履歴F2 SET "
									xStr = xStr & "  総売上 = 総売上 + " & xKoushinSouuriage
									xStr = xStr & " ,純売上 = 純売上 + " & xKoushinJyunuriage
									xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
									xStr = xStr & " ,ﾃﾞｰﾀ区分 = 0 "
									xStr = xStr & " 	FROM WAK_履歴F2  "
									xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
									xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
									xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
									xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
									xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
											
									objConn.execute xStr, xRecCnt					
									If err<>0 Then
										Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										Exit Function
									End If	
								end	if

								if apstrTblData(7,xIntIdx) <> xTemp2(2,xIdx) then
								'新売上日<>旧売上日
									if xOldDateData then
										'新売上日のデータクリア
										xStr = " UPDATE WAK_履歴F2 SET "
										xStr = xStr & "  総売上 = 0"
										xStr = xStr & " ,純売上 = 0"
										xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
										xStr = xStr & " ,ﾃﾞｰﾀ区分 = 1 "
										xStr = xStr & " 	FROM WAK_履歴F2  "
										xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
										xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
										xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
										xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
										xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & xTemp2(2,xIdx) & "'"
											
										objConn.execute xStr, xRecCnt					
										If err<>0 Then
											Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
											agintError = SQL_NG			'エラー処理
											call cfCloseDatabase
											Exit Function
										End If	
									else						
										'WAK_履歴F2 登録
										xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
										xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
										xStr = xStr & " 	,'" & xTemp2(2,xIdx) & "'"
										xStr = xStr & " 	,0,0,0,1) "
											
										objConn.execute xStr, xRecCnt					
										If err<>0 Then
											Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
											agintError = SQL_NG			'エラー処理
											call cfCloseDatabase
											Exit Function
										End If	
									end if
								end if
																
							next
														
						else
						'削除はさみの合算						

							xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
							xStr = xStr & " 	FROM WAK_履歴F2  "
							xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
					
							Select Case cfMkArraySearchData(xStr,xCnt,xTemp2,false)
								Case SQL_NG
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									exit function			
								Case SQL_SUCCESS	
									for xIdx = 0 to ubound(xTemp2,2)
							
										'旧売上日ﾃﾞｰﾀ
										xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
										xStr = xStr & " 	FROM WAK_履歴F2  "
										xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
										xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
										xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
										xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
										xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & xTemp2(2,xIdx) & "'"
					
										Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
											Case SQL_NG
												agintError = SQL_NG			'エラー処理
												call cfCloseDatabase
												exit function
											Case SQL_DATA_NONE												
												'WAK_履歴F2 登録
												xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
												xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
												xStr = xStr & " 	,'" & xTemp2(2,xIdx) & "'"
												xStr = xStr & " 	,0,0,0,2) "
												objConn.execute xStr, xRecCnt					
												If err<>0 Then
													Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
													agintError = SQL_NG			'エラー処理
													call cfCloseDatabase
													Exit Function
												End If	
											Case SQL_SUCCESS										
												'新売上日のデータクリア
												xStr = " UPDATE WAK_履歴F2 SET "
												xStr = xStr & "  総売上 = 0"
												xStr = xStr & " ,純売上 = 0"
												xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
												xStr = xStr & " ,ﾃﾞｰﾀ区分 = 2 "
												xStr = xStr & " 	FROM WAK_履歴F2  "
												xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
												xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
												xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
												xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
												xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & xTemp2(2,xIdx) & "'"
													
												objConn.execute xStr, xRecCnt					
												If err<>0 Then
													Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
													agintError = SQL_NG			'エラー処理
													call cfCloseDatabase
													Exit Function
												End If	
										end select
									next	
							end select

							'新売上日クリア
							xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
							xStr = xStr & " 	FROM WAK_履歴F2  "
							xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
					
							Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
								Case SQL_NG
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									exit function
								Case SQL_DATA_NONE
									'登録処理
									xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
									xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
									xStr = xStr & " 	,'" & apstrTblData(7,xIntIdx) & "'"
									xStr = xStr & " 	,0,0,0,1) "
								
									objConn.execute xStr, xRecCnt					
									If err<>0 Then
										Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										Exit Function
									End If	
								Case SQL_SUCCESS
									'更新処理
									xStr = " UPDATE WAK_履歴F2 SET "
									xStr = xStr & "  総売上 = 0 "
									xStr = xStr & " ,純売上 = 0 "
									xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
									xStr = xStr & " ,ﾃﾞｰﾀ区分 = 1 "
									xStr = xStr & " 	FROM WAK_履歴F2  "
									xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
									xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
									xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
									xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
									xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
											
									objConn.execute xStr, xRecCnt					
									If err<>0 Then
										Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										Exit Function
									End If	
							end select
									
							'WAK_履歴F ﾃﾞｰﾀ区分等セット
							xStr = " UPDATE WAK_履歴F SET "
							xStr = xStr & " ｴﾗｰﾌﾗｸﾞ  = 0 "
							xStr = xStr & " ,ﾃﾞｰﾀ区分 = 2 "
							xStr = xStr & " FROM WAK_履歴F "
							xStr = xStr & "	WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "	AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "	AND WAK_履歴F.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "	AND WAK_履歴F.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & " AND WAK_履歴F.新売上日 = '" & apstrTblData(7,xIntIdx) & "'"
							xStr = xStr & " AND WAK_履歴F.処理ﾌﾗｸﾞ = 1 "
										 
							objConn.execute xStr, xRecCnt
					
							If err<>0 Then
								Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
								agintError = SQL_NG			'エラー処理
								call cfCloseDatabase
								Exit Function
							End If
						end if
					end if
				case 2
				'◆◆◆◆【処理ﾌﾗｸﾞ：削除】◆◆◆◆
				
					'WAK_履歴F2データ存在チェック
					xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
					xStr = xStr & " 	FROM WAK_履歴F2  "
					xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
					xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
					xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
					xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
					xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(4,xIntIdx) & "'"
					
					Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
						Case SQL_NG
							agintError = SQL_NG			'エラー処理
							call cfCloseDatabase
							exit function
						Case SQL_DATA_NONE				
							'WAK_履歴F2 登録
							xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
							xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
							xStr = xStr & " 	,'" & apstrTblData(4,xIntIdx) & "'"
							xStr = xStr & " 	,0,0,0,1) "

							objConn.execute xStr, xRecCnt					
							If err<>0 Then
								Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
								agintError = SQL_NG			'エラー処理
								call cfCloseDatabase
								Exit Function
							End If	
						Case SQL_SUCCESS	
							'旧売上日のデータクリア
							xStr = " UPDATE WAK_履歴F2 SET "
							xStr = xStr & "  総売上 = 0"
							xStr = xStr & " ,純売上 = 0"
							xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
							xStr = xStr & " ,ﾃﾞｰﾀ区分 = 1 "
							xStr = xStr & " 	FROM WAK_履歴F2  "
							xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(4,xIntIdx) & "'"
								
							objConn.execute xStr, xRecCnt					
							If err<>0 Then
								Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
								agintError = SQL_NG			'エラー処理
								call cfCloseDatabase
								Exit Function
							End If	
					end select
				
				case else
				'◆◆◆◆【処理ﾌﾗｸﾞ：登録】◆◆◆◆

					xTyohukuFlg = false
					xOldDateData = false
					'新売上日データ存在チェック
					xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
					xStr = xStr & " 	FROM WAK_履歴F2  "
					xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
					xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
					xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
					xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
					xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(4,xIntIdx) & "'"
					
					Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
						Case SQL_NG
							agintError = SQL_NG			'エラー処理
							call cfCloseDatabase
							exit function
						Case SQL_DATA_NONE							
							xKoushinSouuriage = apstrTblData(5,xIntIdx)
							xKoushinJyunuriage = apstrTblData(6,xIntIdx)
						Case SQL_SUCCESS			
							xOldDateData = true
							xKoushinSouuriage = xTemp(0,0)
							xKoushinJyunuriage = xTemp(1,0)
					end select
					'新売上日データ存在チェック
					xStr = " SELECT 総売上,純売上,isnull(ﾃﾞｰﾀ区分,1)  "
					xStr = xStr & " 	FROM WAK_履歴F2  "
					xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
					xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
					xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
					xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
					xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
					
					Select Case cfMkArraySearchData(xStr,xCnt,xTemp,false)
						Case SQL_NG
							agintError = SQL_NG			'エラー処理
							call cfCloseDatabase
							exit function
						Case SQL_DATA_NONE
							if isnull(apstrTblData(11,xIntIdx)) then
								'登録処理
								xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
								xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
								xStr = xStr & " 	,'" & apstrTblData(7,xIntIdx) & "'"
								xStr = xStr & " 	," & xKoushinSouuriage & "," & xKoushinJyunuriage & ",0,0) "
								
								objConn.execute xStr, xRecCnt					
								If err<>0 Then
									Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									Exit Function
								End If	
							else
							'重複処理
								xTyohukuFlg = true
								'WAK_履歴F2
								xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
								xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
								xStr = xStr & " 	,'" & apstrTblData(7,xIntIdx) & "'"
								xStr = xStr & " 	," & apstrTblData(11,xIntIdx) & "," & apstrTblData(12,xIntIdx) & ",0,0) "
								
								objConn.execute xStr, xRecCnt					
								If err<>0 Then
									Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									Exit Function
								End If	
								
								'WAK_履歴F ｴﾗｰﾌﾗｸﾞ更新								
								xStr = " UPDATE WAK_履歴F SET "
								xStr = xStr & " ｴﾗｰﾌﾗｸﾞ  = 1 "
								xStr = xStr & " 	FROM WAK_履歴F  "
								xStr = xStr & "		WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
								xStr = xStr & "		AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
								xStr = xStr & "		AND WAK_履歴F.企業CD = " & apstrTblData(0,xIntIdx)
								xStr = xStr & "		AND WAK_履歴F.店舗CD = " & apstrTblData(2,xIntIdx)
								xStr = xStr & "     AND WAK_履歴F.旧売上日 = '" & apstrTblData(4,xIntIdx) & "'"

								objConn.execute xStr, xRecCnt					
								If err<>0 Then
									Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
									agintError = SQL_NG			'エラー処理
									call cfCloseDatabase
									Exit Function
								End If	
								
							end if
						Case SQL_SUCCESS
							select case Clng(xTemp(2,0))	'ﾃﾞｰﾀ区分
								case 1
								'データ削除 or データ別日に移動しているので登録可能
									xStr = " UPDATE WAK_履歴F2 SET "
									xStr = xStr & "  総売上 = " & xKoushinSouuriage
									xStr = xStr & " ,純売上 = " & xKoushinJyunuriage
									xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
									xStr = xStr & " ,ﾃﾞｰﾀ区分 = 0 "
									xStr = xStr & " 	FROM WAK_履歴F2  "
									xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
									xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
									xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
									xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
									xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(7,xIntIdx) & "'"
									
									objConn.execute xStr, xRecCnt					
									If err<>0 Then
										Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										Exit Function
									End If	
								case 2
								'合算、削除はさみデータ
								
								case else
								'重複処理（登録済データ）
									xTyohukuFlg = true
									
									'WAK_履歴F ｴﾗｰﾌﾗｸﾞ更新
									xStr = " UPDATE WAK_履歴F SET "
									xStr = xStr & " ｴﾗｰﾌﾗｸﾞ  = 1 "
									xStr = xStr & " 	FROM WAK_履歴F  "
									xStr = xStr & "		WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
									xStr = xStr & "		AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
									xStr = xStr & "		AND WAK_履歴F.企業CD = " & apstrTblData(0,xIntIdx)
									xStr = xStr & "		AND WAK_履歴F.店舗CD = " & apstrTblData(2,xIntIdx)
									xStr = xStr & "     AND WAK_履歴F.旧売上日 = '" & apstrTblData(4,xIntIdx) & "'"
								
									objConn.execute xStr, xRecCnt					
									If err<>0 Then
										Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
										agintError = SQL_NG			'エラー処理
										call cfCloseDatabase
										Exit Function
									End If	
							end select							
					End Select
						
					'旧売上日データ更新
					if xTyohukuFlg = false then
						if xOldDateData then
							'旧売上日のデータクリア
							xStr = " UPDATE WAK_履歴F2 SET "
							xStr = xStr & "  総売上 = 0"
							xStr = xStr & " ,純売上 = 0"
							xStr = xStr & " ,ｴﾗｰﾌﾗｸﾞ  = 0 "
							xStr = xStr & " ,ﾃﾞｰﾀ区分 = 1 "
							xStr = xStr & " 	FROM WAK_履歴F2  "
							xStr = xStr & "		WHERE WAK_履歴F2.SESSIONID = '" & session.SessionID & "'"
							xStr = xStr & "		AND WAK_履歴F2.作成日時 = '" & apUpdCheckTime & "'"
							xStr = xStr & "		AND WAK_履歴F2.企業CD = " & apstrTblData(0,xIntIdx)
							xStr = xStr & "		AND WAK_履歴F2.店舗CD = " & apstrTblData(2,xIntIdx)
							xStr = xStr & "     AND WAK_履歴F2.売上日 = '" & apstrTblData(4,xIntIdx) & "'"
								
							objConn.execute xStr, xRecCnt					
							If err<>0 Then
								Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
								agintError = SQL_NG			'エラー処理
								call cfCloseDatabase
								Exit Function
							End If	
						else						
							'WAK_履歴F2 登録
							xStr = " INSERT INTO WAK_履歴F2 (SESSIONID,作成日時,企業CD,店舗CD,売上日,総売上,純売上,ｴﾗｰﾌﾗｸﾞ,ﾃﾞｰﾀ区分)  "
							xStr = xStr & " 	VALUES ( '" & session.SessionID & "','" & apUpdCheckTime & "'," & apstrTblData(0,xIntIdx) & "," & apstrTblData(2,xIntIdx)
							xStr = xStr & " 	,'" & apstrTblData(4,xIntIdx) & "'"
							xStr = xStr & " 	,0,0,0,1) "
								
							objConn.execute xStr, xRecCnt					
							If err<>0 Then
								Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afEditConfirmData(meisai.asp):" & err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
								agintError = SQL_NG			'エラー処理
								call cfCloseDatabase
								Exit Function
							End If	
						end if
					end if
												
			end select
		
		end if		
		
	next

	'データベース接続解除
	call cfCloseDatabase

	afEditConfirmData = True
    
End Function
Sub asConfirmDispHtml()
'************************************************************************
'*  関数名　　: asConfirmDispHtml() 
'*  機能概要　: 確認画面
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'*          　: Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'*            : Rev 18.9.6  No.18_034 売上データダウンロード項目追加の件②(s-853) by 八太
'************************************************************************
Dim xIntIdx
Dim xMotoKigyoCd
Dim xDispSyori
Dim xRecordCss
Dim xArrDataCheckTbl()	'更新可能判断チェックテーブル (x,0):対象売上日、(x,1):0(ﾃﾞｰﾀ無) or 1(ﾃﾞｰﾀ有)
Dim xIdx
Dim xArrDataCheckCount
Dim xDataIndex
Dim xMenuKbn
Dim xMotoTenpoCd
Dim xMeisaiCnt

Const xCOL_MNT_MENU_KBN = 13            'MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ.ｻｰﾊﾞ優先ﾌﾗｸﾞ
Const xCOL_DATA_TORIKOMI_MENU_KBN = 14  'M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ
Const xCOL_KIGYO_SHUSEI_MENU_KBN = 15   'M_企業修正.ﾒﾆｭｰ設定区分

Const xCOL_ZENTEN_JUNKYO_FLG = 16       '全店準拠ﾌﾗｸﾞ
Const xCOL_ZENTEN_MENU_KBN = 17         '全店設定のｻｰﾊﾞ優先ﾌﾗｸﾞ


  '明細画面用Javascript作成
  Call asCreateMeisaiJavascript()
  apintDefChkCount = 0
  xArrDataCheckCount = 0
%>
<br>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
<div class="forMessage" style="text-align:left;padding-bottom:5px">
   ※ローカル優先で取り込んだデータを営業日確定や売上日更新でサーバ優先で処理を行った場合、<br>
  　 ローカル優先で取り込んだデータに戻すことは出来ません。
</div>
    <table id="tblMeisai" class="tbl_radius tbl_shadow tbl_border">
      <tr>
        <td class="cell_header cell_center" nowrap>
          店舗CD
        </td>
        <td class="cell_header cell_center" width="200px" nowrap>
          店舗名称
        </td>
        <td class="cell_header cell_center" nowrap>
          売上日
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          総売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          純売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          日報事前<br>入力データ
        </td>
        <td class="cell_header cell_center" nowrap>
          新売上日
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          新総売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          新純売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          日報事前<br>入力データ(新)
        </td>
        <td class="cell_header cell_center" width="65px" nowrap>
          処理内容
        </td>
        <td class="cell_header cell_center" nowrap>
          チェック内容
        </td>
        <td class="cell_header cell_center" nowrap>
          メニュー設定区分
        </td>
      </tr>
      
      <% xIntIdx = 0 
      
        
		xMotoKigyoCd = "0"
        xMotoTenpoCd = 0
        xMeisaiCnt = 0

        For xIntIdx = 0 To Ubound(apstrTblData,2) 
         
		    if apstrTblData(7,xIntIdx) <> "" then
         
			    if (xIntIdx = 0) or (xMotoKigyoCd <> cstr(apstrTblData(0,xIntIdx))) then%>
				    <tr>
				      <td class="common_search_cell_header sub_cell_header2 cell_left" nowrap colspan="13">
				        <label id="txtKigyoCd<%= xIntIdx %>" >
				        <%= apstrTblData(0,xIntIdx) %>&nbsp;<%= apstrTblData(1,xIntIdx) %>
				        </label>
				      </td>
				    </tr>
		<%	
                end if
		
                Dim xShinSouuri
                Dim xShinJyunuri
                Dim chkComment
                Dim xTempMath

        
                chkComment = " "
                xRecordCss = "cell_field"
                xDataIndex = 0
                
                '処理結果の情報を取得する
                Call asGetShoriKekkaInfo(apstrTblData,P_CON_GAMEN_KUBUN_KAKUNIN,xIntIdx,xDispSyori,xShinSouuri,xShinJyunuri,chkComment)
                    
                If chkComment <> " " Then
                    apConfirmError = true
                    xRecordCss = "cell_field_error"
                End If

                'メニュー設定区分をセット(M_企業修正.ﾒﾆｭｰ設定区分)
                xMenuKbn = Clng(apstrTblData(xCOL_KIGYO_SHUSEI_MENU_KBN,xIntIdx))

                '「MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ.ｻｰﾊﾞ優先ﾌﾗｸﾞ=1」 
                If (Clng(apstrTblData(xCOL_MNT_MENU_KBN,xIntIdx)) = 1) Then
                    '『全店準拠』の場合は『全店設定』のｻｰﾊﾞ優先ﾌﾗｸﾞを初期値とする
                    If (apstrTblData(xCOL_ZENTEN_JUNKYO_FLG,xIntIdx) = 1)  Then
                        If Not IsNull(apstrTblData(xCOL_ZENTEN_MENU_KBN,xIntIdx)) Then
                            xMenuKbn = Clng(apstrTblData(xCOL_ZENTEN_MENU_KBN,xIntIdx))
                            If (xRecordCss <> "cell_field_error") Then
                                xRecordCss = "cell_field_green" '背景色：緑
                            End If
                        End If

                    Else
                        '「M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞがNull以外」の場合は『M_売上ﾃﾞｰﾀ取込管理.ｻｰﾊﾞ優先ﾌﾗｸﾞ』を初期値とする(それ以外の場合は、『M_企業修正.ﾒﾆｭｰ設定区分』を初期値)
                        If Not IsNull(apstrTblData(xCOL_DATA_TORIKOMI_MENU_KBN,xIntIdx)) Then
                            xMenuKbn = Clng(apstrTblData(xCOL_DATA_TORIKOMI_MENU_KBN,xIntIdx))
                            If (xRecordCss <> "cell_field_error") Then
                                xRecordCss = "cell_field_green" '背景色：緑
                            End If
                        End If
                    End If
                End If

         %>
          <tr>
            <td class="<%=xRecordCss%> tbl_border cell_right" nowrap>
              <label id="txtTenpoCd<%= xIntIdx %>" >
              <%= apstrTblData(2,xIntIdx) %>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_left">
              <label id="txtTenpoNm<%= xIntIdx %>" >
              <%= apstrTblData(3,xIntIdx) %>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_center" nowrap>
              <label id="txtUriagebi<%= xIntIdx %>" >
              <%= apstrTblData(4,xIntIdx) %>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_right" nowrap>
              <label id="txtSouUriage<%= xIntIdx %>" >
              <%= formatnumber(apstrTblData(5,xIntIdx),0,-1,0,-1) %>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_right" nowrap>
              <label id="txtJyunUriage<%= xIntIdx %>" >
              <%= formatnumber(apstrTblData(6,xIntIdx),0,-1,0,-1) %>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_center" nowrap>
              <label id="txtInputDataExistKubunOld<%cwStr(xIntIdx)%>" >
              <%cwStr(apstrTblData(18,xIntIdx))%>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_center" nowrap>
              <%if Clng(apstrTblData(8,xIntIdx)) = 2 or Clng(apstrTblData(8,xIntIdx)) = 3 then%>
				    ―
		      <%else%>
				    <%=apstrTblData(7,xIntIdx) %>
		      <%end if%>
            </td>
            <%
		
            %>
            <td class="<%=xRecordCss%> tbl_border cell_right" nowrap>
              <label id="txtMath<%= xIntIdx %>" >
			    <%=xShinSouuri%>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_right" nowrap>
              <label id="txtMath<%= xIntIdx %>" >
			    <%=xShinJyunuri%>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_center" nowrap>
              <label id="txtInputDataExistKubunNew<%cwStr(xIntIdx)%>" >
			  <%If cfTryCLng(apstrTblData(20,xIntIdx),-1) <> -1 Then%>
                    有
              <%End If%>
              </label>
            </td>  
            <td class="<%=xRecordCss%> tbl_border cell_center" nowrap>
              <label id="txtMath<%= xIntIdx %>" >
			    <%=xDispSyori%>
              </label>
            </td>
            <td class="<%=xRecordCss%> tbl_border cell_left" nowrap>
              <label id="txtDel<%= xIntIdx %>" >
			    <%=chkComment%>
              </label>
            </td>  
             <td class="<%=xRecordCss%> tbl_border cell_left" nowrap>
                <% If (xDispSyori <> "削除" AND xDispSyori <> "削除(再取込可)") Then
                    '店舗CDが同じ場合は、ラジオボタンを非表示にする
                    If (Clng(xMotoKigyoCd) = Clng(apstrTblData(0,xIntIdx)) And Clng(xMotoTenpoCd) = Clng(apstrTblData(2,xIntIdx))) then 
                        xMenuKbn = P_CON_MENU_KBN_TENPOSAME
                %>
                <%  Else  
                        xMotoTenpoCd =  Clng(apstrTblData(2,xIntIdx))
                %>
                        <div id="idMenuKbn<%= xMeisaiCnt %>">
                            <label for="lngMenuKbn<%= xMeisaiCnt %>_<% cwStr(P_CON_MENU_LOCAL) %>">
                                <input type="radio" name="lngMenuKbn<%= xMeisaiCnt %>" id="lngMenuKbn<%= xMeisaiCnt %>_<% cwStr(P_CON_MENU_LOCAL) %>" 
                                    value="<% cwStr(P_CON_MENU_LOCAL) %>" onclick="asSetMenuCd('<%= xMeisaiCnt %>');"
                                    <% cwStr(cfCompareToChecked(xMenuKbn, P_CON_MENU_LOCAL)) %>
                                    />ﾛｰｶﾙ優先
                            </label>
                            <label for="lngMenuKbn<%= xMeisaiCnt %>_<% cwStr(P_CON_MENU_SERVER) %>">
                                <input type="radio" name="lngMenuKbn<%= xMeisaiCnt %>" id="lngMenuKbn<%= xMeisaiCnt %>_<% cwStr(P_CON_MENU_SERVER) %>" 
                                    value="<% cwStr(P_CON_MENU_SERVER) %>" onclick="asSetMenuCd('<%= xMeisaiCnt %>');"
                                    <% cwStr(cfCompareToChecked(xMenuKbn, P_CON_MENU_SERVER) & cfCompareToChecked(xMenuKbn, P_CON_MENU_SERVER_DETAIL)) %>
                                    />ｻｰﾊﾞ優先
                            </label>
                        </div>
                <%  End If %>
            <%  End If %>

                <input type="hidden" id="hidMeisai_KigyoCd<%= xMeisaiCnt %>" value="<%=Clng(apstrTblData(0,xIntIdx))%>">
                <input type="hidden" id="hidMeisai_TenpoCd<%= xMeisaiCnt %>" value="<%=Clng(apstrTblData(2,xIntIdx))%>">
                <input type="hidden" id="hidMeisai_Uriagebi<%= xMeisaiCnt %>" value="<%=apstrTblData(4,xIntIdx)%>">
                <input type="hidden" id="hidMeisai_ShoriKbn<%= xMeisaiCnt %>" value="<%=Clng(apstrTblData(8,xIntIdx))%>">
                <input type="hidden" id="hidMeisai_MenuKbn<%= xMeisaiCnt %>" value="<%=xMenuKbn%>">

            </td>                

            </tr>
    <% 
            xMotoKigyoCd = cstr(apstrTblData(0,xIntIdx))
            xMeisaiCnt = xMeisaiCnt + 1
            
        end if
            
     Next %>
    </table>

<div  class="divKensakuFrame" style="width:600px;">
<label class="cell_field" style="width:10px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 通常
<label class="cell_field_error" style="width:10px;margin-left:30px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp エラーあり
<label class="cell_field_green" style="width:10px;margin-left:30px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 管理者による設定が行われている店舗

</div>
    <input type="hidden" id="selKensu" name="selKensu" value="<%=apintHyojiKensu%>">
    <input type="hidden" id="hidPhase" name="hidPhase">
    <input type="hidden" id="hidKensakuHoukou">
    <input type="hidden" id="hidSessionID" value="">
    <input type="hidden" id="hidSelKigyoCd" name="hidSelKigyoCd" value="<%=aplngSelKigyoCd%>">
    <input type="hidden" id="hidRcdNumber" value="<%=apintRcdNum%>">
    <input type="hidden" id="hidPageChangeFlg" name="hidPageChangeFlg" value="<%= Request("hidPageChangeFlg") %>">
    <input type="hidden" id="rdoJyoken" name="rdoJyoken" value="<%= Request("rdoJyoken") %>">
    <input type="hidden" id="selYearFrom" value="<%=apintSelYearFrom%>">
    <input type="hidden" id="selMonthFrom" value="<%=apintSelMonthFrom%>">
    <input type="hidden" id="selDayFrom" value="<%=apintSelDayFrom%>">
    <input type="hidden" id="selYearTo" value="<%=apintSelYearTo%>">
    <input type="hidden" id="selMonthTo" value="<%=apintSelMonthTo%>">
    <input type="hidden" id="selDayTo" value="<%=apintSelDayTo%>">
    <input type="hidden" id="selUpdDateYearFrom" value="<%=apintSelUpdDateYearFrom%>">
    <input type="hidden" id="selUpdDateMonthFrom" value="<%=apintSelUpdDateMonthFrom%>">
    <input type="hidden" id="selUpdDateDayFrom" value="<%=apintSelUpdDateDayFrom%>">
    <input type="hidden" id="selUpdDateYearTo" value="<%=apintSelUpdDateYearTo%>">
    <input type="hidden" id="selUpdDateMonthTo" value="<%=apintSelUpdDateMonthTo%>">
    <input type="hidden" id="selUpdDateDayTo" value="<%=apintSelUpdDateDayTo%>">
    <input type="hidden" id="hidUpdCheckTime" value="<%=apUpdCheckTime%>">
    <input type="hidden" id="hidChkCount" name="hidChkCount" value="<%=apintChkCount%>">
    <input type="hidden" id="hidDefChkCount" name="hidDefChkCount" value="0">
    <input type="hidden" id="hidKoushinCnt" name="hidKoushinCnt">
    <input type="hidden" id="hidErrorCd" name="hidErrorCd" value="0">
    <input type="hidden" id="hidConfirmError" name="hidConfirmError" value="<%=apConfirmError%>">
    
    </form>
    
<%
end sub

Function afGetKoushinData()
'************************************************************************
'*  関数名　　: Function afGetKoushinData() 
'*  機能概要　: 更新対象データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 18.1.19  No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
	Dim xStr
	Dim xCnt
	
	afGetKoushinData = false
	
	on error resume next
	
	xStr = " SELECT WAK_履歴F.企業CD, 企業略称, WAK_履歴F.店舗CD, 店舗名称 "
	xStr = xStr & " ,WAK_履歴F.旧売上日, WAK_履歴F.総売上, WAK_履歴F.売上額 AS 純売上 "
	xStr = xStr & " ,WAK_履歴F.新売上日,処理ﾌﾗｸﾞ "
	xStr = xStr & " ,ISNULL(SUM_WAK_履歴F.総売上,0) AS SUM_AK新総売上, ISNULL(SUM_WAK_履歴F.純売上,0) AS SUM_AK新純売上 "
	xStr = xStr & " ,ISNULL(A_日別売上F.総売上,0) AS A総売上 ,ISNULL(A_日別売上F.純売上,0) AS A純売上 "
	xStr = xStr & " ,JOINT_SYORI_JUDGMENT_FLG "
	xStr = xStr & " ,WAK_履歴F.ﾒﾆｭｰ設定区分 "
	xStr = xStr & " ,CASE WHEN 日報事前入力F_旧売上日.企業CD IS NULL THEN '' ELSE '有' END AS 旧売上日_事前入力データ存在区分ラベル"
	xStr = xStr & " ,ISNULL(M_企業修正.日報事前入力データ登録区分,1) AS 入力データ登録区分"
	xStr = xStr & " ,CASE WHEN 日報事前入力F_新売上日.合算済み区分 IS NULL THEN -1"
	xStr = xStr & "  ELSE 日報事前入力F_新売上日.合算済み区分 END AS 日報事前入力データ存在区分"
	xStr = xStr & " ,日報事前入力F_新売上日.総売上 AS 総売上_入力"
	xStr = xStr & " ,日報事前入力F_新売上日.純売上 AS 純売上_入力"
	xStr = xStr & " FROM ( "
	
	xStr = xStr & " SELECT WAK_履歴F.企業CD, "
	xStr = xStr & " WAK_履歴F.店舗CD, "
	xStr = xStr & " WAK_履歴F.旧売上日, "
	xStr = xStr & " WAK_履歴F.新売上日, "
	xStr = xStr & " WAK_履歴F.総売上, "
	xStr = xStr & " WAK_履歴F.売上額, "
	xStr = xStr & " WAK_履歴F.処理ﾌﾗｸﾞ, "
	xStr = xStr & " WAK_履歴F.ﾕｰｻﾞｰID, "
	xStr = xStr & " WAK_履歴F.更新日付, "
	xStr = xStr & " 1 AS JOINT_SYORI_JUDGMENT_FLG, "
	xStr = xStr & " WAK_履歴F.ﾒﾆｭｰ設定区分 "
	xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
	xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
	xStr = xStr & " AND 処理ﾌﾗｸﾞ<>1 "
	xStr = xStr & " UNION "
	xStr = xStr & "  "
	xStr = xStr & " SELECT WAK_履歴F.企業CD, "
	xStr = xStr & " WAK_履歴F.店舗CD, "
	xStr = xStr & " WAK_履歴F.旧売上日, "
	xStr = xStr & " WAK_履歴F.新売上日, "
	xStr = xStr & " WAK_履歴F.総売上, "
	xStr = xStr & " WAK_履歴F.売上額, "
	xStr = xStr & " WAK_履歴F.処理ﾌﾗｸﾞ, "
	xStr = xStr & " WAK_履歴F.ﾕｰｻﾞｰID, "
	xStr = xStr & " WAK_履歴F.更新日付, "
	xStr = xStr & " (CASE WHEN SYORI_JUDGMENT.新売上日 IS NULL THEN 0 ELSE 1 END) AS JOINT_SYORI_JUDGMENT_FLG, "
	xStr = xStr & " WAK_履歴F.ﾒﾆｭｰ設定区分 "

	xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & "    SELECT  "
	xStr = xStr & "    WAK_履歴F.企業CD, "
	xStr = xStr & "    WAK_履歴F.店舗CD, "
	xStr = xStr & "    MIN(旧売上日) AS MIN_旧売上日  , "
	xStr = xStr & "    新売上日 "
	xStr = xStr & "    FROM WAK_履歴F WITH(NOLOCK)"
	xStr = xStr & " WHERE  "
	xStr = xStr & "	   WAK_履歴F.SESSIONID = '" & session.SessionID & "' AND "
	xStr = xStr & "    WAK_履歴F.作成日時 = '" & apUpdCheckTime & "' AND"
	xStr = xStr & "    WAK_履歴F.新売上日<>''  AND "
	xStr = xStr & "    WAK_履歴F.処理ﾌﾗｸﾞ=1    "
	xStr = xStr & " GROUP BY  "
	xStr = xStr & "    WAK_履歴F.企業CD, "
	xStr = xStr & "    WAK_履歴F.店舗CD, "
	xStr = xStr & "    新売上日    "
	xStr = xStr & " ) AS SYORI_JUDGMENT "
	xStr = xStr & "    ON WAK_履歴F.企業CD = SYORI_JUDGMENT.企業CD  AND  "
	xStr = xStr & "    WAK_履歴F.店舗CD = SYORI_JUDGMENT.店舗CD  AND  "
	xStr = xStr & "    WAK_履歴F.旧売上日 = SYORI_JUDGMENT.MIN_旧売上日 AND "
	xStr = xStr & "    WAK_履歴F.新売上日 = SYORI_JUDGMENT.新売上日 "
	xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"        
	xStr = xStr & " AND 処理ﾌﾗｸﾞ=1 "
	xStr = xStr & " ) AS WAK_履歴F  "
	xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_旧売上日 WITH(NOLOCK)"
	xStr = xStr & " ON 日報事前入力F_旧売上日.企業CD = WAK_履歴F.企業CD"
	xStr = xStr & " AND 日報事前入力F_旧売上日.店舗CD = WAK_履歴F.店舗CD"
	xStr = xStr & " AND 日報事前入力F_旧売上日.売上日 = WAK_履歴F.旧売上日"
	xStr = xStr & " LEFT JOIN A_日報事前入力F AS 日報事前入力F_新売上日 WITH(NOLOCK)"
	xStr = xStr & " ON 日報事前入力F_新売上日.企業CD = WAK_履歴F.企業CD"
	xStr = xStr & " AND 日報事前入力F_新売上日.店舗CD = WAK_履歴F.店舗CD"
	xStr = xStr & " AND 日報事前入力F_新売上日.売上日 = WAK_履歴F.新売上日"	
	xStr = xStr & " LEFT JOIN M_企業修正 WITH(NOLOCK)"
	xStr = xStr & " ON M_企業修正.企業CD = WAK_履歴F.企業CD"
	xStr = xStr & " LEFT JOIN ( "
	xStr = xStr & " SELECT WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 AS 売上日 "
	xStr = xStr & " ,SUM(総売上) AS 総売上,SUM(売上額) AS 純売上 "
	xStr = xStr & " FROM WAK_履歴F WITH(NOLOCK)"
	xStr = xStr & " WHERE WAK_履歴F.SESSIONID = '" & session.SessionID & "'"
	xStr = xStr & " AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
	xStr = xStr & " AND WAK_履歴F.新売上日<>'' "
    if apMenuStrPhase = P_CON_URIAGEBI_PHASE then
	    xStr = xStr & " AND WAK_履歴F.旧売上日 <> WAK_履歴F.新売上日 "
    end if
	xStr = xStr & " GROUP BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,新売上日 "
	xStr = xStr & " ) SUM_WAK_履歴F "
	xStr = xStr & " ON WAK_履歴F.企業CD = SUM_WAK_履歴F.企業CD "
	xStr = xStr & " AND WAK_履歴F.店舗CD = SUM_WAK_履歴F.店舗CD "
	xStr = xStr & " AND WAK_履歴F.新売上日 = SUM_WAK_履歴F.売上日 "
	
	xStr = xStr & " LEFT JOIN M_企業 WITH(NOLOCK) ON M_企業.企業CD = WAK_履歴F.企業CD"
	xStr = xStr & " LEFT JOIN M_店舗 WITH(NOLOCK) ON M_店舗.企業CD = WAK_履歴F.企業CD AND M_店舗.店舗CD = WAK_履歴F.店舗CD"
	xStr = xStr & " LEFT JOIN A_日別売上F WITH(NOLOCK) ON A_日別売上F.企業CD = WAK_履歴F.企業CD AND A_日別売上F.店舗CD = WAK_履歴F.店舗CD AND A_日別売上F.売上日 = WAK_履歴F.新売上日 "

    if Request("rdoJyoken")="1" then
		xStr = xStr & " ORDER BY WAK_履歴F.企業CD,WAK_履歴F.店舗CD,WAK_履歴F.旧売上日 "
    else
 		xStr = xStr & " ORDER BY WAK_履歴F.旧売上日 ,WAK_履歴F.企業CD,WAK_履歴F.店舗CD"
    end if
    
    Select Case cfMkArraySearchData(xStr,xCnt,apstrTblData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
		agintError = SQL_DATA_NONE
		exit function
	case SQL_NG
		agintError = SQL_NG			'エラー処理		
		Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & " afGetKoushinData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		exit function
	case else						
	end select
    
	afGetKoushinData = True
    
End Function

Sub asKoushin()
'************************************************************************
'*  関数名　　: Sub asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*          　: Rev 17.6.8 No.17_006 売上日更新機能の完全削除対応(s-686) by ishikawa
'************************************************************************
Dim xCmd
Dim xIdx
Dim xProcedure
Dim xErrorTblIndex
Dim xErrorCd
Dim xBeforErrCd

	on error resume next

	'データベース接続
	call cfConnectDatabase
	
	apErrCnt=0
	
	for xIdx = 0 to ubound(apstrTblData,2)	
		
		'処理対象判断
		'登録時：新売上が空以外
		'合算時：新売上が空以外 かつ 合算処理対象(複数の同一新売上日がある場合は、旧売上日が古いもののみ処理対象)
		'削除時：削除ﾌﾗｸﾞが立っていること
		'削除時(再取込可) ：削除ﾌﾗｸﾞが立っていること
		if ((Clng(apstrTblData(8,xIdx))=0 and trim(apstrTblData(7,xIdx))<>"") _
		    or (Clng(apstrTblData(8,xIdx))=1 and trim(apstrTblData(7,xIdx))<>"" and Clng(apstrTblData(13,xIdx))=1) _
		     or (Clng(apstrTblData(8,xIdx))=2) _
              or (Clng(apstrTblData(8,xIdx))=3)) then
			
			'プロシージャ設定
			if Clng(apMenuStrPhase) = 0 then
            '営業日確定
				select case Clng(apstrTblData(8,xIdx))
					case 0
						xProcedure = "PZ_営業日確定_登録"
					case 1
						xProcedure = "PZ_営業日確定_合算"
					case 2
						xProcedure = "PZ_営業日確定_削除"
    				case 3
						xProcedure = "PZ_営業日確定_削除"
					case else
						xProcedure = " "
				end select
			else
            '売上日更新
				select case Clng(apstrTblData(8,xIdx))
					case 0
						xProcedure = "PZ_売上更新処理_登録"
					case 1
						xProcedure = "PZ_売上更新処理_合算"
					case 2
						xProcedure = "PZ_売上更新処理_削除"
					case 3
						xProcedure = "PZ_売上更新処理_削除"
					case else
						xProcedure = " "
				end select
			end if
			
			'オブジェクト生成
			Set xCmd = Server.CreateObject ("ADODB.Command")

			'ワーク作成
			With xCmd
			    'ｺﾈｸﾄ
			    Set .ActiveConnection = objConn
			    'TimeOut時間の設定
			    .CommandTimeout = SQL_TIMEOUT
			    'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
			    .CommandType = 4
			    'ｽﾄｱﾄﾞ名設定
			    .CommandText = xProcedure
			    'ﾊﾟﾗﾒｰﾀ設定
			    .Parameters.Append .CreateParameter("Return_Value",3,4)										'結果戻り値
			    .Parameters.Append .CreateParameter("numcKigyoCd",3,1,8,clng(apstrTblData(0,xIdx)))			'企業CD
			    .Parameters.Append .CreateParameter("numcTenpoCd",3,1,4,Clng(apstrTblData(2,xIdx)))			'店舗CD
			    .Parameters.Append .CreateParameter("strcOldYmd",200,1,10,apstrTblData(4,xIdx))				'旧売上日
			    .Parameters.Append .CreateParameter("strcNewYmd",200,1,10,apstrTblData(7,xIdx))				'新売上日
			    .Parameters.Append .CreateParameter("strcUpdCheckTime",200,1,19,apUpdCheckTime)				'他ユーザ更新時間

			    .Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)							'ﾕｰｻﾞｰID
			    .Parameters.Append .CreateParameter("TimeStump",200,1,19,"*" & left(session.SessionID,18))	'更新日付
			    .Parameters.Append .CreateParameter("WkSessionId",200,1,20,session.SessionID)			    'WKセッションID
  
                '処理対象:削除以外は引数追加（メニュー設定区分）
                If (Clng(apstrTblData(8,xIdx)) <> 2 AND Clng(apstrTblData(8,xIdx)) <> 3) Then
			        .Parameters.Append .CreateParameter("numcMenuKbn",3,1,1,clng(apstrTblData(14,xIdx)))		'メニュー設定区分
                End If


			    Err.number = 0
				
				'トランザクション開始
				objconn.BeginTrans
				
			    '実行
			    .Execute

			    If Err.number <> 0 or .Parameters("Return_Value").value <> 0 Then 
				'エラー時
					if (isnull(.Parameters("Return_Value").value) or .Parameters("Return_Value").value = "" or Err.number <> 0) then
						if Err.number = -2147217871 then
							'時間切れ
							xErrorCd = 98
						else
							xErrorCd = 99
						end if
					else
						xErrorCd = .Parameters("Return_Value").value	'エラー内容
					end if
					
					call asOutPutErrorDetailTbl(xErrorCd,xIdx)					
					
					'ロールバック
					objConn.RollbackTrans
					
					if xErrorCd = 3 then
						'WAK_履歴F 該当行削除
						if afDelRowWkData(xErrorCd,apstrTblData(0,xIdx),apstrTblData(2,xIdx),apstrTblData(4,xIdx),apstrTblData(7,xIdx)) then							
						end if
					end if					
					
				else
				'正常時
					'WAK_履歴F 該当行削除
					if afDelRowWkData(0,apstrTblData(0,xIdx),apstrTblData(2,xIdx),apstrTblData(4,xIdx),apstrTblData(7,xIdx)) then
					'正常
						'コミット
						objConn.CommitTrans
					else
					'エラー時
						call asOutPutErrorDetailTbl(99,xIdx)		
						'ロールバック
						objConn.RollbackTrans
					end if
			    End If	    		   

			End With
		
			'ｵﾌﾞｼﾞｪｸﾄ解放
			Set xCmd = Nothing
			
		end if
		
		'合算時で、旧売上日が一番古いものでエラーとなったときのその他、旧売上日のエラーを吐き出す処理
		if (Clng(apstrTblData(8,xIdx))=1 and Clng(apstrTblData(13,xIdx))=0) then
			if apErrCnt > 0 then
				for xErrorTblIndex = 0 to ubound(apArrErrDetailTbl,2)
					if Clng(apArrErrDetailTbl(0,xErrorTblIndex)) = Clng(apstrTblData(0,xIdx)) _
						and Clng(apArrErrDetailTbl(2,xErrorTblIndex)) = Clng(apstrTblData(2,xIdx)) _
						and cstr(apArrErrDetailTbl(7,xErrorTblIndex)) = cstr(apstrTblData(7,xIdx)) then
						xBeforErrCd = apArrErrDetailTbl(13,xErrorTblIndex)
						'エラー表示配列設定
						call asOutPutErrorDetailTbl(xBeforErrCd,xIdx)
						exit for
					end if
				next
			end if
		end if
	next

	'データベース接続解除
	call cfCloseDatabase
	
End sub

Sub asProcedureErrorDetailHtml()
'************************************************************************
'*  関数名　　: asProcedureErrorDetailHtml() 
'*  機能概要　: 確認画面
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*            : Rev 16.12.19 No.16_063 TECPOSでメニュー設定区分正常化対応 by 佐藤
'*            : Rev 18.1.19  No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
Dim xIntIdx
Dim xMotoKigyoCd
Dim xDispSyori
Dim xRecordCss	'エラー時のスタイルシート

%>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
	<table width=100%>
	<tr><td align=center valign=center>
		<strong><span class="forMessage">処理中にエラーが発生しました。（未更新データを表示）</span></strong>
	</td></tr></table>
    <table id="tblMeisai" class="tbl_radius tbl_shadow tbl_border">
      <tr>
        <td class="cell_header cell_center" width="60px" nowrap>
          店舗CD
        </td>
        <td class="cell_header cell_center" width="240px" nowrap>
          店舗名称
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          売上日
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          総売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          純売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          日報事前<br>入力データ
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          新売上日
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          新総売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          新純売上<br>(税抜)
        </td>
        <td class="cell_header cell_center" width="90px" nowrap>
          日報事前<br>入力データ(新)
        </td>
        <td class="cell_header cell_center" width="65px" nowrap>
          処理内容
        </td>
        <td class="cell_header cell_center" width="280px" nowrap>
          エラー内容
        </td>
      </tr>
      
      <% xIntIdx = 0 
      
        
		xMotoKigyoCd = "0"
		
         For xIntIdx = 0 To Ubound(apArrErrDetailTbl,2) 
         
		if apArrErrDetailTbl(7,xIntIdx) <> "" then
         
			if (xIntIdx = 0) or (xMotoKigyoCd <> cstr(apArrErrDetailTbl(0,xIntIdx))) then%>
				<tr>
				  <td class="common_search_cell_header sub_cell_header2 cell_left" nowrap colspan="12">
				    <label id="txtKigyoCd<%= xIntIdx %>" >
				    <%= apArrErrDetailTbl(0,xIntIdx) %>&nbsp;<%= apArrErrDetailTbl(1,xIntIdx) %>
				    </label>
				  </td>
				</tr>
				
		<%	end if
		
        Dim xShinSouuri
        Dim xShinJyunuri
        Dim chkComment
        Dim xTempMath
        
        chkComment = " "
		'エラー判定
        select case Clng(apArrErrDetailTbl(13,xIntIdx)) 
			case 1
				chkComment ="対象日の売上データが存在します<br>ご確認の上、再度実行して下さい"
				xRecordCss = "cell_field_error tbl_border"
			case 2
				chkComment ="他のユーザにより売上データが更新されています<br>ご確認の上、再度実行して下さい"
				xRecordCss = "cell_field_error tbl_border"
			case 3
				chkComment = MSG_ERR002
				xRecordCss = "cell_field_error tbl_border"
			case 98
				chkComment ="処理がタイムアウトになりました<br>時間をおいて再度実行して下さい"
				xRecordCss = "cell_field_error tbl_border"
			case 99
				chkComment ="不正なデータがあるため<br>更新できませんでした"
				xRecordCss = "cell_field_error tbl_border"
			case else
				xRecordCss = "cell_field tbl_border"
		end select
         %>
      <tr>
        <td class="<%=xRecordCss%> cell_right" nowrap>
          <label id="txtTenpoCd<%= xIntIdx %>" >
          <%= apArrErrDetailTbl(2,xIntIdx) %>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_left">
          <label id="txtTenpoNm<%= xIntIdx %>" >
          <%= apArrErrDetailTbl(3,xIntIdx) %>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_center" nowrap>
          <label id="txtUriagebi<%= xIntIdx %>" >
          <%= apArrErrDetailTbl(4,xIntIdx) %>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_right" nowrap>
          <label id="txtSouUriage<%= xIntIdx %>" >
          <%= formatnumber(apArrErrDetailTbl(5,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_right" nowrap>
          <label id="txtJyunUriage<%= xIntIdx %>" >
          <%= formatnumber(apArrErrDetailTbl(6,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_center" nowrap>
          <label id="txtInputDataExistKubunOld<%cwStr(xIntIdx)%>" >
          <%cwStr(apArrErrDetailTbl(14,xIntIdx))%>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_center" nowrap>
          <%if Clng(apArrErrDetailTbl(8,xIntIdx)) = 2 then%>
				―
		  <%else%>
				<%=apArrErrDetailTbl(7,xIntIdx) %>
		  <%end if%>
        </td>
        <%
        '処理結果の情報を取得する
        Call asGetShoriKekkaInfo(apArrErrDetailTbl,P_CON_GAMEN_KUBUN_KOUSHIN_ERROR,xIntIdx,xDispSyori,xShinSouuri,xShinJyunuri,chkComment)
        %>
        <td class="<%=xRecordCss%> cell_right" nowrap>
          <label id="txtMath<%= xIntIdx %>" >
			<%=xShinSouuri%>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_right" nowrap>
          <label id="txtMath<%= xIntIdx %>" >
			<%=xShinJyunuri%>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_center" nowrap>
          <label id="txtInputDataExistKubunNew<%cwStr(xIntIdx)%>" >
			  <%If cfTryCLng(apArrErrDetailTbl(16,xIntIdx),-1) <> -1 Then%>
                    有
              <%End If%>			
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_center" nowrap>
          <label id="txtMath<%= xIntIdx %>" >
			<%=xDispSyori%>
          </label>
        </td>
        <td class="<%=xRecordCss%> cell_left" nowrap>
          <label id="txtDel<%= xIntIdx %>" >
			<%=chkComment%>
          </label>
        </td>        
      </tr>
      <% xMotoKigyoCd = cstr(apArrErrDetailTbl(0,xIntIdx))%>
      <%end if%>
      <% Next %>
    </table>
    <input type="hidden" id="selKensu" name="selKensu" value="<%=apintHyojiKensu%>">
    <input type="hidden" id="hidPhase" name="hidPhase">
    <input type="hidden" id="hidSessionID" value="">
    <input type="hidden" id="hidSelKigyoCd" name="hidSelKigyoCd" value="<%=aplngSelKigyoCd%>">
    <input type="hidden" id="rdoJyoken" name="rdoJyoken" value="<%= Request("rdoJyoken") %>">
    <input type="hidden" id="selYearFrom" value="<%=apintSelYearFrom%>">
    <input type="hidden" id="selMonthFrom" value="<%=apintSelMonthFrom%>">
    <input type="hidden" id="selDayFrom" value="<%=apintSelDayFrom%>">
    <input type="hidden" id="selYearTo" value="<%=apintSelYearTo%>">
    <input type="hidden" id="selMonthTo" value="<%=apintSelMonthTo%>">
    <input type="hidden" id="selDayTo" value="<%=apintSelDayTo%>">
    <input type="hidden" id="selUpdDateYearFrom" value="<%=apintSelUpdDateYearFrom%>">
    <input type="hidden" id="selUpdDateMonthFrom" value="<%=apintSelUpdDateMonthFrom%>">
    <input type="hidden" id="selUpdDateDayFrom" value="<%=apintSelUpdDateDayFrom%>">
    <input type="hidden" id="selUpdDateYearTo" value="<%=apintSelUpdDateYearTo%>">
    <input type="hidden" id="selUpdDateMonthTo" value="<%=apintSelUpdDateMonthTo%>">
    <input type="hidden" id="selUpdDateDayTo" value="<%=apintSelUpdDateDayTo%>">
    <input type="hidden" id="hidUpdCheckTime" value="<%=apUpdCheckTime%>">
	<input type="hidden" id="hidKoushinCnt" name="hidKoushinCnt" value="<%= Ubound(apArrErrDetailTbl,2)%>">
    <input type="hidden" id="hidChkCount" name="hidChkCount" value="<%=apintChkCount%>">
    </form>
    
  <script Language="JavaScript">
  <!--
	$("#imgRtn").toggle(true);  
  -->
</script>
<%
end sub

Function afDelRowWkData(xErrCd,xKigyoCd,xTenpoCd,xOldUriBi,xNewUriBi)
'************************************************************************
'*  関数名　　: Function afDelRowWkData() 
'*  機能概要　: WAK_履歴F 該当行削除
'*  引数　　　: xErrCd 0:正常終了 1:重複エラー 2:他ユーザ更新 3:他ユーザ削除
'*            : xKigyoCd:企業,xTenpoCd:店舗,xOldUriBi:旧売上日,xNewUriBi:新売上日
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
	Dim xStr
	Dim xCnt
	Dim xData()
	Dim xIdx
	
	afDelRowWkData = false
	
	on error resume next
	
	select case xErrCd 
		case 0
		'正常終了時
			xStr = " DELETE FROM WAK_履歴F  "
			xStr = xStr & " WHERE WAK_履歴F.企業CD = " & xKigyoCd & " AND WAK_履歴F.店舗CD = " & xTenpoCd
			xStr = xStr & " AND WAK_履歴F.旧売上日 = '" & xOldUriBi & "'"
			xStr = xStr & " AND WAK_履歴F.SESSIONID = '" & session.SessionID & "' AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
			objConn.execute xStr, xCnt			    
			If err<>0 Then
				Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDelRowWkData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
				Exit Function
			End If
		case 3
		'他ユーザデータ削時除
			xStr = " SELECT WAK_履歴F.旧売上日 "
			xStr = xStr & " FROM WAK_履歴F "
			xStr = xStr & " LEFT JOIN A_日別売上F "
			xStr = xStr & " 	ON WAK_履歴F.企業CD = A_日別売上F.企業CD "
			xStr = xStr & " 	AND WAK_履歴F.店舗CD = A_日別売上F.店舗CD "
			xStr = xStr & " 	AND WAK_履歴F.旧売上日 = A_日別売上F.売上日 "
			xStr = xStr & " WHERE WAK_履歴F.企業CD = " & xKigyoCd & " AND WAK_履歴F.店舗CD = " & xTenpoCd
			xStr = xStr & " AND WAK_履歴F.新売上日 = '" & xNewUriBi & "'"
			xStr = xStr & " AND WAK_履歴F.SESSIONID = '" & session.SessionID & "' AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
			xStr = xStr & " AND A_日別売上F.企業CD IS NULL "	
			Select Case cfMkArraySearchData(xStr,xCnt,xData,false)
			case SQL_DATA_NONE,SQL_DATA_DEL 'データ無し処理
				afDelRowWkData = true
				exit function
			case SQL_NG
				Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDelRowWkData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
				exit function
			case else						
			end select
		
			for xIdx = 0 to ubound(xData,2)
				xStr = " DELETE FROM WAK_履歴F  "
				xStr = xStr & " WHERE WAK_履歴F.企業CD = " & xKigyoCd & " AND WAK_履歴F.店舗CD = " & xTenpoCd
				xStr = xStr & " AND WAK_履歴F.旧売上日 = '" & xData(0,xIdx) & "'"
				xStr = xStr & " AND WAK_履歴F.SESSIONID = '" & session.SessionID & "' AND WAK_履歴F.作成日時 = '" & apUpdCheckTime & "'"
				objConn.execute xStr, xCnt			    
				If err<>0 Then
					Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "afDelRowWkData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
					Exit Function
				End If
			next
	end select
	

	afDelRowWkData = True
    
End Function

Sub asOutPutErrorDetailTbl(byval xErrCd,byval xIdx)
'************************************************************************
'*  関数名　　: asOutPutErrorDetailTbl() 
'*  機能概要　: エラー内容格納
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'*          　: Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************
Dim xErrorStr
	
	'エラー表示配列設定
	redim preserve apArrErrDetailTbl(18,apErrCnt)
	apArrErrDetailTbl(0,apErrCnt)  = apstrTblData(0,xIdx)	'企業CD
	apArrErrDetailTbl(1,apErrCnt)  = apstrTblData(1,xIdx)	'企業略称
	apArrErrDetailTbl(2,apErrCnt)  = apstrTblData(2,xIdx)	'店舗CD
	apArrErrDetailTbl(3,apErrCnt)  = apstrTblData(3,xIdx)	'店舗名称
	apArrErrDetailTbl(4,apErrCnt)  = apstrTblData(4,xIdx)	'旧売上日
	apArrErrDetailTbl(5,apErrCnt)  = apstrTblData(5,xIdx)	'総売上
	apArrErrDetailTbl(6,apErrCnt)  = apstrTblData(6,xIdx)	'純売上
	apArrErrDetailTbl(7,apErrCnt)  = apstrTblData(7,xIdx)	'新売上日
	apArrErrDetailTbl(8,apErrCnt)  = apstrTblData(8,xIdx)	'処理ﾌﾗｸﾞ
	apArrErrDetailTbl(9,apErrCnt)  = apstrTblData(9,xIdx)	'SUM_AK新総売上
	apArrErrDetailTbl(10,apErrCnt) = apstrTblData(10,xIdx)	'SUM_AK新純売上
	apArrErrDetailTbl(11,apErrCnt) = apstrTblData(11,xIdx)	'A総売上
	apArrErrDetailTbl(12,apErrCnt) = apstrTblData(12,xIdx)	'A純売上
	apArrErrDetailTbl(13,apErrCnt) = xErrCd	                'エラー内容
	apArrErrDetailTbl(14,apErrCnt) = apstrTblData(15,xIdx)	'旧売上日_事前入力データ存在区分ラベル
	apArrErrDetailTbl(15,apErrCnt) = apstrTblData(16,xIdx)	'入力データ登録区分
    apArrErrDetailTbl(16,apErrCnt) = apstrTblData(17,xIdx)	'日報事前入力データ存在区分
    apArrErrDetailTbl(17,apErrCnt) = apstrTblData(18,xIdx)	'総売上_入力
    apArrErrDetailTbl(18,apErrCnt) = apstrTblData(19,xIdx)	'純売上_入力
					
	apErrCnt=apErrCnt+1

	xErrorStr = "【企業CD:" & apstrTblData(0,xIdx) & " 店舗CD:" & apstrTblData(2,xIdx) & " 新売上日:" & apstrTblData(7,xIdx) & " 処理ﾌﾗｸﾞ:" & apstrTblData(8,xIdx) & "】"
	Call csOutputLogTxt(err.number, "【hidMenuPhase=" & apMenuStrPhase & "】" & "asOutPutErrorDetailTbl(meisai.asp):" & err.Description & ":" & xErrorStr, "Error",Session("PROCID"))

end sub

Sub asGetShoriKekkaInfo(ByVal vArray, ByVal vlngGamenKubun, ByVal vIdx, ByRef rstrShoriLabel, ByRef rcurNewSouUri, ByRef rcurNewJunUri, ByRef rstrErrorMessage)
'************************************************************************************
'*  関数名      : Sub asGetShoriKekkaInfo
'*  機能概要    : 処理結果の情報を取得する
'*  引数        : ByVal vArray           : (IN)配列
'*              : ByVal vlngGamenKubun   : (IN)表示する画面区分
'*              : ByVal vIdx             : (IN)インデックス
'*              : ByRef rstrShoriLabel   : (OUT)処理内容
'*              : ByRef rcurNewSouUri    : (OUT)新総売上
'*              : ByRef rcurNewJunUri    : (OUT)新純売上
'*              : ByRef rstrErrorMessage : (OUT)エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 18.1.19 No.17_084 売上日報、金種入力対応(s-812) by 吉村み
'************************************************************************************
    Dim xlngShoriFlg                   '処理ﾌﾗｸﾞ    
    Dim xcurOld_SouUri                 '旧売上日の総売上
    Dim xcurOld_JunUri                 '旧売上日の純売上    
    Dim xcurNew_SouUri                 '新売上日の総売上
    Dim xcurNew_JunUri                 '新売上日の純売上
    Dim xcurA_SouUri                   'A_日別売上Fの総売上
    Dim xcurA_JunUri                   'A_日別売上Fの純売上
    Dim xlngErrorFlg                   'ｴﾗｰﾌﾗｸﾞ
    Dim xlngDataKubun                  'ﾃﾞｰﾀ区分
    Dim xlngInputDataTourokuKubun      '入力データ登録区分
    Dim xlngInputDataExistKubun        '日報事前入力データ存在区分 
    Dim xcurInput_SouUri               '総売上_入力
    Dim xcurInput_JunUri               '純売上_入力

	'処理結果取得に必要な値をセット
	xlngShoriFlg = cfTryCLng(vArray(8,vIdx),0)
	xcurOld_SouUri = cfTryCCur(vArray(5,vIdx),0)
	xcurOld_JunUri = cfTryCCur(vArray(6,vIdx),0)
	xcurNew_SouUri = cfTryCCur(vArray(9,vIdx),0)
	xcurNew_JunUri = cfTryCCur(vArray(10,vIdx),0)

    '以下項目は呼び出し元の条件によって取得内容が変わるため、初期値をセット
    xcurA_SouUri = NULL
    xcurA_JunUri = NULL
    xlngErrorFlg = 0
    xlngDataKubun = 0
    xlngInputDataTourokuKubun = 1
    xlngInputDataExistKubun = -1
    xcurInput_SouUri = NULL
    xcurInput_JunUri = NULL
	
	If vlngGamenKubun = P_CON_GAMEN_KUBUN_KAKUNIN Then
		If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then
			'営業日確定の確認画面
			xcurA_SouUri = vArray(11,vIdx)
			xcurA_JunUri = vArray(12,vIdx)

			Select Case xlngShoriFlg
			Case 1,2,3
				'合算・削除時はエラーﾌﾗｸﾞ0
				xlngErrorFlg = 0
			Case Else
				'登録処理時に新売上日にデータが存在したらエラーとする
				xlngErrorFlg = cfIIF(IsNull(xcurA_SouUri),0,1)
			End Select			
			
            xlngDataKubun = 0
			xcurInput_SouUri = vArray(21,vIdx)
			xcurInput_JunUri = vArray(22,vIdx)
			xlngInputDataTourokuKubun = cfTryCLng(vArray(19,vIdx),1)
			xlngInputDataExistKubun = cfTryCLng(vArray(20,vIdx),0)
		Else
			'売上日更新の確認画面
			xcurA_SouUri = NULL
			xcurA_JunUri = NULL
			xlngErrorFlg = cfTryCLng(vArray(11,vIdx),0)
			xlngDataKubun = cfTryCLng(vArray(12,vIdx),0)
			xcurInput_SouUri = NULL
			xcurInput_JunUri = NULL
		End If
	Else 
		'更新後のエラー画面
		xcurA_SouUri = vArray(11,vIdx)
		xcurA_JunUri = vArray(12,vIdx)
		xlngErrorFlg = 0
		xlngDataKubun = 0
		xcurInput_SouUri = vArray(17,vIdx)
		xcurInput_JunUri = vArray(18,vIdx)
		xlngInputDataTourokuKubun = cfTryCLng(vArray(15,vIdx),1)
		xlngInputDataExistKubun = cfTryCLng(vArray(16,vIdx),0)
	End If

	Select Case xlngShoriFlg
	Case 1
		rstrShoriLabel = "合算"
		If vlngGamenKubun = P_CON_GAMEN_KUBUN_KAKUNIN Then
			'確認画面
			If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then
				'◎営業日確定の場合	
				'A_日別売上F がある場合は、合算
				rcurNewSouUri = xcurNew_SouUri + cfTryCCur(xcurA_SouUri,0)
				rcurNewJunUri = xcurNew_JunUri + cfTryCCur(xcurA_JunUri,0)
			Else
				'◎売上日更新の場合
				If xlngDataKubun = 2 Then
					'削除はさみ 
					rcurNewSouUri = "―"
					rcurNewJunUri = "―"
                    Exit Sub
				Else
					'削除はさみでなければワークで計算済みの新売上日情報をそのまま表示
					rcurNewSouUri = xcurNew_SouUri
					rcurNewJunUri = xcurNew_JunUri
				End If
			End If
		Else
			'更新後のエラー画面
			'A_日別売上F がある場合は、合算
			rcurNewSouUri = xcurNew_SouUri + cfTryCCur(xcurA_SouUri,0)
			rcurNewJunUri = xcurNew_JunUri + cfTryCCur(xcurA_JunUri,0)
		End If
	Case 2
		rstrShoriLabel = "削除"
		rcurNewSouUri = "―"
		rcurNewJunUri = "―"
        Exit Sub
	Case 3
		rstrShoriLabel = "削除(再取込可)"
		rcurNewSouUri = "―"
		rcurNewJunUri = "―"
        Exit Sub
	Case Else		
		rstrShoriLabel = "登録"	
		If vlngGamenKubun = P_CON_GAMEN_KUBUN_KAKUNIN Then
			'確認画面
			If xlngErrorFlg = 1 Then
				'確認処理時にデータ存在チェックエラーとなった場合
				'営業日確定・売上日更新ともに旧売上日情報をセット
				rstrErrorMessage ="対象日の売上データが存在します"
				rcurNewSouUri = xcurOld_SouUri
				rcurNewJunUri = xcurOld_JunUri
			Else
				If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then
					'◎営業日確定の場合⇒旧売上日情報
					rcurNewSouUri = xcurOld_SouUri
					rcurNewJunUri = xcurOld_JunUri
				Else
					'◎売上日更新の場合⇒ワークで計算済みの新売上日情報
					rcurNewSouUri = xcurNew_SouUri
					rcurNewJunUri = xcurNew_JunUri
				End If
			End If
		Else
			'更新後のエラー画面
			If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then
				'◎営業日確定の場合⇒旧売上日情報
				rcurNewSouUri = xcurOld_SouUri
				rcurNewJunUri = xcurOld_JunUri
			Else
				'◎売上日更新の場合⇒ワークで計算済みの新売上日情報
				rcurNewSouUri = xcurNew_SouUri
				rcurNewJunUri = xcurNew_JunUri
			End If
		End If
	End Select
	
	'「合算」または「登録」の場合⇒事前入力データを考慮後に、カンマﾌｫｰﾏｯﾄ編集
	If apMenuStrPhase = P_CON_EIGYOUBI_PHASE Then
		'営業日確定の場合は、事前入力データを加味する
		If xlngInputDataExistKubun <> -1 Then
			Select Case xlngInputDataTourokuKubun
			Case 1  '入力データ登録区分：上書き
				rcurNewSouUri = cfTryCCur(xcurInput_SouUri,rcurNewSouUri)
				rcurNewJunUri = cfTryCCur(xcurInput_JunUri,rcurNewJunUri)
			Case 2  '入力データ登録区分：合算
				If xlngInputDataExistKubun = 0 Then
					rcurNewSouUri = rcurNewSouUri + cfTryCCur(xcurInput_SouUri,0)
					rcurNewJunUri = rcurNewJunUri + cfTryCCur(xcurInput_JunUri,0)
				End If
			End Select
		End If
	End If
	rcurNewSouUri = formatnumber(rcurNewSouUri,0,-1,0,-1)
	rcurNewJunUri = formatnumber(rcurNewJunUri,0,-1,0,-1)

End Sub
%>
