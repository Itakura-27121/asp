<!-- kensaku.asp Rev 16.12.9 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 11.11.22 管理者ログイン時のバグ対応　by 土井
'*              : Rev 16.12.9  店舗ログイン時、MT_店舗選択表示の先頭行店舗を参照するバグ修正 by tamura
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*  			: Rev 24.8.8   V2A9-856 iOS17・Android13対応 by 高柳
'************************************************************************

'変数宣言
Dim apStrSysDate                'システム日付
Dim apStrBeforeMonth            'システム日付より取得した先月
Dim apStrKessanD                '決算日
Dim apStrKessanM                '決算月
DIm apIntNendoFlg               '年度フラグ
Dim apIntGetudoFlg              '月度フラグ
Dim apStrNendo                  '年度
Dim apStrGetudo                 '月度
Dim apStrDateN_F                '対象期間FROM
Dim apStrDateN_T                '対象期間TO
Dim apStrDateG_F                '対象期間月度FROM
Dim apStrDateG_T                '対象期間月度TO
Dim apStrDateP_F                '対象期間先月度FROM
Dim apStrDateP_T                '対象期間先月度TO
Dim apStrKitenDay               '基点日
Dim apArrTenpoTbl()             '店舗保存配列
Dim apArrTenpoWk                '店舗保存配列(一時用)
Dim apStrTenpoCnt               '店舗保存配列・件数
Dim apIntTenpoCd                '店舗コード
Dim apIntKbn                    '店舗区分
Dim apArrGyotaiTbl()            '業態保存配列
Dim apStrGyotaiCnt              '業態保存配列・件数
Dim apIntGyotaiCd               '業態コード

Dim apStrSelYear                '検索条件(年)
Dim apStrSelMonth               '検索条件(月)
Dim apStrSelDate                '検索条件(日)
Dim apStrRdoJyoken              '検索条件(ラジオボタン)
Dim apIntSelTenpoCd             '検索条件(店舗リストの表示順)

Dim apStrCookieCount            'クッキーカウント
Dim apStrDispCount              '表示カウント
Dim apStrBackFlg                '戻るボタン押下フラグ
Dim apStrSeniMotoURL            '遷移元URL
Dim apStrKensakuOn              '検索/更新フラグ
Dim apStrBackUrl                '自画面URL
Dim apBlnMenuTblFlg

Dim apLngResetTenpoIdx          '店舗選択値(リセット用)
Dim apStrResetUriage            '売上日(リセット用)

Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql             'SQL文字列
  Dim xIntKensu           '件数
  Dim xStrData()          '決算データ
  Dim xStrBefore          '先月
  
  afGetHiduke = False
  
  'システム日付取得(yyyy/mm/dd)
  apStrSysDate = Left(cfSetDatetime(),10)
  
  '先月
  xStrBefore = Dateadd("m",-1,apStrSysDate)
  
  '決算月・決算日を抽出
  xStrSql = "SELECT"
  xStrSql = xStrSql & " 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
  xStrSql = xStrSql & " FROM M_企業"
  xStrSql = xStrSql & " WHERE 企業CD=" & apLngKigyoCd

  Select Case cfMkArraySearchData(xStrSql,xIntKensu,xStrData,False)
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetHiduke(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 1
    Exit function
  End Select

  '年度フラグ,月度フラグ
  apIntNendoFlg = xStrData(2,0)
  apIntGetudoFlg = xStrData(3,0)
  
  '月・日の累計期間を算出するときに比較する
  apStrKessanM = Right("00" & Clng(xStrData(0,0)),2)
  apStrKessanD = Right("00" & Clng(xStrData(1,0)),2)
  
  '今月度を検索
  Call csGetGetudo(format(apStrSysDate,"yyyy/mm/dd"),apStrKessanD,apIntGetudoFlg,apStrGetudo)
  '先月度を検索
  Call csGetGetudo(format(xStrBefore,"yyyy/mm/dd"),apStrKessanD,apIntGetudoFlg,xStrBefore)
  '年度を検索
  apStrNendo= cfGetNendo(apStrGetudo,apStrKessanM,apIntNendoFlg)
  
  Call csChangeNendo(apStrNendo,Right("00" & apStrKessanM,2),Right("00" & apStrKessanD,2),apIntNendoFlg,apIntGetudoFlg,apStrDateN_F,apStrDateN_T)
  
  Call csGetGetudoDate(apStrGetudo,apStrKessanD,apIntGetudoFlg,apStrDateG_F,apStrDateG_T)
  
  Call csGetGetudoDate(xStrBefore,apStrKessanD,apIntGetudoFlg,apStrDateP_F,apStrDateP_T)
  
  afGetHiduke = True

End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5   新規作成 by 橋本
'*          　: Rev 16.12.9  店舗ログイン時、MT_店舗選択表示の先頭行店舗を参照するバグ修正 by tamura
'************************************************************************
  Dim xStrSql     'SQL文
  Dim xIntTenpo
  Dim xIntIdx
  Dim xIntIdy
  Dim xStrFlg
  
  afGetTenpo = False

  '店舗一覧をワークに登録
  If Not cfCheckSelectBoxMaster(0, apLngKigyoCd, Session("LOGONID"), False) Then
    apIntDefault_ErrCd = SQL_NG
    Exit Function   
  End If
  
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " 表示順, 表示店舗CD,M_店舗.店舗名称"
  xStrSQL = xStrSQL & " FROM " & cfGetTargetMasterTableName(0)
  xStrSQL = xStrSQL & " INNER JOIN M_店舗"
  xStrSQL = xStrSQL & " ON " & cfGetTargetMasterTableName(0) & ".表示店舗CD = M_店舗.店舗CD"
  xStrSQL = xStrSQL & " AND " & cfGetTargetMasterTableName(0) & ".表示企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " WHERE 表示企業CD=" & apLngKigyoCd
  xStrSQL = xStrSQL & " AND 表示店舗区分 = 0"
  xStrSQL = xStrSQL & " ORDER BY 表示順"
  
  Select Case cfMkArraySearchData(xStrSQL,apStrTenpoCnt,apArrTenpoTbl,False)
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 2
    Exit Function
  Case SQL_SUCCESS
  End Select

  '画面遷移時
  If Request("hidDispCount") <> "" Then
    If apStrPhase <> P_CON_SEARCH And apStrPhase <> P_CON_UPDATE Then
    '遷移元で複数店舗が選択されている場合、明細で選択されている店舗の表示順を取得
      If InStr(apIntSelTenpoCd,",") <> "0" Then
        xIntTenpo = Split(apIntSelTenpoCd,",")
        For xIntIdx = 0 To Ubound(xIntTenpo)
          For xIntIdy = 0 To Ubound(apArrTenpoTbl,2)
            If apIntTenpoCd = CInt(apArrTenpoTbl(1,xIntIdy)) Then
              apIntSelTenpoCd = CInt(apArrTenpoTbl(0,xIntIdy))
              xStrFlg = 1
              Exit For
            End If
          Next
        If xStrFlg = 1 Then
          Exit For
        End If
        Next
      '選択なしの場合、明細で選択されている店舗の表示順を取得
      ElseIf apIntSelTenpoCd = 0 Then
        For xIntIdx = 0 To Ubound(apArrTenpoTbl,2)
          If apIntTenpoCd = CInt(apArrTenpoTbl(1,xIntIdx)) Then
            apIntSelTenpoCd = CInt(apArrTenpoTbl(0,xIntIdx))
            Exit For
          End If
        Next
      End If
    End If
    '店舗ログイン時以外の場合、店舗名取得
    If Session("Wk_ComType") <> "4" Then
      Call afGetTenpoName()
    End If
  End If
  
  '---*---*---店舗取得(終了)---*---*---*---*---*---   

  '---*---*---メニューグループリスト設定のための処理(開始)---*---*---*---*---*--- 
  
'店舗ログインの場合
  If Session("Wk_ComType") = "4" Then
    xStrSQL = "SELECT"
    xStrSQL = xStrSQL & " 表示順"
    xStrSQL = xStrSQL & " FROM " & cfGetTargetMasterTableName(0)
    xStrSQL = xStrSQL & " INNER JOIN M_店舗"
    xStrSQL = xStrSQL & " ON " & cfGetTargetMasterTableName(0) & ".表示店舗CD = M_店舗.店舗CD"
    xStrSQL = xStrSQL & " AND " & cfGetTargetMasterTableName(0) & ".表示企業CD = M_店舗.企業CD"
    xStrSQL = xStrSQL & " WHERE 表示企業CD=" & apLngKigyoCd
    xStrSQL = xStrSQL & " AND 表示店舗CD = " & apIntTenpoCd
    xStrSQL = xStrSQL & " AND 表示店舗区分 = 0"
    xStrSQL = xStrSQL & " ORDER BY 表示順"
    
    Select Case cfGetSearchData(xStrSql, apIntSelTenpoCd, False)
    Case SQL_NG
      Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
      apIntDefault_ErrCd = SQL_NG
      Exit Function
    Case SQL_DATA_NONE
      apIntDefault_ErrCd = 2
      Exit Function
    End Select
  End If
    
  '---*---*---メニューグループリスト設定のための処理(終了)---*---*---*---*---*--- 
        
  afGetTenpo = True

End Function

Function afGetTenpoName()
'************************************************************************
'*  関数名　　: Function afGetTenpoName() 
'*  機能概要　: 検索条件の店舗名取得(画面遷移時)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql     'SQL文
  
  afGetTenpoName = False
  
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " M_店舗.店舗名称"
  xStrSQL = xStrSQL & " FROM " & cfGetTargetMasterTableName(0)
  xStrSQL = xStrSQL & " INNER JOIN M_店舗"
  xStrSQL = xStrSQL & " ON " & cfGetTargetMasterTableName(0) & ".表示店舗CD = M_店舗.店舗CD"
  xStrSQL = xStrSQL & " AND " & cfGetTargetMasterTableName(0) & ".表示企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " WHERE 表示企業CD=" & apLngKigyoCd
  '画面遷移元で店舗「選択なし」の場合
  If apIntSelTenpoCd = "0" Or Instr(apIntSelTenpoCd, ",") <> "0"Then
    xStrSQL = xStrSQL & " AND " & cfGetTargetMasterTableName(0) & ".表示店舗CD = " & apIntTenpoCd
  Else
    xStrSQL = xStrSQL & " AND 表示順 = " & apIntSelTenpoCd
  End If
  xStrSQL = xStrSQL & " AND 表示店舗区分 = 0"
  xStrSQL = xStrSQL & " ORDER BY 表示順"
  
  Select Case cfGetSearchData(xStrSql, apStrTenpoName, False)
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpoName(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 2
    Exit Function
  End Select
  
  afGetTenpoName = True

End Function

Sub asGetGyotaiCd()
'************************************************************************
'*  関数名　　: Sub asGetGyotaiCd() 
'*  機能概要　: 業態コード取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql     'SQL文
    
  xStrSql = "SELECT"
  xStrSql = xStrSql & " M_業態.業態CD"
  xStrSql = xStrSql & " FROM M_業態"
  xStrSql = xStrSql & " INNER JOIN M_店舗"
  xStrSql = xStrSql & " ON M_業態.業態CD = M_店舗.業態CD"
  xStrSql = xStrSql & " AND M_業態.企業CD = M_店舗.企業CD"
  xStrSql = xStrSql & " WHERE M_業態.企業CD =" & apLngKigyoCd
  xStrSql = xStrSql & " AND M_店舗.店舗CD =" & apIntTenpoCd
  xStrSql = xStrSql & " AND M_店舗.店舗区分 = 0"
  
  Select Case cfGetSearchData(xStrSql, apIntGyotaiCd, False)
  Case SQL_NG
    Call csOutputLogTxt(err.number, "asGetGyotaiCd(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)  
    apIntDefault_ErrCd = SQL_NG
    Exit Sub
  Case SQL_DATA_NONE
    Call csOutputLogTxt(err.number, "asGetGyotaiCd(kensaku.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)  
    apIntDefault_ErrCd = 8
    Exit Sub
  End Select

End Sub

Function afGetGyotai()
'************************************************************************
'*  関数名　　: Function afGetGyotai() 
'*  機能概要　: 業態情報取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSQL       'SQL文
  
  On Error Resume Next
  
  afGetGyotai = False
  
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " M_店舗.店舗CD,M_業態.業態CD"
  xStrSQL = xStrSQL & " FROM M_業態"
  xStrSQL = xStrSQL & " INNER JOIN M_店舗"
  xStrSQL = xStrSQL & " ON M_業態.業態CD = M_店舗.業態CD"
  xStrSQL = xStrSQL & " AND M_業態.企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " WHERE M_業態.企業CD =" & apLngKigyoCd
  xStrSQL = xStrSQL & " AND M_店舗.店舗区分 = 0"
  
  Select Case cfMkArraySearchData(xStrSQL,apStrGyotaiCnt,apArrGyotaiTbl,False)
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(err.number, "afGetGyotai(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    Exit Function
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 8
    Call csOutputLogTxt(err.number, "afGetGyotai(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    Exit Function
  End Select

  afGetGyotai = True
  
End Function

Function afIsExsistMenuBumonList()
'************************************************************************
'*  関数名　　: Function afIsExsistMenuBumonList() 
'*  機能概要　: メニュー部門リストデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:データ有、False:データ無
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  Dim xIntDataCnt
  Dim xArrData()
  Dim xIntIdx
  Dim xIntIdy
  
  afIsExsistMenuBumonList = False

  On Error Resume Next

  xStrSql = ""
  xStrSql = xStrSql & "SELECT TOP 1 M_店舗ﾒﾆｭｰ部門.*"
  xStrSql = xStrSql & "  FROM M_店舗ﾒﾆｭｰ部門"
  xStrSql = xStrSql & " INNER JOIN"
  xStrSql = xStrSql & " (" & cfGetSelectedTenpoSubQuery(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, apLngKigyoCd, 0)
  xStrSql = xStrSql & " ) WK_企業"
  xStrSql = xStrSql & " ON M_店舗ﾒﾆｭｰ部門.企業CD = WK_企業.企業CD"
  'SQL実行
  Select Case cfMkArraySearchData(xStrSql, xIntDataCnt, xArrData, False)
    Case SQL_NG
      Call csOutputLogTxt(err.number, "afIsExsistMenuBumonList(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_LOG_NAME)
      Exit Function
    Case SQL_DATA_NONE
      xStrSql = ""
      xStrSql = xStrSql & "SELECT TOP 1 M_ﾒﾆｭｰ部門.*"
      xStrSql = xStrSql & "  FROM M_ﾒﾆｭｰ部門"
      xStrSql = xStrSql & " INNER JOIN"
      xStrSql = xStrSql & " (" & cfGetSelectedTenpoSubQuery(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, apLngKigyoCd, 0)
      xStrSql = xStrSql & " ) WK_企業"
      xStrSql = xStrSql & " ON M_ﾒﾆｭｰ部門.企業CD = WK_企業.企業CD"
      'SQL実行
      Select Case cfMkArraySearchData(xStrSql, xIntDataCnt, xArrData, False)
      Case SQL_NG
        Call csOutputLogTxt(err.number, "afIsExsistMenuBumonList(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_LOG_NAME)
        Exit Function
      Case SQL_SUCCESS
        cfIsExsistMenuBumonList = True
      End Select
  End Select
  
  afIsExsistMenuBumonList = True
  
End Function

Function afSetSearchCondition()
'************************************************************************
'*  関数名      : Function afSetSearchCondition() 
'*  機能概要    : 検索条件設定(画面遷移用)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xTo
  Dim xArr
  Dim xIntTenpo
  Dim xStrSql
  Dim xArrData()
  Dim xIntDataCnt
  
  afSetSearchCondition = False
  
  '閉店の基点日を取得
  Call csGetGetudoDate(Mid(apStrSysDate,1,7),apStrKessanD,apIntGetudoFlg,apStrKitenDay,xTo)

  '遷移回数
  Call cfMoveCount(apStrCookieCount, apStrDispCount)
  
  '戻りフラグ取得
  If Request("hidBackflg") <> "" Then
    apStrBackFlg = Request("hidBackflg")
  Else
    apStrBackFlg = 0
  End If
    
  '検索/更新フラグ取得
  If Request("hidKensakuOn") <> "" Then
    apStrKensakuOn = Request("hidKensakuOn")
  Else
    apStrKensakuOn = 0
  End If
  
  apStrNextSearchExecuteFlg = 0

  'Cookieより値取得
  Call cfGetCookieDdown(apStrBackFlg, apStrCookieCount, apStrDispCount, xArr)
  
  If Request("hidDispCount") <> "" Then
    If apStrPhase <> P_CON_SEARCH And apStrPhase <> P_CON_UPDATE Then
      apIntHyojiKensu = "10"
      apStrSelYear  = xArr("selFromYear")
      apStrSelMonth  = xArr("selFromMonth")
      apStrSelDate  = xArr("selFromDay")
      apIntSelTenpoCd = xArr("TenpoCd")
      apIntTenpoCd = Cint(xArr("MeisaiselTenpo"))
      apStrNextSearchExecuteFlg = xArr("nextSearchExecuteFlg")
      apIntKensakuHoko = "0"
      apStrMenuBumonName = "選択なし"
      'メニュー部門リスト用に業態コードを取得
      Call asGetGyotaiCd()
    Else
      If apStrPhase = P_CON_SEARCH Then
        apIntHyojiKensu = Request("selKensu")
        apStrSelYear = Request("selYear")
        apStrSelMonth = Request("selMonth")
        apStrSelDate = Request("selDate")
        If Request("selTenpoList") <> "0" And Request("selTenpoList") <> "" Then
          apIntSelTenpoCd = Request("selTenpoList")
        End If
        apIntGyotaiCd = Request("hidGyotaiCd")
      Else
        apIntHyojiKensu = Request("hidSelKensu")
        apStrSelYear = Request("selYear")
        apStrSelMonth = Request("selMonth")
        apStrSelDate = Request("selDate")
        If Request("selTenpoList") <> "0" And Request("selTenpoList") <> "" Then
          apIntSelTenpoCd = Request("selTenpoList")
        End If
        apIntGyotaiCd = Request("hidGyotaiCd")
        If Session("Wk_ComType") <> "4" Then
          Call afGetTenpoName()
        End If
      End If
    End If
  Else
    'メニューから表示時
    apIntHyojiKensu = Request("selKensu")
    apStrSelYear = Request("selYear")
    apStrSelMonth = Request("selMonth")
    apStrSelDate = Request("selDate")
    If Session("Wk_ComType") <> "4" Then
      apIntSelTenpoCd = Request("selTenpoList")
    Else
      'メニュー部門リスト用に業態コードを取得
      Call asGetGyotaiCd()
    End If
    apIntShoriMode = 0
  End If
  
  '戻り遷移先URL設定
  Call csSetBackURL(apStrKensakuOn, apStrBackFlg, xArr("hidSeniMot"), P_CON_URL ,apStrSeniMotoURL)

  '前画面からの遷移時
  If Cstr(apstrNextSearchExecuteFlg) = "1" Then
    '未来日チェック
    If Cdate(apStrSysDate) < Cdate(apStrSelYear & "/" & apStrSelMonth & "/" & apStrSelDate) Then
      apIntDefault_ErrCd = 6
    End If
    
    '管理者ユーザ以外の対象年(過去範囲)チェック
    If Trim(CStr(Session("ComType"))) <> CON_ASPIT Then
      If Cint(apStrSelYear) < Cint(Left(apStrSysDate,4)) - 1 Then
        apIntDefault_ErrCd = 6
      End If
    End If
    
    '閉店店舗チェック
	xStrSql = ""
	xStrSql = xStrSql & "SELECT 企業CD"
	xStrSql = xStrSql & "      ,店舗CD"
	xStrSql = xStrSql & "  FROM (" & cfGetSelectedTenpoSubQuery(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, apLngKigyoCd, cfGetLogonTenpoIndex(Cint(Right(Session("PROCID"),1)),apLngKigyoCd,apIntTenpoCd,Session("LOGONID"),False))
	xStrSql = xStrSql & "       ) WK_選択店舗"

	Select Case cfMkArraySearchData(xStrSql, xIntDataCnt, xArrData, False)
    Case SQL_NG
	  apIntDefault_ErrCd = 99
	  Call csOutputLogTxt(err.number, "asSetSearchCondition(kensaku.asp):" & err.Description & "【SQL】" & xStrSql, "Error", P_CON_LOG_NAME)
	  Exit Function
	Case SQL_DATA_NONE
	  apIntDefault_ErrCd = 10
	  Exit Function
	End Select
	
    '検索したものと見なし、フラグを立てる
    apIntShoriMode = 1
    apStrKensakuOn = 1
    apStrSearchFlg = 1
    apStrPhase = "TAF"
  End If
  
  'ログイン店舗チェック
  If Cstr(Session("Wk_ComType")) = "4" Then
	Select Case cfJudgeHeitenTenpo(Cint(Right(Session("PROCID"),1)), apLngKigyoCd, Session("LOGONID"), 0, apStrKitenDay, apLngKigyoCd, cfGetLogonTenpoIndex(Cint(Right(Session("PROCID"),1)),apLngKigyoCd,apIntTenpoCd,Session("LOGONID"),False), False)
	Case SQL_NG
	  apIntDefault_ErrCd = 99
	  Exit Function
	Case SQL_DATA_NONE
	  '閉店店舗でログイン
	  apIntDefault_ErrCd = 11
	  Exit Function
	End Select
  End If
  afSetSearchCondition = True

End Function

Sub asMakeKensakuHTML()
'************************************************************************
'*  関数名      : Sub asMakeKensakuHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateKensakuJavascript()
  
  Dim xIntIdx     'カウンタ
%>
<br>
<div id="divKensaku" class="divKensakuFrame" style="width:450px;height:auto;<% If apStrSearchFlg = "1" Then Response.Write "display:none" Else Response.Write "display:block" %>">
  <form id="frmSearch" name="frmSearch" method="post" action="default.asp">
    <table class="tbl_radius">
      <colgroup>
        <col width="100px">
        <col width="340px">
      </colgroup>
      <tr>
        <td class="common_search_cell_header">
          表示件数
        </td>
        <td class="cell_field tbl_border">
          <select id="selKensu" name="selKensu" class="selNum3">
        <% If apIntHyojiKensu = "" Then %>
            <option value="5">5</option>
            <option value="10" selected>10</option>
            <option value="15">15</option>
            <option value="20">20</option>
            <option value="25">25</option>
        <% Else %>
          <% For xIntIdx = 5 To 25 Step 5 %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(apIntHyojiKensu) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% Next
           End If %>
          </select>&nbsp;件
        </td>
      </tr>
      <tr>
        <td class="common_search_cell_header">
          売上日
        </td>
        <td class="cell_field cell_select_field">
        <% '管理者ログイン時
           If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
          <input type="text" id="idFromYear" name="selYear" class="txtNum5" maxlength="4" onchange="afjGetYoubi()" onkeydown="if(cfIsKeyPressEnter(event)){return false;}" 
                value="<% If apStrSelYear <> "" Then Response.Write(apStrSelYear) Else Response.Write Left(apStrSysDate,4) End If %>">
        <% Else %>
          <select id="idFromYear" name="selYear" class="selNum5" onchange="afjGetYoubi()">
          <% For xIntIdx = Cint(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT To Cint(Left(apStrSysDate,4)) %>
            <% If apStrSelYear <> "" Then %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(apStrSelYear) Then Response.Write "selected" %>><%= xIntIdx %></option>
            <% Else %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(Left(apStrSysDate,4)) Then Response.Write "selected" %>><%= xIntIdx %></option>
            <% End If
             Next %>
          </select>
        <% End If %>
          &nbsp;年
          <select id="selMonth" name="selMonth" class="selNum3" onchange="afjGetYoubi()">
        <% For xIntIdx=1 To 12
             If apStrSelMonth <> "" Then %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelMonth) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% Else %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(Mid(apStrSysDate,6,2)) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% End If
           Next %>
           </select>&nbsp;月
           <select id="selDate" name="selDate" class="selNum3" onchange="afjGetYoubi()">
        <% For xIntIdx=1 To 31
             If apStrSelDate <> "" Then %>
             <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelDate) Then Response.Write "selected"%>><%= xIntIdx %></option>
          <% Else %>
             <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(Right(apStrSysDate,2)) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% End If
           Next %>
           </select>&nbsp;日
           &nbsp;<label id="selYoubi"></label>
           <%'カレンダー%>
           &nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idFromYear','selMonth','selDate','売上日','',afjGetYoubi,'<%= Cint(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apStrSysDate,4))%>',10,100);">
        </td>
      </tr>
        <% If Session("Wk_ComType") = "3" Then %>
      <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
          店舗名
          <img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" 
               class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
        </td>
        <td class="cell_field tbl_border">
          <select id="idTenpoSelector" name="selTenpoList" class="sel_100per" onchange="asjGetSelTenpoText()">
          </select>
        </td>
      </tr>
         <% End If %>
      <tr>
        <td class="common_search_cell_header">
          メニュー部門
        </td>
        <td class="cell_field tbl_border">
          <select id="idMenuBumonSelector" name="selMenuBmnList" class="sel_100per" onchange="asjGetSelMenuBumonText()">
          </select>
        </td>
      </tr>
      <tr>
        <td>
        </td>
        <td class="cell_right">
          <% 'リセットボタン %>
          <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;">
        </td>
      </tr>
    </table>
    <input type="hidden" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
    <input type="hidden" name="hidPhase" value="<%= Session("PROCID") %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" id="hidSysYear" name="hidSysYear" value="<%= DatePart("yyyy",now) %>">         
    <input type="hidden" id="hidSysMonth" name="hidSysMonth" value="<% = DatePart("m",now) %>">
    <input type="hidden" id="hidSysDay" name="hidSysDay" value="<%= DatePart("d",now) %>">
    <input type="hidden" id="hidGatudoy" name="hidGatudoy" value="<%= DatePart("yyyy",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudom" name="hidGatudom" value="<%= DatePart("m",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudoPm" name="hidGatudoPm" value="<%= DatePart("m",apStrDateP_F) %>">
    <input type="hidden" id="hidGatudod" name="hidGatudod" value="<%= DatePart("d",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudoPd" name="hidGatudoPd" value="<%= DatePart("d",apStrDateP_F) %>">
    <% '店舗コード %>
    <input type="hidden" id="hidTenpo_KENSAKU"   name="hidTenpo" value="<%= apIntTenpoCd %>">
    <% '選択店舗表示順 %>
    <input type="hidden" id="hidSelTenpoCd_KENSAKU"   name="hidSelTenpoCd">
    <input type="hidden" id="hidGyotaiCd"   name="hidGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" id="hidTenpoCd"       name="hidTenpoCd" value="<%= apIntTenpoCd %>">
    <input type="hidden" id="hidSelTenpoName_KENSAKU"  name="hidSelTenpoName">
    <input type="hidden" id="hidSelMenuBumonCd" name="hidSelMenuBumonCd">
    <input type="hidden" id="hidSelMenuBumonName_KENSAKU" name="hidSelMenuBumonName">
    <input type="hidden" name="hidTenpoCnt" value="<%= apStrTenpoCnt %>">
    <input type="hidden" name="hidKensakuHoukou" value="0">
    <input type="hidden" name="hidRcdNumber" value="0">
    <% 'リセット用hidden項目 %>
    <input type="hidden" id="hidResetTenpoIdx" name="hidResetTenpoIdx" value="<%= apLngResetTenpoIdx %>">
    <input type="hidden" id="hidResetUriage" name="hidResetUriage"   value="<%= apStrResetUriage %>">
    <input type="hidden" id="hidResetYear" name="hidResetYear"     value="<%= Left(apStrResetUriage,4) %>">
    <input type="hidden" id="hidResetMonth" name="hidResetMonth"    value="<%= Mid(apStrResetUriage,6,2) %>">
    <input type="hidden" id="hidResetDay" name="hidResetDay"      value="<%= Right(apStrResetUriage,2) %>">
    <% 'メニュー部門セレクト用業態コードリスト %>
    <% For xIntIdx=0 To apStrGyotaiCnt-1
         Response.Write("<input type='hidden' id='hidGyotaiTbl' name='hidGyotaiTbl' value=" & apArrGyotaiTbl(0,xIntIdx) & ":" & apArrGyotaiTbl(1,xIntIdx) & ">")
       Next %>
    <% '画面遷移用店舗コードリスト %>
    <% For xIntIdx=0 To apStrTenpoCnt-1
         Response.Write("<input type='hidden' id='hidTenpoTbl' name='hidTenpoTbl' value=" & apArrTenpoTbl(0,xIntIdx) & ":" & apArrTenpoTbl(1,xIntIdx) & ">")
       Next %>
    <% '共通セレクト用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= CInt(Right(Session("PROCID"),1))%>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apLngKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStrKitenDay%>">
    <input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"    value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect" value="0">
    <input type="hidden" id="idSelect_MenuBumon_FlagNoSelect" name="Select_MenuBumon_FlagNoSelect" value="1">
    <input type="hidden" id="idSelect_MenuBumon_InitValue"     name="Select_MenuBumon_InitValue"    value="<%= Request("selMenuBmnList") %>">
    <input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
    <% 'ドリルダウン用hidden項目 %>
    <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>
  </form>
</div>
<br>
<%
End Sub

Sub asMakeKensakuHTMLForSmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeKensakuHTMLForSmartPhone() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateKensakuJavascript()
  
  Dim xIntIdx     'カウンタ
%>
<br>
<% If apStrSearchFlg = "1" Then %>
<div id="divKensaku" class="divKensakuFrame" style="height:auto;display:none">
<% Else %>
<div id="divKensaku" class="divKensakuFrame" style="height:auto;display:block">
<% End If %>
  <form id="frmSearch" name="frmSearch" method="post" action="default.asp">
    <table class="tbl_radius" width="100%">
      <colgroup>
        <col width="25%">
        <col width="75%">
      </colgroup>
      <tr>
        <td class="common_search_cell_header">
          表示件数
        </td>
        <td class="cell_field tbl_border">
          <select id="selKensu" name="selKensu" class="selNum3">
          <% If apIntHyojiKensu = "" Then %>
            <option value="5">5</option>
            <option value="10" selected>10</option>
            <option value="15">15</option>
            <option value="20">20</option>
            <option value="25">25</option>
          <% Else %>
            <% For xIntIdx = 5 To 25 Step 5 %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(apIntHyojiKensu) Then Response.Write "selected" %>><%= xIntIdx %></option>
            <% Next
             End If %>
          </select>&nbsp;件
        </td>
      </tr>
      <tr>
        <td class="common_search_cell_header">
          売上日
        </td>
        <td class="cell_field cell_select_field">
        <% '管理者ログイン時
        If Trim(CStr(Session("ComType"))) = CON_ASPIT Then %>
          <input type="text" id="idFromYear" name="selYear" class="txtNum5" maxlength="4" onchange="afjGetYoubi()" onkeydown="if(cfIsKeyPressEnter(e)){return false;}"
                 value="<% If apStrSelYear <> "" Then Response.Write(apStrSelYear) Else Response.Write Left(apStrSysDate,4) End If %>">
        <% Else %>
          <select id="idFromYear" name="selYear" class="selNum5" onchange="afjGetYoubi()">
          <% For xIntIdx = Cint(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT To Cint(Left(apStrSysDate,4))
               If apStrSelYear <> "" Then %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(apStrSelYear) Then Response.Write "selected" %>><%= xIntIdx %></option>
            <% Else %>
            <option value="<%= xIntIdx %>" <% If xIntIdx = Cint(Left(apStrSysDate,4)) Then Response.Write "selected" %>><%= xIntIdx %></option>
            <% End If
             Next %>
          </select>
        <% End If %>
          &nbsp;年
          <select id="selMonth" name="selMonth" class="selNum3" onchange="afjGetYoubi()">
        <% For xIntIdx=1 To 12
             If apStrSelMonth <> "" Then %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelMonth) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% Else %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(Mid(apStrSysDate,6,2)) Then Response.Write "selected" %>><%= xIntIdx %></option>
          <% End If
           Next %>
          </select>&nbsp;月
          <select id="selDate" name="selDate" class="selNum3" onchange="afjGetYoubi()">
         <% For xIntIdx=1 To 31
              If apStrSelDate <> "" Then %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(apStrSelDate) Then Response.Write "selected"%>><%= xIntIdx %></option>
           <% Else %>
            <option value="<%= Right("00" & xIntIdx, 2) %>" <% If xIntIdx = Cint(Right(apStrSysDate,2)) Then Response.Write "selected" %>><%= xIntIdx %></option>
           <% End If
            Next %>
          </select>&nbsp;日
          &nbsp;<label id="selYoubi"></label>
          <%'カレンダー%>
          &nbsp;
          <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
               onclick="csSetCalender('idFromYear','selMonth','selDate','売上日','',afjGetYoubi,'<%= Cint(Left(apStrSysDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%= Cint(Left(apStrSysDate,4)) %>',10,100);">
        </td>
      </tr>
      <% If Session("Wk_ComType") = "3" Then %>
      <tr>
        <td class="cell_header_search TenpoSearchAreaOpener">
          店舗名
          <img src="<%= G_CON_IMG_ICON_SEARCH_GLASS %>" id="imgTenpoSearch" 
              class="img_button TenpoSearchAreaOpener" width="20px" height="20px">
        </td>
        <td class="cell_field tbl_border">
          <select id="idTenpoSelector" name="selTenpoList" class="sel_100per" onchange="asjGetSelTenpoText()">
          </select>
        </td>
      </tr>
      <% End If %>
      <tr>
        <td class="common_search_cell_header" nowrap>
          メニュー部門
        </td>
        <td class="cell_field tbl_border">
          <select id="idMenuBumonSelector" name="selMenuBmnList" class="sel_100per" onchange="asjGetSelMenuBumonText();">
          </select>
        </td>
      </tr>
      <tr>
        <td>
        </td>
        <td class="cell_right">
        <% 'リセットボタン %>
          <img src="<%= G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="asjSearchReset();" alt="入力リセット" style="margin-top:5px;">
        </td>
      </tr>
    </table>
    <input type="hidden" name="hidSearchDispFlg" value="<%= apStrSearchFlg %>">
    <input type="hidden" name="hidPhase" value="<%= Session("PROCID") %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" id="hidSysYear" name="hidSysYear" value="<%= DatePart("yyyy",now) %>">         
    <input type="hidden" id="hidSysMonth" name="hidSysMonth" value="<% = DatePart("m",now) %>">
    <input type="hidden" id="hidSysDay" name="hidSysDay" value="<%= DatePart("d",now) %>">
    <input type="hidden" id="hidGatudoy" name="hidGatudoy" value="<%= DatePart("yyyy",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudom" name="hidGatudom" value="<%= DatePart("m",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudoPm" name="hidGatudoPm" value="<%= DatePart("m",apStrDateP_F) %>">
    <input type="hidden" id="hidGatudod" name="hidGatudod" value="<%= DatePart("d",apStrDateG_F) %>">
    <input type="hidden" id="hidGatudoPd" name="hidGatudoPd" value="<%= DatePart("d",apStrDateP_F) %>">
    <input type="hidden" id="hidYoubi" name="hidYoubi">
    <% '店舗コード %>
    <input type="hidden" id="hidTenpo_KENSAKU"   name="hidTenpo" value="<%= apIntTenpoCd %>">
    <% '選択店舗表示順 %>
    <input type="hidden" id="hidSelTenpoCd_KENSAKU"   name="hidSelTenpoCd">
    <input type="hidden" id="hidGyotaiCd"   name="hidGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" id="hidTenpoCd"       name="hidTenpoCd" value="<%= apIntTenpoCd %>">
    <input type="hidden" id="hidSelTenpoName_KENSAKU"  name="hidSelTenpoName">
    <input type="hidden" id="hidSelMenuBumonCd" name="hidSelMenuBumonCd">
    <input type="hidden" id="hidSelMenuBumonName_KENSAKU" name="hidSelMenuBumonName">
    <input type="hidden" name="hidTenpoCnt" value="<%= apStrTenpoCnt %>">
    <input type="hidden" name="hidKensakuHoukou" value="0">
    <input type="hidden" name="hidRcdNumber" value="0">
    <% 'リセット用hidden項目 %>
    <input type="hidden" id="hidResetTenpoIdx" name="hidResetTenpoIdx" value="<%= apLngResetTenpoIdx %>">
    <input type="hidden" id="hidResetUriage" name="hidResetUriage"   value="<%= apStrResetUriage %>">
    <input type="hidden" id="hidResetYear" name="hidResetYear"     value="<%= Left(apStrResetUriage,4) %>">
    <input type="hidden" id="hidResetMonth" name="hidResetMonth"    value="<%= Mid(apStrResetUriage,6,2) %>">
    <input type="hidden" id="hidResetDay" name="hidResetDay"      value="<%= Right(apStrResetUriage,2) %>">
    <% 'メニュー部門セレクト用業態コードリスト %>
    <% For xIntIdx=0 To apStrGyotaiCnt-1
         Response.Write("<input type='hidden' id='hidGyotaiTbl' name='hidGyotaiTbl' value=" & apArrGyotaiTbl(0,xIntIdx) & ":" & apArrGyotaiTbl(1,xIntIdx) & ">")
       Next %>
    <% '画面遷移用店舗コードリスト %>
    <% For xIntIdx=0 To apStrTenpoCnt-1
         Response.Write("<input type='hidden' id='hidTenpoTbl' name='hidTenpoTbl' value=" & apArrTenpoTbl(0,xIntIdx) & ":" & apArrTenpoTbl(1,xIntIdx) & ">")
       Next %>
    <% '共通セレクト用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= CInt(Right(Session("PROCID"),1))%>">
    <input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apLngKigyoCd %>">
    <input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LOGONID") %>">
    <input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
    <input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apStrKitenDay%>">
    <input type="hidden" id="idSelect_Tenpo_InitValue"     name="Select_Tenpo_InitValue"    value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="idSelect_Tenpo_FlagNoSelect"  name="Select_Tenpo_FlagNoSelect" value="0">
    <input type="hidden" id="idSelect_MenuBumon_FlagNoSelect" name="Select_MenuBumon_FlagNoSelect" value="1">
    <input type="hidden" id="idSelect_MenuBumon_InitValue"     name="Select_MenuBumon_InitValue"    value="<%= Request("selMenuBmnList") %>">
    <input type="hidden" id="idSelect_Common_FormId" name="Select_Common_FormId" value="frmSearch">
    <% 'ドリルダウン用hidden項目 %>
    <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
    <% 'セッションチェック用hidden項目 %>
    <% Call csSessionCheck_hiddenHtml() %>
  </form>
</div>
<br>
<%
End Sub
%>
