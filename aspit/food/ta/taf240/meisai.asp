<!-- meisai.asp Rev 23.11.17 -->
<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  機能概要      : 明細画面
'*  備考          :
'*  更新履歴      : Rev 11.6.13 新規作成 by 橋本
'*                : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'*                : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
Dim apArrDataTbl()        'データ保存配列
Dim apArrMeisaiTbl()      'データ保存配列(明細)
Dim apIntDataCnt          '検索結果データ件数
Dim apArrHirituTbl()      'データ保存配列(比率)
Dim apIntHirituCnt        '検索結果データ件数(比率)
Dim apIntTenpoCd          '店舗コード
Dim apIntGyotaiCd         '業態コード
Dim apStrGyotaiName       '業態名
Dim apCurNenYosan         '年間予算
Dim apBlnImgHaibunVisible '年予算配分ボタン表示フラグ
'Dim apSelTenpoList        '店舗リスト(中身はvalue値で、MT_店舗･･･の表示順)
'Function afGetTenpoInfo()で取得
Dim aplngTenpoCd          '店舗CD
Dim apstrTenpoName        '店舗名称

Dim apstrHibetuLinkFlg			'日別予算入力へのリンク表示有無判断
Dim apstrHirituLinkFlg			'月別比率入力へのリンク表示有無判断

Function afGetTenpoInfo()
'************************************************************************
'*  関数名      : Function afGetTenpoInfo() 
'*  機能概要    : 店舗CD、店舗名称の取得()
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴    : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xSql
  Dim xTmpTbl()
  Dim xTmpCnt

  '月別比率入力から店舗単位：業態の場合で当画面に遷移 or 月別比率入力または曜日別比率入力から戻るボタンで当画面に遷移
  If (apStrPhase = "TAF250" And apStrRdoTanni <> "2") Or ((apStrPhase = "TAF250" Or apStrPhase = "TAF270") And apStrBackFlg <> 0) Then
    apStrSelTenpoIdx = apStrSelTenpo
  Else
    If apStrSelTenpoIdx = "" Then
      If apStrSelTenpo = "" Then
        apStrSelTenpoIdx = Request("hidSelTenpoIdx")
      Else
        apStrSelTenpoIdx = apStrSelTenpo
      End If
    End If
  End If

  afGetTenpoInfo = False

  xSql = ""
  xSql = xSql & "SELECT"
  xSql = xSql & " [M_店舗].[店舗CD]"
  xSql = xSql & " , [M_店舗].[店舗名称]"
  xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
  xSql = xSql & " WHERE EXISTS "
  xSql = xSql & "(SELECT * FROM "
  xSql = xSql & "("
  xSql = xSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, apLngKigyoCd, Session("LOGONID"), G_CON_TENPO_KBN_TENPO, apStrKitenDay, apLngKigyoCd, apStrSelTenpoIdx)
  xSql = xSql & ") AS WK_店舗"
  xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
  xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
  xSql = xSql & ")"
    
  Select Case cfMkArraySearchData(xSql, xTmpCnt, xTmpTbl, False)
  Case SQL_SUCCESS
    aplngTenpoCd   = CLng(xTmpTbl(0, 0))
    apstrTenpoName = CStr(xTmpTbl(1, 0))
  Case SQL_DATA_NONE
    'データ無しをエラーとする
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):SQL_DATA_NONE【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  Case Else
    'SQL_NG
    Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
    Exit Function
  End Select

  afGetTenpoInfo = True
    
End Function

Function afGetInitData()
'************************************************************************
'*  関数名　　: afGetInitData() 
'*  機能概要　: 初期処理
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************   
  Dim xStrMM        '月
  Dim xIntIdx       '添字 
  Dim xArrTenpo     '店舗セレクトの全値(表示順:店舗CDの形式)
  Dim xStrTenpo
  
  afGetInitData = False
  
  'apSelTenpoList = Request("selTenpoList")
  
  '店舗コードを取得
  If Session("Wk_ComType") = "3" Then
    xArrTenpo = split(Request("hidTenpoTbl"),",")
    For xIntIdx = 0 To Ubound(xArrTenpo)
      xStrTenpo = split(xArrTenpo(xIntIdx),":")
      '日別売上予算入力から当画面へ遷移 or 検索単位：業態で店舗インデックスが空でない or 戻るボタンで当画面に遷移
      If apStrPhase = "TAF260" Or apStrPhase = "TAF264" Or (apStrRdoTanni <> "2" And apStrSelTenpo <> "") Or apStrBackFlg <> 0 Then
        '日別売上予算入力から戻るボタンで当画面に遷移
        If (apStrPhase = "TAF260" Or apStrPhase = "TAF264") And apStrBackFlg <> 0 Then
          If CStr(Trim(xStrTenpo(0))) = CStr(apStrSelTenpoIdx) Then
            apIntTenpoCd = xStrTenpo(1)
            Exit For
          End If
        Else
          If(CStr(Trim(xStrTenpo(0))) = CStr(apStrSelTenpo)) Then
            apIntTenpoCd = xStrTenpo(1)
            Exit For
          End If
        End If
      Else
        If(CStr(Trim(xStrTenpo(0))) = CStr(Request("hidSelTenpoIdx"))) Then
          apIntTenpoCd = xStrTenpo(1)
          Exit For
        End If
      End If
    Next
  End If
  
  '業態に紐付く店舗がない場合
  If apIntTenpoCd = "" Then
    apIntDefault_ErrCd = 2
    Exit Function
  End If
  
  '店舗リストの表示順を取得(BKデータ判定用)
  If Session("Wk_ComType") = "4" Then
    xArrTenpo = split(Request("hidTenpoTbl"),",")
    For xIntIdx = 0 To Ubound(xArrTenpo)
      xStrTenpo = split(xArrTenpo(xIntIdx),":")
      If(CStr(Trim(xStrTenpo(1))) = CStr(apIntTenpoCd)) Then
        apStrSelTenpo = xStrTenpo(0)
        apStrSelTenpoIdx = xStrTenpo(0)
        Exit For
      End If
    Next
   End If

   '当年期間FROM
   If Request("hidKessanM") = 12 Or Cint(Request("hidNendoFlg")) = 1 Then 
     xStrMM = Format(Cint(apStrSelNendo) & "/" & Request("hidKessanM"),"yyyy/mm")
   Else
     xStrMM = Format(Cint(apStrSelNendo) + 1  & "/" & Request("hidKessanM"),"yyyy/mm")
   End If
   xStrMM =  Format(dateadd("m",-11,xStrMM),"yyyy/mm")
   
   '---*---*---明細テーブル作成---*---*---
   Erase apArrMeisaiTbl
   Redim apArrMeisaiTbl(10,12)
   
   xIntIdx = 0
   Do
     If xIntIdx = 12 Then
       Exit Do
     End If
     '前年月度
     apArrMeisaiTbl(0,xIntIdx) = Left(DateAdd("yyyy",-1,xStrMM & "/01") ,7)
     '当年月度
     apArrMeisaiTbl(1,xIntIdx) = xStrMM
     '前年予算
     apArrMeisaiTbl(2,xIntIdx) = "0"
     '前年実績
     apArrMeisaiTbl(3,xIntIdx) = "0"
     '前年達成率
     apArrMeisaiTbl(4,xIntIdx) = "0.00"
     '当年予算
     apArrMeisaiTbl(5,xIntIdx) = "0"
     '前年予算比
     apArrMeisaiTbl(6,xIntIdx) = "0.00"
     '構成比
     apArrMeisaiTbl(7,xIntIdx) = "0.00"
     '当年値引予算
     apArrMeisaiTbl(8,xIntIdx) = 0
     '前年値引予算
     apArrMeisaiTbl(9,xIntIdx) = 0
     '前年値引予算比
     apArrMeisaiTbl(10,xIntIdx) = "0.00"
     
     xStrMM = Left(DateAdd("m",1,xStrMM & "/01") ,7)
     xIntIdx = xIntIdx + 1
   Loop
   
   '---*---*---合計エリアのクリア---*---*---
   '月
   apArrMeisaiTbl(0,12) = "合計"
   apArrMeisaiTbl(1,12) = "合計"
   '前年予算
   apArrMeisaiTbl(2,12) = 0
   '前年実績
   apArrMeisaiTbl(3,12) = 0
   '前年達成率
   apArrMeisaiTbl(4,12) = "0.00"
   '当年予算
   apArrMeisaiTbl(5,12) = 0
   '前年予算比
   apArrMeisaiTbl(6,12) = "0.00"
   '合計・構成比
   apArrMeisaiTbl(7,12) = "　"
   '当年値引予算
   apArrMeisaiTbl(8,12) = 0
   '前年値引予算
   apArrMeisaiTbl(9,12) = 0
   '前年値引予算比
   apArrMeisaiTbl(10,12) = "0.00"
   
   afGetInitData = True

End Function
   
Sub asGetM_Data()
'************************************************************************
'*  関数名　　: asGetM_Data() 
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntIdx
  
  'DB接続
  If Not cfConnectDatabase Then
    apIntDefault_ErrCd = 99
    Exit Sub
  End If
  
  '業態情報取得
  If Not afGetGyotai() Then
    Exit Sub
  End If
  
  '---*---*---BKデータ判定---*---*---
  
  '年別売上予算F
  If Not cfIsRegistableJissekiTable("A_年別売上予算F", apStrNendo, apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 5
    Exit Sub
  End If
  
  '月別売上予算F
  If Not cfIsRegistableJissekiTable("A_月別売上予算F", apArrMeisaiTbl(1,0), apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 5
    Exit Sub
  End If
  
  '---*---*---BKデータ判定---*---*---
  
  '年間予算取得
  If Not afGetNenYosan() Then
    Exit Sub
  End If
  '前年実績取得
  If Not afGetJisseki() Then
    Exit Sub
  End If
  '前年予算・当年予算取得
  If Not afGetYosan() Then
    Exit Sub
  End If
  '月別売上比率店舗単位取得
  If Not afGetHirituTenpo() Then
    '月別売上比率取得
    If Not afGetHiritu() Then
      Exit Sub
    End If
  End If

  'データ作成
  Call asGetData()
  
	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Session("PROCID") = "TAF240" Then
		If Not cfCheckUseFunction_t("TAF260", False) Then	'日別予算入力
			apstrHibetuLinkFlg = "1"
		End if
	ElseIf Session("PROCID") = "TAF244" Then
		If Not cfCheckUseFunction_t("TAF264", False) Then	'日別予算入力(値引)
			apstrHibetuLinkFlg = "1"
		End if
	End If
	If Not cfCheckUseFunction_t("TAF250", False) Then		'月別比率入力
		apstrHirituLinkFlg = "1"
	End if

End Sub

Function afGetGyotai()
'************************************************************************
'*  関数名　　: Function afGetGyotai() 
'*  機能概要　: 業態情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
  Dim xStrSQL       'SQL文
  Dim xArrData()      '業態データ
  Dim xIntCnt       'データ件数
  
  On Error Resume Next
  
  afGetGyotai = False
  
  xStrSQL = "SELECT"
  xStrSQL = xStrSQL & " M_業態.業態名称,M_業態.業態CD"
  xStrSQL = xStrSQL & " FROM M_業態"
  xStrSQL = xStrSQL & " INNER JOIN M_店舗"
  xStrSQL = xStrSQL & " ON M_業態.業態CD = M_店舗.業態CD"
  xStrSQL = xStrSQL & " AND M_業態.企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " WHERE M_業態.企業CD =" & apLngKigyoCd
  xStrSQL = xStrSQL & " AND M_店舗.店舗CD =" & apIntTenpoCd
  xStrSQL = xStrSQL & " AND M_店舗.店舗区分 = 0"
 
   afGetGyotai = cfMkArraySearchData(xStrSQL,xIntCnt,xArrData,False)
   
   Select Case afGetGyotai
   Case SQL_SUCCESS
     apStrGyotaiName = xArrData(0,0)
     apIntGyotaiCd = apLngKigyoCd & xArrData(1,0)
   Case SQL_DATA_NONE,SQL_NG
     apIntDefault_ErrCd = SQL_NG
     Call csOutputLogTxt(err.number, "afGetGyotai(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
     Exit Function
   End Select

   afGetGyotai = True
   
End Function

Function afGetNenYosan()
'************************************************************************
'*  関数名　　: Function afGetNenYosan() 
'*  機能概要　: 年間予算データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
  Dim xStrSQL       'SQL文

  On Error Resume Next
  
  afGetNenYosan = False
  
  If apStrRdoJyoken = "1" Then
    xStrSQL = "SELECT 金額"
  Else
    xStrSQL = "SELECT 客数"
  End If
  
  xStrSQL = xStrSQL & " FROM " & cfGetJissekiDataSubQuery("A_年別売上予算F", apStrSelNendo, apStrSelNendo, "0", apLngKigyoCd, Session("LogonId"), 0, apLngKigyoCd, apStrSelTenpoIdx , "", False)
  xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
  xStrSQL = xStrSQL & " AND 店舗CD = " & apIntTenpoCd
  xStrSQL = xStrSQL & " AND 売上年度 = " & apStrSelNendo 
  
  afGetNenYosan = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---ＷＫ領域へデータ格納--*---*---
  Select Case afGetNenYosan
  Case SQL_SUCCESS
    If apStrRdoJyoken = "1" Then
      apCurNenYosan = Ccur(apArrDataTbl(0,0))
    Else
      apCurNenYosan = apArrDataTbl(0,0)
    End If
  Case SQL_DATA_NONE
    apCurNenYosan = 0
  Case SQL_NG
    apCurNenYosan = 0
    Call csOutputLogTxt(err.number, "afGetNenYosan(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  End Select

  afGetNenYosan = True

End Function

Function afGetHirituTenpo()
'************************************************************************
'*  関数名　　: Function afGetHirituTenpo()
'*  機能概要　: 月別売上比率店舗単位データ取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
   Dim xIntIdx       '添字
   Dim xSql       'SQL文

   afGetHirituTenpo = False

   If Session("Wk_ComType") = "4" Then
     aplngTenpoCd = apIntTenpoCd
    End If

   If aplngTenpoCd <> "" Then
  
   xSql = "SELECT"
   For xIntIdx = 1 To 12 Step 1
     If xIntIdx > 1 Then
       xSql = xSql & ","
     End If
     If apStrRdoJyoken = "1" Then
       xSql = xSql & " 月金額比率" & xIntIdx 
     Else
       xSql = xSql & " 月客数比率" & xIntIdx 
     End If
   Next
   xSql = xSql & " FROM M_月別売上比率_店舗単位,M_店舗"
   xSql = xSql & " WHERE M_月別売上比率_店舗単位.企業CD = " & Session("wk_ComCD")
   xSql = xSql & " AND M_月別売上比率_店舗単位.店舗CD = M_店舗.店舗CD"
   xSql = xSql & " AND M_月別売上比率_店舗単位.年度 = " & apStrSelNendo
   xSql = xSql & " AND M_月別売上比率_店舗単位.企業CD = M_店舗.企業CD"
   xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
   
   afGetHirituTenpo = cfMkArraySearchData(xSql,apIntDataCnt,apArrDataTbl,False)
   
   '--*---*---データ格納---*---*---
   Erase apArrHirituTbl
   
   Redim apArrHirituTbl(12)

   Select Case afGetHirituTenpo
   Case SQL_SUCCESS
     apIntHirituCnt = apIntDataCnt
     apArrHirituTbl(12) = 0.00
     For xIntIdx = 0 To 11 Step 1
       '比率
       apArrHirituTbl(xIntIdx) = apArrDataTbl(xIntIdx,0)
       '比率合計
       apArrHirituTbl(12) = Ccur(apArrHirituTbl(12)) + Ccur(apArrDataTbl(xIntIdx,0))
     Next
     If Cint(apArrHirituTbl(12)) = 0 Then
       apBlnImgHaibunVisible = "false"
     Else
       apBlnImgHaibunVisible = "true"
     End If
   Case SQL_DATA_NONE
     afGetHirituTenpo = False
     Exit Function
   Case SQL_NG
     Call csOutputLogTxt(err.number, "afGetHirituTenpo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",P_CON_LOG_NAME) 
     apIntDefault_ErrCd = SQL_NG
     Exit Function
   End Select
   
   afGetHirituTenpo = True

   End If

End Function

Function afGetHiritu()
'************************************************************************
'*  関数名　　: Function afGetHiritu() 
'*  版数　　　: 001
'*  機能概要　: 月別売上比率データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
   Dim xIntIdx       '添字
   Dim xStrSQL       'SQL文

   afGetHiritu = False

   xStrSQL = "SELECT"
   For xIntIdx = 1 To 12 Step 1
     If apStrRdoJyoken = "1" Then
       xStrSQL = xStrSQL & " 月金額比率" & xIntIdx 
     Else
       xStrSQL = xStrSQL & " 月客数比率" & xIntIdx 
     End If
     If xIntIdx <> 12 Then
       xStrSQL = xStrSQL & ","
     Else
       xStrSQL = xStrSQL & " "
     End If
   Next
   xStrSQL = xStrSQL & " FROM M_月別売上比率,M_店舗"
   xStrSQL = xStrSQL & " WHERE M_月別売上比率.企業CD = " & Session("wk_ComCD")
   xStrSQL = xStrSQL & " AND M_月別売上比率.業態CD = M_店舗.業態CD"
   xStrSQL = xStrSQL & " AND M_月別売上比率.年度 = " & apStrSelNendo
   xStrSQL = xStrSQL & " AND M_月別売上比率.企業CD = M_店舗.企業CD"
   xStrSQL = xStrSQL & " AND M_店舗.店舗CD = " & apIntTenpoCd
   
   afGetHiritu = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
   
   '--*---*---データ格納---*---*---
   Erase apArrHirituTbl
   
   Redim apArrHirituTbl(12)
   
   Select Case afGetHiritu
   Case SQL_SUCCESS
     apIntHirituCnt = apIntDataCnt
     apArrHirituTbl(12) = 0.00
     For xIntIdx = 0 To 11 Step 1
       '比率
       apArrHirituTbl(xIntIdx) = apArrDataTbl(xIntIdx,0)
       '比率合計
       apArrHirituTbl(12) = Ccur(apArrHirituTbl(12)) + Ccur(apArrDataTbl(xIntIdx,0))
     Next
     If Cint(apArrHirituTbl(12)) = 0 Then
       apBlnImgHaibunVisible = "false"
     Else
       apBlnImgHaibunVisible = "true"
     End If
   Case SQL_DATA_NONE
     apIntHirituCnt = 0
     For xIntIdx = 0 To 12 Step 1
       apArrHirituTbl(xIntIdx) = 0.00
     Next
     apBlnImgHaibunVisible = "false"
   Case SQL_NG
     Call csOutputLogTxt(err.number, "afGetHiritu(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
     apIntDefault_ErrCd = SQL_NG
     Exit Function
   End Select
   
   afGetHiritu = True

End Function

Function afGetJisseki()
'************************************************************************
'*  関数名　　: afGetJisseki() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_月別売上F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
   Dim xIntIdx       '添字
   Dim xIntIdy       '添字
   Dim xStrSQL       'SQL文
   
   afGetJisseki = False 
   
   On Error Resume Next
   
   If apStrRdoJyoken = "1" Then
     xStrSQL = "SELECT 売上年月,純売上 "
   Else
     xStrSQL = "SELECT 売上年月,客数 "
   End If
   
   xStrSQL = xStrSQL & " FROM " & cfGetJissekiDataSubQuery("A_月別売上F", apArrMeisaiTbl(0,0), apArrMeisaiTbl(1,11), "0", apLngKigyoCd, Session("LogonId"), 0, apLngKigyoCd, apStrSelTenpoIdx , "", False)
   xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
   xStrSQL = xStrSQL & " AND 店舗CD = " & apIntTenpoCd & " AND ("
   For xIntIdx = 0 To 11 Step 1
     If xIntIdx = 11 Then
       xStrSQL = xStrSQL & "売上年月 = '" & apArrMeisaiTbl(0,xIntIdx) & "') "
     Else
       xStrSQL = xStrSQL & "売上年月 = '" & apArrMeisaiTbl(0,xIntIdx) & "' Or "
     End If
   Next
   
   afGetJisseki = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
   
   '--*---*---データ格納--*---*---
   Select Case afGetJisseki
   Case SQL_SUCCESS
     For xIntIdx = 0 To apIntDataCnt - 1 Step 1
       For xIntIdy = 0 To 11 Step 1
         If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(0,xIntIdy) Then
           '前年実績
           apArrMeisaiTbl(3,xIntIdy) = apArrDataTbl(1,xIntIdx)
           '前年達成率
           If Ccur(apArrMeisaiTbl(2,xIntIdy)) <> 0 Then
             apArrMeisaiTbl(4,xIntIdy) = Formatnumber(Ccur(apArrDataTbl(1,xIntIdx)) / Ccur(apArrMeisaiTbl(2,xIntIdy)) * 100,2,0,0,0)
           End If
           '前年実績合計
           apArrMeisaiTbl(3,12) = Ccur(apArrMeisaiTbl(3,12)) + Ccur(apArrDataTbl(1,xIntIdx))
           Exit For
         End If
       Next
     Next
   Case SQL_NG
     Call csOutputLogTxt(err.number, "afGetJisseki(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)    
     apIntDefault_ErrCd = SQL_NG
     Exit Function   
   End Select
   
   afGetJisseki = True
   
End Function

Function afGetYosan()
'************************************************************************
'*  関数名　　: afGetYosan() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_月別売上予算F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx         '添字
  Dim xIntIdy         '添字
  Dim xStrSql         'SQL文
  Dim xStrRadioValue  '検索条件（金額or客数）         
  
  If apStrRdoJyoken = "1" Then
    xStrSql = "SELECT 売上年月,金額,値引金額 "
  Else
    xStrSql = "SELECT 売上年月,客数 "
  End If
  
  'エラー時も次のステップへ進む
  On Error Resume Next
  
  xStrSql = xStrSql & " FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F", apArrMeisaiTbl(0,0), apArrMeisaiTbl(1,11), "0", apLngKigyoCd, Session("LogonId"), 0, apLngKigyoCd, apStrSelTenpoIdx , "", False)
  xStrSql = xStrSql & " WHERE 企業CD = " & Session("wk_ComCD")
  xStrSql = xStrSql & " AND 店舗CD = " & apIntTenpoCd & " AND ("
  For xIntIdx = 0 To 11 Step 1
    If xIntIdx = 11 Then
      xStrSql = xStrSql & "売上年月 = '" & apArrMeisaiTbl(0,xIntIdx) & "' OR "
      xStrSql = xStrSql & "売上年月 = '" & apArrMeisaiTbl(1,xIntIdx) & "' ) "
    Else
      xStrSql = xStrSql & "売上年月 = '" & apArrMeisaiTbl(0,xIntIdx) & "' OR "
      xStrSql = xStrSql & "売上年月 = '" & apArrMeisaiTbl(1,xIntIdx) & "' OR "
    End If
  Next
  
  afGetYosan = cfMkArraySearchData(xStrSql,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---データ格納--*---*---
  Select Case afGetYosan
  Case SQL_SUCCESS
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      For xIntIdy = 0 To 11 Step 1
        If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(0,xIntIdy) Then
          '前年予算
          apArrMeisaiTbl(2,xIntIdy) = apArrDataTbl(1,xIntIdx)
          '前年予算合計
          apArrMeisaiTbl(2,12) = Ccur(apArrMeisaiTbl(2,12)) + Ccur(apArrDataTbl(1,xIntIdx))
          
          If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then
            '前年値引金額
            apArrMeisaiTbl(8,xIntIdy) = apArrDataTbl(2,xIntIdx)
            '前年値引金額合計
            apArrMeisaiTbl(8,12) = Ccur(apArrMeisaiTbl(8,12)) + Ccur(apArrDataTbl(2,xIntIdx))
          End If
        End If
        If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(1,xIntIdy) Then
          '当年予算
          apArrMeisaiTbl(5,xIntIdy) = Ccur(apArrDataTbl(1,xIntIdx))
          '当年予算合計
          apArrMeisaiTbl(5,12) = Ccur(apArrMeisaiTbl(5,12)) + Ccur(apArrDataTbl(1,xIntIdx))
          
          If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then
            '当年値引金額
            apArrMeisaiTbl(9,xIntIdy) = apArrDataTbl(2,xIntIdx)
            '当年値引金額合計
            apArrMeisaiTbl(9,12) = Ccur(apArrMeisaiTbl(9,12)) + Ccur(apArrDataTbl(2,xIntIdx))
          End If
        End If
      Next
    Next
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetYosan(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)  
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  End Select
  
  afGetYosan = True
  
End Function

Sub asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/13 Ver 1.0.0 版数を001とする  by 橋本
'************************************************************************
  Dim xIntIdx       '添字
  
  For xIntIdx = 0 To 12 Step 1
  
    '前年達成率
    If Ccur(apArrMeisaiTbl(2,xIntIdx)) <> 0 Then
      apArrMeisaiTbl(4,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(3,xIntIdx)) / Ccur(apArrMeisaiTbl(2,xIntIdx)) * 100,2,0,0,0) 
    End If
    '前年予算比
    If Ccur(apArrMeisaiTbl(2,xIntIdx)) <> 0 Then
      apArrMeisaiTbl(6,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(5,xIntIdx)) / Ccur(apArrMeisaiTbl(2,xIntIdx)) * 100,2,0,0,0) 
    End If
    '構成比
    If Ccur(apArrMeisaiTbl(5,12)) <> 0 Then
      apArrMeisaiTbl(7,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(5,xIntIdx)) / Ccur(apArrMeisaiTbl(5,12)) * 100, 2,0,0,0)  
    End If
    '割引予算
    If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then
      '前年割引予算比
      If Ccur(apArrMeisaiTbl(8,xIntIdx)) <> 0  And Ccur(apArrMeisaiTbl(9,xIntIdx)) <> 0 Then
        apArrMeisaiTbl(10,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(9,xIntIdx)) / Ccur(apArrMeisaiTbl(8,xIntIdx)) * 100, 2,0,0,0) 
      End If 
      
      '当年値引予算
      apArrMeisaiTbl(9,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(9,xIntIdx)),1,,,0)
      
      '前年値引予算
      apArrMeisaiTbl(8,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(8,xIntIdx)),1,,,0)
    End If
  Next
  
  '合計・構成比
  apArrMeisaiTbl(7,12) = "　"
  
End Sub

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'*            : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'************************************************************************
  '検索画面用Javascript作成
  Call asCreateMeisaiJavascript

  If apStrSelTenpoName = "" Then
    apStrSelTenpoName = apstrTenpoName
  End If
  
  Dim xIntIdx       '添字
  Dim xTblWidth
  Dim xColWidth
  Dim xYosanDiff    '年間予算の差
  Dim xYosanHiritu  '年間予算の比率
  Dim xYosanLabel
  
  If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then
    xTblWidth = "970px"
    xColWidth = "90px"
  Else
    xTblWidth = "700px"
    xColWidth = "100px"
  End If
  
  '年間予算の差
  xYosanDiff = Formatnumber((Ccur(apArrMeisaiTbl(5,12)) - Ccur(apCurNenYosan)),0,-1,0,-1)
  Do While Len(xYosanDiff) < 13
    xYosanDiff = " " & xYosanDiff
  Loop
  xYosanDiff = replace(xYosanDiff," ","&nbsp;")
  '年間予算の比率
  If apArrMeisaiTbl(5,12) <> "0" And apCurNenYosan <> "0" Then
    xYosanHiritu = Formatnumber(((Ccur(apArrMeisaiTbl(5,12)) / Ccur(apCurNenYosan)) * 100),1,-1,0,0)
  End If
  If xYosanHiritu = 0 Then
    xYosanHiritu = "0.0"
  End If
  Do While Len(xYosanHiritu) < 6
    xYosanHiritu = " " & xYosanHiritu
  Loop
  xYosanHiritu = replace(xYosanHiritu," ","&nbsp;")
  If apStrRdoJyoken = "1" Then
    xYosanLabel = "金額"
  Else
    xYosanLabel = "客数"
  End If

    
%>
 <script Language="JavaScript">
 <!--
   /**
    * 初期ロード処理
    */
   $(document).ready(function()
   {
     // 年予算配分ボタン表示制御
     <% If apBlnImgHaibunVisible Then %>
     $("#imgDistribution").css("visibility","visible");
     <% Else %>
     $("#imgDistribution").css("visibility","hidden");
     <% End If %>
   });
 -->
 </script>
 <div style="width:<%= xTblWidth %>">
   <div class="divKensakuJyoken" style="width:700px">
     <table>
       <tr>
         <td nowrap class="cell_left" width="90px">
           対象年度　： 
         </td>
         <td class="cell_left" width="90px">
           <%= apStrSelNendo %>年度
         </td>
         <% If Session("Wk_ComType") = "3" Then %>
         <td nowrap class="cell_left" width="70px">
           店舗名　： 
         </td>
         <td class="cell_left" width="270px">
           <%= apStrSelTenpoName %>
         </td>
         <% End If %>
         <td nowrap class="cell_left" width="90px">
           検索条件　： 
         </td>
         <td class="cell_left" width="90px">
           <%= apStrRdoJyokenName %>
         </td>
       </tr>
     </table>
   </div>
   <br>
   <form id="frmMeisai" name="frmMeisai"action="default.asp" method="post">
     <table width="700px">
       <tr>
         <td nowrap class="cell_left">
         <% If Session("Wk_ComType") = "3" Then %>
           <% If apstrHirituLinkFlg = "1" Then %>
           <% Else %>
           <a href="javascript:asjLinkClick()"><%= P_CON_LINK %></a>
           <% End If %>
         <% End If %>
         </td>
         <td nowrap class="cell_header cell_center">
           年間予算
         </td>
         <td nowrap class="cell_field cell_center">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
               <input type="text" value="<%= FormatNumber(Ccur(apCurNenYosan),0,-1,0,-1) %>" id="txtNenYosan" name="txtNenYosan" class="txt_right"
                      maxlength="11" onBlur="afjChkNenYosan()" onfocus="this.focus()" style="width:83px">&nbsp;&nbsp;年間予算との差（<% cwStr(xYosanLabel) %>：
               <label id="idNenYosanhi">
               <%= xYosanDiff %>
               </label>
               &nbsp;比率：
               <label id="idNenYosanRitu">
               <%= xYosanHiritu %>
               </label>
               %）
            <% Else %>
                <div class="clearfix"> 

                    <div id="lblNenYosan" class="numberArea" style="display:inline-block;width:83px;height:20px;text-align:right"><% cwStr(FormatNumber(Ccur(apCurNenYosan),0,-1,0,-1))%></div> 
                    <input type="hidden" id="txtNenYosan" name="txtNenYosan"  value="<% cwStr(apCurNenYosan) %>" /> 
                    <div style="display:inline-block;">&nbsp;&nbsp;年間予算との差（<% cwStr(xYosanLabel) %>：
                       <label id="idNenYosanhi">
                       <%= xYosanDiff %>
                       </label>
                       &nbsp;比率：
                       <label id="idNenYosanRitu">
                       <%= xYosanHiritu %>
                       </label>
                       %）
                    </div>
                </div> 
            <% End If %>


         </td>
         <td class="cell_right">
           <img src="<%= G_CON_IMG_BTN_NENYOSAN %>" id="imgDistribution" name="btnDistribution" alt="年予算配分" class="img_hidden img_button" onclick="afjYosanFuriwake();afjCheckProc();">
         </td>
       </tr>
     </table>
     <br>
     <table id="tblMain" class="tbl_radius tbl_shadow tbl_border" style="width:<%= xTblWidth %>">
       <colgroup>
         <col width="50px">
         <col width=<%= xColWidth %>>
         <col width=<%= xColWidth %>>
         <col width=<%= xColWidth %>>
         <col width=<%= xColWidth %>>
         <col width=<%= xColWidth %>>
         <col width=<%= xColWidth %>>
         <% If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then %>
         <col width="120px">
         <col width="110px">
         <col width="100px">
         <% End If%>
       </colgroup>
       <tr>
         <td width="50px" class="cell_header cell_center">月</td>
         <% If apStrRdoJyoken = "1" Then %>
         <td nowrap class="cell_header cell_center">
           前年予算金額
         </td>
         <td nowrap class="cell_header cell_center">
           前年実績金額
         </td>
         <td nowrap class="cell_header cell_center">
           前年達成率
         </td>
         <td nowrap class="cell_header cell_center">
           当年予算金額
         </td>
         <% Else%>
         <td nowrap class="cell_header cell_center">
           前年予算客数
         </td>
         <td nowrap class="cell_header cell_center">
           前年実績客数
         </td>
         <td nowrap class="cell_header cell_center">
           前年達成率
         </td>
         <td nowrap class="cell_header cell_center">
           当年予算客数
         </td>
         <% End If%>
         <td nowrap class="cell_header cell_center">
           前年予算比
         </td>
         <td nowrap class="cell_header cell_center">
           構成比
         </td>
         <% '値引予算%>
         <% If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then %>
         <td nowrap class="cell_header cell_center">
           前年値引予算金額
         </td>
         <td nowrap class="cell_header cell_center">
           当年値引予算金額
         </td>
         <td nowrap class="cell_header cell_center">
           前年値引予算比
           </td>
         <% End If%>
       </tr>
       <tr>
         <td class="cell_header cell_center">合計</td>       
         <td id="idSumZenYosan" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(2,12),0,-1,0,-1) %>
         </td>
         <td id="idSumZenJisseki" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(3,12),0,-1,0,-1) %>
         </td>
         <td id="idSumZenTasseiritu" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(4,12),2,-1,0,0) %>%
         </td>
         <td id="idSumTouYosan" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(5,12),0,-1,0,-1) %>
         </td>
         <td id="idSumZenYosanhi" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(6,12),2,-1,0,0) %>%
         </td>
         <td id="idSumKoseihi" class="cell_field cell_right">
         <%= apArrMeisaiTbl(7,12) %>
         </td>
         <% '値引予算 %>
         <% If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then %>
         <td id="idSumZenNebikiYosan" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(8,12),0,-1,0,-1) %>
         </td>
         <td id="idSumNebikiYosan" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(9,12),0,-1,0,-1) %>
         </td>
         <td id="idSumZenNebikiYosanhi" class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(10,12),2,-1,0,0) %>%
         </td>
         <% End If %>
       </tr>
       <% For xIntIdx = 0 To 11 Step 1%>
       <tr>
         <td nowrap width="50px" class="cell_field cell_center">
           <% if apstrHibetuLinkFlg = "1" then %>
           <%=Formatnumber(Right(apArrMeisaiTbl(1,xIntIdx),2),0,-1,0,-1)%>月
           <% else %>
           <a href="javascript:asjMonthLinkClick(<%=xIntIdx%>)"><%=Formatnumber(Right(apArrMeisaiTbl(1,xIntIdx),2),0,-1,0,-1)%>月</a>
		   <% end if %>
           <input type="hidden" name="hidNengetudo" value="<%= apArrMeisaiTbl(1,xIntIdx) %>">
         </td>
         <td class="cell_field cell_right" id="idZenYosan">
         <%= Formatnumber(apArrMeisaiTbl(2,xIntIdx),0,-1,0,-1) %>
         </td>
         <td class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(3,xIntIdx),0,-1,0,-1) %>
         </td>
         <td class="cell_field cell_right">
         <%= Formatnumber(apArrMeisaiTbl(4,xIntIdx),2,-1,0,0) %>%
         </td>
         <td class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
               <input type="text" id="txtTouYosan<%=xIntIdx%>" name="txtTouYosan"  maxlength=11 style="width:83px;height:20px;text-align:right"
                      value="<%= Formatnumber(apArrMeisaiTbl(5,xIntIdx),0,-1,0,-1)%>"
                      onBlur="afjTouYosanProc(<%=xIntIdx%>);" onfocus="this.focus();">
            <% Else %>
                <div class="clearfix"> 
                    <div id="lblTouYosan<%=xIntIdx%>" class="numberArea" style="width:83px;height:20px;text-align:right"><% cwStr(FormatNumber(apArrMeisaiTbl(5,xIntIdx),0,-1,0,-1))%></div> 
                    <input type="hidden" id="txtTouYosan<%=xIntIdx%>" name="txtTouYosan"  value="<% cwStr(apArrMeisaiTbl(5,xIntIdx)) %>" /> 
                </div> 
            <% End If %>

         </td>
         <td class="cell_field cell_right" id="idZenYosanhi">
         <%= Formatnumber(apArrMeisaiTbl(6,xIntIdx),2,-1,0,0) %>%
         </td>
         <td class="cell_field cell_right" id="idKoseihi">
         <%= Formatnumber(apArrMeisaiTbl(7,xIntIdx),2,-1,0,0) %>%
         </td>
         <% If Session("PROCID") = "TAF244" And apStrRdoJyoken = "1" Then %>
         <% '値引予算 %>
         <td class="cell_field cell_right" id="idZenNebikiYosan">
         <%=Formatnumber(apArrMeisaiTbl(8,xIntIdx),0,-1,0,-1) %>
         </td>
         <td class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
           <input type="text" id="txtNebikiYosan<%=xIntIdx%>" name="txtNebikiYosan"  maxlength=11 style="width:100px;height:20px;text-align:right"
                  value="<%=Formatnumber(apArrMeisaiTbl(9,xIntIdx),0,-1,0,-1) %>"
                  onBlur="afjNebikiYosanProc(<%=xIntIdx%>);" onfocus="this.focus();">
            <% Else %>
                <div class="clearfix" style="float:right"> 
                    <div id="lblNebikiYosan<%=xIntIdx%>" class="numberArea" style="width:83px;height:20px;text-align:right"><% cwStr(FormatNumber(apArrMeisaiTbl(9,xIntIdx),0,-1,0,-1))%></div> 
                    <input type="hidden" id="txtNebikiYosan<%=xIntIdx%>" name="txtNebikiYosan"  value="<% cwStr(FormatNumber(apArrMeisaiTbl(9,xIntIdx),0,-1,0,-1)) %>" /> 
                </div> 
            <% End If %>
         </td>
         <td class="cell_field cell_right" id="idZenNebikiYosanhi">
         <%=Formatnumber(apArrMeisaiTbl(10,xIntIdx),2,-1,0,0) %>%
         </td>           
         <% End If%>
       <% Next %>
       </tr>
       <input type="hidden" name="selNendo" value="<%= apStrSelNendo %>">
       <input type="hidden" name="rdoJyoken" value="<%= apStrRdoJyoken %>">
       <input type="hidden" name="hidTenpoTbl" value="<%= Request("hidTenpoTbl") %>">
       <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
       <input type="hidden" name="hidKessanD" value="<%= apStrKessAND %>">
       <input type="hidden" name="hidNendoFlg" value="<%= apIntNEndoFlg %>">
       <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
       <input type="hidden" id="hidSelTenpo" name="hidSelTenpo" value="<%= apStrSelTenpo %>">
       <input type="hidden" id="hidSelTenpoIdx" name="hidSelTenpoIdx" value="<%= apStrSelTenpoIdx %>">
       <input type="hidden" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
       <input type="hidden" name="hidSearchDispFlg" value="1">
       <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
       <input type="hidden" name="hidSelGyotaiCd" value="<%= apIntGyotaiCd %>">
       <input type="hidden" name="hidSelGyotaiName" value="<%= apStrGyotaiName %>">
       <input type="hidden" id="selGyotaiList" name="selGyotaiList">
       <input type="hidden" name="hidInputChk" value="0">
       <input type="hidden" name="hidChkRow">
       <% 'リセット用hidden項目 %>
       <input type="hidden" name="hidResetTenpoIdx" value="<%= apIntResetTenpoIdx %>">
       <input type="hidden" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
       <input type="hidden" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
       <% 'ドリルダウン用hidden項目 %>
       <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
       <%'セッションチェック用hidden項目 %>
       <% Call csSessionCheck_hiddenHtml() %>
     </table>
  </form>
</div>
<%
Dim apIdx               '添字
Dim apIdy               '添字
Dim apStrData           ' 
%>
<script Language="JavaScript">
<!--

var xIdx;                            //添字
var xWkData;                         //ＷＫ領域
var xLen;                            //Ｌｅｎｇｔｈ
var xStr;                            //文字格納領域
var xArrMeisaiTbl = new Array(12);   //明細テーブル
var xArrHirituTbl = new Array(12);   //比率テーブル

   
   //明細テーブル確保
   for (xIdx = 0; xIdx<=12; xIdx++){
       xArrMeisaiTbl[xIdx] = new Array(10);
   }
   <%
   For apIdx = 0 to 10 step 1
       For apIdy = 0 to 12 step 1
           apStrData = apArrMeisaiTbl(apIdx,apIdy)
           %>
               xArrMeisaiTbl[<%=apIdx%>][<%=apIdy%>] = "<%= apStrData %>";
           <%
       Next
   Next
   %>
   
   //比率テーブル確保
   <%
   For apIdx = 0 to 12 step 1
       apStrData = apArrHirituTbl(apIdx)
   %>
       xArrHirituTbl[<%=apIdx%>] = "<%= apStrData%>";
   <%
   Next
   %>
   -->
   </script>
<%
End Sub

Function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  機能概要　: 明細データの登録、更新
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: Rev 11.6.13 新規作成 by 橋本
'************************************************************************
  Dim xIntRecCont     '
  Dim xCurYosan       '当月予算格納領域
  Dim xCurNebikiYosan '値引予算格納領域
  Dim xStrNengetudo   '年月度格納領域
  Dim xIntIdx         '添字
  Dim xStrSQL         'SQL文
   
  On Error Resume Next

  afDataTouroku = False
   
  '--*---*---データ取得---*---*---
  xCurYosan = split(Request("txtTouYosan")," ")           '予算
  xStrNengetudo = split(Request("hidNengetudo"),",")      '年月度
  xCurNebikiYosan = split(Request("txtNebikiYosan")," ")  '値引
   
  '店舗ログインでない場合
  If Session("Wk_ComType") <> "4" Then
    '店舗コード
    apIntTenpoCd = Request("hidSelTenpoCd")
  End If
   
  'データベース接続
  Call cfConnectDatabase
   
  '---*---*---BKデータ判定---*---*---
   
  '年別売上予算F
  If Not cfIsRegistableJissekiTable("A_年別売上予算F", apStrSelNendo, apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 4
    Exit Function
  End If
   
  '月別売上予算F
  If Not cfIsRegistableJissekiTable("A_月別売上予算F", xStrNengetudo(0), apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 4
    Exit Function
  End If
   
  '---*---*---BKデータ判定---*---*---
  
  'トランザクション
  objConn.BeginTrans      
   
  '---------------------------------------------A_月別売上予算Fへの登録更新処理
  For xIntIdx = 0 To 11 Step 1 
   
   '--*---*---データ検索---*---*---
   'SQL文作成
   xStrSQL = "SELECT 企業CD FROM A_月別売上予算F"
   xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
   xStrSQL = xStrSQL & " AND 店舗CD = " & aplngTenpoCd
   xStrSQL = xStrSQL & " AND 売上年月 = '" & trim(xStrNengetudo(xIntIdx)) & "'"
       
   objRS.Open xStrSQL,objConn,3
       
   If err<>0 Then
     'ロールバック
     objConn.RollbackTrans   
     Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)
     apIntDefault_ErrCd = SQL_NG
     Exit Function
   End If
   
   If objRS.eof Then
     '--*---*---登録処理---*---*---
     xStrSQL = "INSERT INTO A_月別売上予算F"
     xStrSQL = xStrSQL & " (企業CD,店舗CD,売上年月,売上年度,金額,値引金額,"
     xStrSQL = xStrSQL & "客数,売上件数,ﾕｰｻﾞID,更新日付"
     xStrSQL = xStrSQL & ") VALUES ("
     xStrSQL = xStrSQL & Session("wk_ComCD") & ","
     xStrSQL = xStrSQL & aplngTenpoCd & ","
     xStrSQL = xStrSQL & "'" & trim(xStrNengetudo(xIntIdx)) & "',"
     xStrSQL = xStrSQL & apStrSelNendo & ","
     If apStrRdoJyoken = "1" Then
       xStrSQL = xStrSQL & Ccur(trim(xCurYosan(xIntIdx))) & ","
       If Session("PROCID") <> "TAF244" Then
         xStrSQL = xStrSQL & "0,"
       Else
         xStrSQL = xStrSQL & Ccur(trim(xCurNebikiYosan(xIntIdx))) & ","
       End If
       xStrSQL = xStrSQL & "0,"
     Else
       xStrSQL = xStrSQL & "0,0,"
       xStrSQL = xStrSQL & Ccur(trim(xCurYosan(xIntIdx))) & ","
     End If
     xStrSQL = xStrSQL & "0,"
     xStrSQL = xStrSQL & "'" & Session("LogonID") & "',"
     xStrSQL = xStrSQL & "'" & cfSetDateTime() & "')"
           
     objConn.EXECUTE xStrSQL,xIntRecCont
           
     If err<>0 Then
       'ロールバック
       objConn.RollbackTrans
       Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
       apIntDefault_ErrCd = SQL_NG
       Exit Function
     End If
   Else
     '--*---*---更新処理---*---*---
     xStrSQL = "UPDATE A_月別売上予算F SET "
     If apStrRdoJyoken = "1" Then
       xStrSQL = xStrSQL & P_CON_KINGAKU & "=" &  Ccur(trim(xCurYosan(xIntIdx))) & ","
       If Session("PROCID") = "TAF244" Then
         xStrSQL = xStrSQL & P_CON_NEBIKI & "=" & Ccur(trim(xCurNebikiYosan(xIntIdx))) & ","
       End If
     Else
       xStrSQL = xStrSQL & P_CON_KYAKUSU & "=" & Ccur(trim(xCurYosan(xIntIdx))) & ","
     End If
     xStrSQL = xStrSQL & " ﾕｰｻﾞID = '" & Session("LogonID") & "',"
     xStrSQL = xStrSQL & " 更新日付 = '" & cfSetDateTime() & "' "
     xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
     xStrSQL = xStrSQL & " AND 店舗CD = " & aplngTenpoCd
     xStrSQL = xStrSQL & " AND 売上年月 = '" & trim(xStrNengetudo(xIntIdx)) & "'"
           
     objConn.EXECUTE xStrSQL,xIntRecCont
           
     If err<>0 Then
       'ロールバック
       objConn.RollbackTrans
       Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
       apIntDefault_ErrCd = SQL_NG
       Exit Function
     End If
   End If
       
   'クローズ
   objRS.close
 Next
   
 '---------------------------------------------A_年別売上予算Fへの登録更新処理
 '--*---*---データ検索---*---*---
 'SQL文作成
 xStrSQL = "SELECT 企業CD FROM A_年別売上予算F"
 xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
 xStrSQL = xStrSQL & " AND 店舗CD = " & aplngTenpoCd
 xStrSQL = xStrSQL & " AND 売上年度 = " & apStrSelNendo
       
 objRS.Open xStrSQL,objConn,3
       
 If err<>0 Then
   'ロールバック
   objConn.RollbackTrans   
   Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
   apIntDefault_ErrCd = SQL_NG
   Exit Function
 End If
   
 If objRS.eof Then
   '--*---*---登録処理---*---*---
   xStrSQL = "INSERT INTO A_年別売上予算F"
   xStrSQL = xStrSQL & " (企業CD,店舗CD,売上年度,金額,客数,"
   xStrSQL = xStrSQL & "売上件数,ﾕｰｻﾞID,更新日付"
   xStrSQL = xStrSQL & ") VALUES ("
   xStrSQL = xStrSQL & Session("wk_ComCD") & ","
   xStrSQL = xStrSQL & aplngTenpoCd & ","
   xStrSQL = xStrSQL & apStrSelNendo & ","
   If apStrRdoJyoken = "1" Then
     xStrSQL = xStrSQL & Ccur(Request("txtNenYosan")) & ","
     xStrSQL = xStrSQL & "0,"
   Else
     xStrSQL = xStrSQL & "0,"
     xStrSQL = xStrSQL & Ccur(Request("txtNenYosan")) & ","
   End If
   xStrSQL = xStrSQL & "0,"
   xStrSQL = xStrSQL & "'" & Session("LogonID") & "',"
   xStrSQL = xStrSQL & "'" & cfSetDateTime() & "')"
           
   objConn.EXECUTE xStrSQL,xIntRecCont
           
   If err<>0 Then
     'ロールバック
     objConn.RollbackTrans   
     Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
     apIntDefault_ErrCd = SQL_NG
     Exit Function
   End If
 Else
   '--*---*---更新処理---*---*---
   xStrSQL = "UPDATE A_年別売上予算F SET "
   If apStrRdoJyoken = "1" Then
     xStrSQL = xStrSQL & P_CON_KINGAKU & "=" & Ccur(Request("txtNenYosan")) & ","
   Else
     xStrSQL = xStrSQL & P_CON_KYAKUSU & "=" & Ccur(Request("txtNenYosan")) & ","
   End If
   xStrSQL = xStrSQL & " ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
   xStrSQL = xStrSQL & " 更新日付 = '" & cfSetDateTime() & "' "
   xStrSQL = xStrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
   xStrSQL = xStrSQL & " AND 店舗CD = " & aplngTenpoCd
   xStrSQL = xStrSQL & " AND 売上年度 = " & apStrSelNendo
           
   objConn.EXECUTE xStrSQL,xIntRecCont
           
   If err<>0 Then
     'ロールバック
     objConn.RollbackTrans   
     Call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)   
     apIntDefault_ErrCd = SQL_NG
     Exit Function
   End If
 End If
     
 'クローズ
 objRS.close
 
 'コミット
 objConn.CommitTrans
 
 afDataTouroku = True
   
End Function
%>