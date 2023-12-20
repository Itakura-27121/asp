<!-- meisai.asp Rev 23.11.17 -->
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 
'*  備考            :
'*  更新履歴        : Rev 11.6.24 新規作成 by 橋本
'*                  : Rev 12.11.16 iOS6,Android4対応 by 高木
'*                  : Rev 13.2.27 A_日別売上予算F.売上年度が正しく登録されないバグ修正 by 神田
'*                  : Rev 16.3.29  No.16_006 InputNumber追加対応 by 末永
'*                  : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
Dim apArrDataTbl()        'データ保存配列
Dim apArrMeisaiTbl()      'データ保存配列(明細)
Dim apArrHirituTbl()      'データ保存配列(比率)
Dim apArrSyukusaiTbl()    'データ保存配列(祝祭日)
Dim apIntMeisaiCnt        '検索結果データ件数(明細)
Dim apIntSyukusaiCnt      '検索結果データ件数(祝祭日)
Dim apIntDataCnt          '検索結果データ件数
Dim apIntHirituCnt        '検索結果データ件数(比率)
Dim apStrDate_F           '月度開始日
Dim apStrDate_T           '月度終了日
Dim apIntTenpoCd          '店舗コード
Dim apIntGyotaiCd         '業態コード
Dim apStrGyotaiName       '業態名
Dim apIntTaisyoNendo      '対象年度
Dim apCurNengetuYosan     '月間予算
Dim apBlnImgHaibunVisible '月予算配分ボタン表示フラグ
'Function afGetTenpoInfo()で取得
Dim aplngTenpoCd          '店舗CD
Dim apstrTenpoName        '店舗名称
    
Dim apstrTukibetuLinkFlg			'月別予算入力へのリンク表示有無判断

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

  If (apIntTransFlg = 1 And apStrRdoTanni = 2) Or apStrPhase = P_CON_UPDATE Or apStrBackFlg <> 0 Then
    If apStrSelTenpoIdx = "" Then
       apStrSelTenpoIdx = Request("hidSelTenpoIdx")
    End If
  Else
    apStrSelTenpoIdx = apStrSelTenpo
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
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************   
  Dim xStrMM        '月
  Dim xIntIdx       '添字   
  Dim xArrTenpo     '店舗セレクトの全値(表示順:店舗CDの形式)
  Dim xStrTenpo
  Dim xStrDate      '日
  Dim xStrSql

  afGetInitData = False
  
  If Session("PROCID") <> "TAF261" Then
  '店舗コードを取得
  If Session("Wk_ComType") = "3" Then
    xArrTenpo = split(Request("hidTenpoTbl"),",")
    For xIntIdx = 0 To Ubound(xArrTenpo)
      xStrTenpo = split(xArrTenpo(xIntIdx),":")
      '検索単位：業態で当画面に遷移時 or 検索時 or 月別予算入力から遷移 Or 戻るボタンで当画面に遷移時
      If (apIntTransFlg = 1 And apStrRdoTanni = 1) Or apStrPhase = P_CON_SEARCH Or apStrPhase = "TAF240" Or apStrPhase = "TAF244" Or apStrBackFlg <> 0 Then
        If apStrBackFlg <> 0 Then
          If CStr(Trim(xStrTenpo(0))) = CStr(apStrSelTenpoIdx) Then
            apIntTenpoCd = xStrTenpo(1)
            Exit For
          End If
        Else
          If CStr(Trim(xStrTenpo(0))) = CStr(apStrSelTenpo) Then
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
  Else
  xStrSql = "SELECT 表示店舗CD"
  xStrSql = xStrSql & " FROM " & cfGetTargetMasterTableName(apIntKBN)
  xStrSql = xStrSql & " WHERE 表示企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND 表示順 = " & apStrSelTenpo
  
  Select Case cfGetSearchData(xStrSql,apIntTenpoCd,False)
  Case SQL_DATA_NONE,SQL_DATA_DEL
    apIntDefault_ErrCd = SQL_DATA_NONE
    Exit Function
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetInitData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function	
  End select
  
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
    
'  apStrKessanM = Request("hidKessanM")
'  apStrKessanD = Request("hidKessanD")
'  apIntNendoFlg = Request("hidNendoFlg")
'  apIntGetudoFlg = Request("hidGetudoFlg")
	'決算月などのデータは引数ではなく、毎回取得するように修正 Rev 13.2.27
	If Not afGetKessanData(apLngKigyoCd, apStrKessanM, apStrKessanD, apIntNendoFlg, apIntGetudoFlg) Then
		Exit Function
	End If
    
  '---*---*---明細テーブル作成---*---*---
  Erase apArrMeisaiTbl
    
  Call csGetGetudoDate(apStrSelNendo & "/" & right("00" & apStrSelMonth,2),right("00" & apStrKessanD,2),apIntGetudoFlg,apStrDate_F,apStrDate_T)
    
  '年度を検索
  apIntTaisyoNendo = cfGetNendo(apStrSelNendo & "/" & right("00" & apStrSelMonth,2),right("00" & apStrKessanM,2), apIntNendoFlg)
    
  xStrDate = apStrDate_F
  apIntMeisaiCnt = 0
    
  Do
    If xStrDate > apstrDate_T Or apIntMeisaiCnt = 31 Then
      Exit Do
    End If
        
    Redim Preserve apArrMeisaiTbl(11,apIntMeisaiCnt)
        
    '前年日
    apArrMeisaiTbl(0,apIntMeisaiCnt) = Format(DateAdd("yyyy",-1,xStrDate),"yyyy/mm/dd")
    '当年日
    apArrMeisaiTbl(1,apIntMeisaiCnt) = xStrDate
    '曜日
    apArrMeisaiTbl(2,apIntMeisaiCnt) = Format(xStrDate,"aaa")
    '前年予算
    apArrMeisaiTbl(3,apIntMeisaiCnt) = "0"
    '前年実績
    apArrMeisaiTbl(4,apIntMeisaiCnt) = "0"
    '前年達成率
    apArrMeisaiTbl(5,apIntMeisaiCnt) = "0.00"
    '当年予算
    apArrMeisaiTbl(6,apIntMeisaiCnt) = "0"
    '前年予算比
    apArrMeisaiTbl(7,apIntMeisaiCnt) = "0.00"
    '構成比
    apArrMeisaiTbl(8,apIntMeisaiCnt) = "0.00"
    '前年割引予算
    apArrMeisaiTbl(9,apIntMeisaiCnt) = "0"      
    '当年割引予算
    apArrMeisaiTbl(10,apIntMeisaiCnt) = "0"     
    '前年割引予算比
    apArrMeisaiTbl(11,apIntMeisaiCnt) = "0.00"      
    
    xStrDate = Format(DateAdd("d",1,xStrDate),"yyyy/mm/dd")
    apIntMeisaiCnt = apIntMeisaiCnt + 1
  Loop
    
  '---*---*---合計エリアの初期化---*---*---
  Redim Preserve apArrMeisaiTbl(11,apIntMeisaiCnt)
  '月
  apArrMeisaiTbl(0,apIntMeisaiCnt) = "合計"
  apArrMeisaiTbl(1,apIntMeisaiCnt) = "合計"
  '曜日
  apArrMeisaiTbl(2,apIntMeisaiCnt) = "曜日"
  '前年予算
  apArrMeisaiTbl(3,apIntMeisaiCnt) = 0
  '前年実績
  apArrMeisaiTbl(4,apIntMeisaiCnt) = 0
  '前年達成率
  apArrMeisaiTbl(5,apIntMeisaiCnt) = "0.00"
  '当年予算
  apArrMeisaiTbl(6,apIntMeisaiCnt) = 0
  '前年予算比
  apArrMeisaiTbl(7,apIntMeisaiCnt) = "0.00"
  '合計・構成比
  apArrMeisaiTbl(8,apIntMeisaiCnt) = "　"
  '前年割引予算
  apArrMeisaiTbl(9,apIntMeisaiCnt) = 0  
  '当年割引予算
  apArrMeisaiTbl(10,apIntMeisaiCnt) = 0     
  '前年割引予算比
  apArrMeisaiTbl(11,apIntMeisaiCnt) = "0.00"
  
  afGetInitData = True
  
End Function
    
Sub asGetM_Data()
'************************************************************************
'*  関数名　　: asGetM_Data() 
'*  機能概要　: 明細データの取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
    
  '---*---*---BKデータ判定---*---*---
    
  '日別売上予算F
  If Not cfIsRegistableJissekiTable("A_日別売上予算F", apStrDate_F, apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 5
    Exit Sub
  End If
    
  '---*---*---BKデータ判定---*---*---
  
  If Session("PROCID") <> "TAF261" Then
    '業態情報取得
    If Not afGetGyotai() Then
      Exit Sub
    End If
  End If
  '月別予算取得
  If Not afGetNenGetsuYosan() Then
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
  '祝祭日取得
  If Not afGetSyukusai() Then
    Exit Sub
  End If
  '曜日別売上比率店舗単位取得
  If Not afGetHirituTenpo() Then
    '曜日別売上比率取得
    If Not afGetHiritu() Then
      Exit Sub
    End If
  End If

  'データ作成
  Call asGetData()

	'使用ユーザ判断チェック（2011/09/03 add by doi）
	If Not cfCheckUseFunction_t("TAF240", False) Then		'月別予算入力
		apstrTukibetuLinkFlg = "1"
	End if
	If Not cfCheckUseFunction_t("TAF244", False) Then		'月別予算入力(値引)
		apstrTukibetuLinkFlg = "1"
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
  Dim xArrData()    '業態データ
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
    apIntGyotaiCd = Right("00000000" & apLngKigyoCd, 8) & Right("0000" & xArrData(1,0), 4)
  Case SQL_DATA_NONE,SQL_NG
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(err.number, "afGetGyotai(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME) 
    Exit Function
  End Select

  afGetGyotai = True
    
End Function

Function afGetNenGetsuYosan()
'************************************************************************
'*  関数名　　: Function afGetNenGetsuYosan() 
'*  機能概要　: 月別予算データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xStrSQL       'SQL文

  On Error Resume Next
    
  afGetNenGetsuYosan = False

  If apStrRdoJyoken = "1" Then
    xStrSQL = "SELECT 金額"
  Else
    xStrSQL = "SELECT 客数"
  End If
    
  xStrSQL = xStrSQL & " FROM " & cfGetJissekiDataSubQuery("A_月別売上予算F", apStrSelNendo, apStrSelNendo, apIntKBN, Session("Wk_ComCd"), Session("LogonId"), 0, apLngKigyoCd, apStrSelTenpoIdx , "", False)
  xStrSQL = xStrSQL & " WHERE 企業CD = " & apLngKigyoCd
  xStrSQL = xStrSQL & " AND 店舗CD = " & apIntTenpoCd
  xStrSQL = xStrSQL & " AND 売上年月 = '" & apStrSelNendo & "/" & Right("00" & apStrSelMonth,2) & "'"
    
  afGetNenGetsuYosan = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
    
  '--*---*---ＷＫ領域へデータ格納--*---*---
  Select Case afGetNenGetsuYosan
  Case SQL_SUCCESS
    If apStrRdoJyoken = "1" Then
      apCurNengetuYosan = Ccur(apArrDataTbl(0,0))
    Else
      apCurNengetuYosan = apArrDataTbl(0,0)
    End If
  Case SQL_DATA_NONE
    apCurNengetuYosan = 0
  Case SQL_NG
    apCurNengetuYosan = 0
  Call csOutputLogTxt(err.number, "afGetNenGetsuYosan(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)    
    apIntDefault_ErrCd = SQL_NG
    Exit Function
  End Select

  afGetNenGetsuYosan = True

End Function

Function afGetJisseki()
'************************************************************************
'*  関数名　　: afGetJisseki() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_日別売上F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx       '添字
  Dim xIntIdy       '添字
  Dim xStrSQL       'SQL文
  
  afGetJisseki = False 
  
  On Error Resume Next
  
  If apStrRdoJyoken = "1" Then
    xStrSQL = "SELECT 売上日,純売上 "
  Else
    xStrSQL = "SELECT 売上日,客数 "
  End If
  
  xStrSQL = xStrSQL & " FROM " & cfGetJissekiDataSubQuery("A_日別売上F", apStrSelNendo, apStrSelNendo, apIntKBN, Session("Wk_ComCd"), Session("LogonId"), 0, apLngKigyoCd, apStrSelTenpoIdx , "", False)
  xStrSQL = xStrSQL & " WHERE 企業CD = " & apLngKigyoCd
  xStrSQL = xStrSQL & " AND 店舗CD = " & apIntTenpoCd
  xStrSQL = xStrSQL & " AND 売上日 >= '" & Dateadd("yyyy",-1,apStrDate_F) & "'"
  xStrSQL = xStrSQL & " AND 売上日 <= '" & Dateadd("yyyy",-1,apStrDate_T) & "'"
  
  afGetJisseki = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---データ格納--*---*---
  Select Case afGetJisseki
  Case SQL_SUCCESS
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      For xIntIdy = 0 To apIntMeisaiCnt - 1 Step 1
        If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(0,xIntIdy) Then
          '前年実績
          apArrMeisaiTbl(4,xIntIdy) = apArrDataTbl(1,xIntIdx)
          '前年達成率
          If Ccur(apArrMeisaiTbl(3,xIntIdy)) <> 0 Then
            apArrMeisaiTbl(5,xIntIdy) = Formatnumber(Ccur(apArrDataTbl(1,xIntIdx)) / Ccur(apArrMeisaiTbl(3,xIntIdy)) * 100,2,0,0,0)
          End If
          '前年実績合計
          apArrMeisaiTbl(4,apIntMeisaiCnt) = Ccur(apArrMeisaiTbl(4,apIntMeisaiCnt)) + Ccur(apArrDataTbl(1,xIntIdx))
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
'*  機能概要　: 明細データの取得（A_日別売上予算F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx         '添字
  Dim xIntIdy         '添字
  Dim xStrSql         'SQL文
  
  If apStrRdoJyoken = "1" Then
    xStrSql = "SELECT 売上日,金額,値引金額 "
  Else
    xStrSql = "SELECT 売上日,客数 "
  End If
  
  'エラー時も次のステップへ進む
  On Error Resume Next
  
  xStrSQL = xStrSQL & " FROM " & cfGetJissekiDataSubQuery("A_日別売上予算F", Dateadd("yyyy",-1,apStrDate_F), apStrDate_T, apIntKBN, Session("Wk_ComCd"), Session("LogonId"), "0", apLngKigyoCd, apStrSelTenpoIdx , "", False)
  xStrSql = xStrSql & " WHERE 企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND 店舗CD = " & apIntTenpoCd
  xStrSql = xStrSql & " AND ((売上日 >= '" & Dateadd("yyyy",-1,apStrDate_F) & "'"
  xStrSql = xStrSql & " AND 売上日 <= '" & Dateadd("yyyy",-1,apStrDate_T) & "')"
  xStrSql = xStrSql & " OR (売上日 >= '" & apStrDate_F & "'"
  xStrSql = xStrSql & " AND 売上日 <= '" & apStrDate_T & "'))"
  
  afGetYosan = cfMkArraySearchData(xStrSql,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---データ格納--*---*---
  Select Case afGetYosan
  Case SQL_SUCCESS
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      For xIntIdy = 0 To apIntMeisaiCnt - 1 Step 1
        If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(0,xIntIdy) Then
          '前年予算
          apArrMeisaiTbl(3,xIntIdy) = apArrDataTbl(1,xIntIdx)
          '前年予算合計
          apArrMeisaiTbl(3,apIntMeisaiCnt) = Ccur(apArrMeisaiTbl(3,apIntMeisaiCnt)) + Ccur(apArrDataTbl(1,xIntIdx))
          If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then
            '前年値引金額
            apArrMeisaiTbl(9,xIntIdy) = apArrDataTbl(2,xIntIdx)
            '前年値引金額合計
            apArrMeisaiTbl(9,apIntMeisaiCnt) = Ccur(apArrMeisaiTbl(9,apIntMeisaiCnt)) + Ccur(apArrDataTbl(2,xIntIdx))
          End If
        End If
        If apArrDataTbl(0,xIntIdx) = apArrMeisaiTbl(1,xIntIdy) Then
          '当年予算
          apArrMeisaiTbl(6,xIntIdy) = Ccur(apArrDataTbl(1,xIntIdx))
          '当年予算合計
          apArrMeisaiTbl(6,apIntMeisaiCnt) = Ccur(apArrMeisaiTbl(6,apIntMeisaiCnt)) + Ccur(apArrDataTbl(1,xIntIdx))
          
          If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then
            '当年値引金額
            apArrMeisaiTbl(10,xIntIdy) = apArrDataTbl(2,xIntIdx)
            '当年値引金額合計
            apArrMeisaiTbl(10,apIntMeisaiCnt) = Ccur(apArrMeisaiTbl(10,apIntMeisaiCnt)) + Ccur(apArrDataTbl(2,xIntIdx))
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
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx       '添字
  
  For xIntIdx = 0 To apIntMeisaiCnt Step 1
  
    '前年達成率
    If Ccur(apArrMeisaiTbl(3,xIntIdx)) <> 0 Then
      apArrMeisaiTbl(5,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(4,xIntIdx)) / Ccur(apArrMeisaiTbl(3,xIntIdx)) * 100,2,-1,0,0) 
    End If
    '前年予算比
    If Ccur(apArrMeisaiTbl(3,xIntIdx)) <> 0 Then
      apArrMeisaiTbl(7,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(6,xIntIdx)) / Ccur(apArrMeisaiTbl(3,xIntIdx)) * 100,2,-1,0,0) 
    End If
    '構成比
    If Ccur(apArrMeisaiTbl(6,apIntMeisaiCnt)) <> 0 Then
      apArrMeisaiTbl(8,xIntIdx) = Formatnumber(Ccur(apArrMeisaiTbl(6,xIntIdx)) / Ccur(apArrMeisaiTbl(6,apIntMeisaiCnt)) * 100, 2,-1,0,0)  
    End If
    '割引予算
    If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then
      '前年割引予算比
      If Ccur(apArrMeisaiTbl(9,xIntIdx)) <> 0  And Ccur(apArrMeisaiTbl(10,xIntIdx)) <> 0 Then
        apArrMeisaiTbl(11,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(10,xIntIdx)) / Ccur(apArrMeisaiTbl(9,xIntIdx)) * 100, 2,-1,0,0) 
      End If 
      
      '前年値引予算
      apArrMeisaiTbl(9,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(9,xIntIdx)),0,,,0)
      '当年値引予算
      apArrMeisaiTbl(10,xIntIdx) = FormatNumber(Ccur(apArrMeisaiTbl(10,xIntIdx)),0,,,0)
    End If
  Next
  
  '合計・構成比
  apArrMeisaiTbl(8,apIntMeisaiCnt) = "　"
  
End Sub

Function afGetSyukusai()
'************************************************************************
'*  関数名　　: afGetSyukusai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（M_祝祭日F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx       '添字
  Dim xStrSQL       'SQL文
  
  afGetSyukusai = False
  
  '--*---*---ファイル検索--*---*---
  'SQL文作成
  xStrSQL = "SELECT 年月日"
  xStrSQL = xStrSQL & " FROM M_祝祭日"
  xStrSQL = xStrSQL & " WHERE 年月日 >= '" & apStrDate_F & "'"
  xStrSQL = xStrSQL & " AND 年月日 <= '" & apStrDate_T & "'"
  
  'データ取得
  afGetSyukusai = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---ＷＫ領域へデータ格納--*---*---
  Select Case afGetSyukusai
  Case SQL_SUCCESS
    '祝祭日データ件数
    apIntSyukusaiCnt = apIntDataCnt
    
    Erase apArrSyukusaiTbl
    Redim apArrSyukusaiTbl(apIntSyukusaiCnt - 1)
    
    For xIntIdx = 0 To apIntDataCnt - 1 Step 1
      '祝祭日
      apArrSyukusaiTbl(xIntIdx) = apArrDataTbl(0,xIntIdx)
    Next
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetSyukusai(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)
    apIntDefault_ErrCd = SQL_NG
    Exit Function                   
  Case Else
    apIntSyukusaiCnt = 0
  End Select
  
  afGetSyukusai = True
End Function

Function afGetHirituTenpo()
'************************************************************************
'*  関数名　　: Function afGetHirituTenpo() 
'*  機能概要　: 曜日別売上比率店舗単位データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntIdx       '添字
  Dim xIntIdy       '添字
  Dim xSQL       'SQL文

  afGetHirituTenpo = False

  If Session("Wk_ComType") = "4" Then
    aplngTenpoCd = apIntTenpoCd
  End If

  If aplngTenpoCd <> "" Then

    xSQL = "SELECT"
    For xIntIdx = 1 To 7 Step 1
      If apStrRdoJyoken = "1" Then
        xSQL = xSQL & " 曜日金額比率" & xIntIdx 
      Else
        xSQL = xSQL & " 曜日客数比率" & xIntIdx 
      End If
      xSQL = xSQL & ","
    Next
    xSQL = xSQL & " 祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ"
    xSQL = xSQL & " FROM M_曜日別売上比率_店舗単位,M_店舗"
    xSQL = xSQL & " WHERE M_曜日別売上比率_店舗単位.企業CD = " & apLngKigyoCd
    xSQL = xSQL & " AND M_曜日別売上比率_店舗単位.店舗CD = M_店舗.店舗CD"
    xSQL = xSQL & " AND M_曜日別売上比率_店舗単位.年度 = " & apIntTaisyoNendo
    xSQL = xSQL & " AND M_曜日別売上比率_店舗単位.企業CD = M_店舗.企業CD"
    xSQL = xSQL & " AND M_店舗.店舗CD = " & apIntTenpoCd
  
    afGetHirituTenpo = cfMkArraySearchData(xSQL,apIntDataCnt,apArrDataTbl,False)
  
    '--*---*---データ格納---*---*---
    Erase apArrHirituTbl
  
    Redim apArrHirituTbl(apIntMeisaiCnt,1)
  
    apArrHirituTbl(apIntMeisaiCnt,0) = 0.00
    apArrHirituTbl(apIntMeisaiCnt,1) = 0
  
    Select Case afGetHirituTenpo
    Case SQL_SUCCESS
      apIntHirituCnt = apIntDataCnt
      For xIntIdx = 0 To apIntMeisaiCnt - 1 Step 1
        '比率
        apArrHirituTbl(xIntIdx,0) = apArrDataTbl(Cint(Weekday(apArrMeisaiTbl(1,xIntIdx))) - 1,0)
        '祝祭日区分(平日)
        apArrHirituTbl(xIntIdx,1) = 0
        For xIntIdy = 0 To apIntSyukusaiCnt - 1 Step 1
          '祝祭日の場合
          If apArrMeisaiTbl(1,xIntIdx) = apArrSyukusaiTbl(xIntIdy) Then
            '祝祭日比率
            apArrHirituTbl(xIntIdx,0) =  apArrDataTbl(Cint(apArrDataTbl(7,0)) - 1,0)
            '祝祭日区分(祝祭日)
            apArrHirituTbl(xIntIdx,1) =  1
            '祝祭日前日比率
            If xIntIdx > 0 Then
              If apArrHirituTbl(xIntIdx - 1,1) <> 1 Then
                apArrHirituTbl(xIntIdx - 1,0) =  apArrDataTbl(Cint(apArrDataTbl(8,0)) - 1,0)
              End If
            End If
            Exit For
          End If
        Next
      Next
      For xIntIdx = 0 To apIntMeisaiCnt - 1 Step 1
        '比率合計
        apArrHirituTbl(apIntMeisaiCnt,0) = Ccur(apArrHirituTbl(apIntMeisaiCnt,0)) + Ccur(apArrHirituTbl(xIntIdx,0))
      Next
      If Cint(apArrHirituTbl(apIntMeisaiCnt,0)) = 0 Then
        apBlnImgHaibunVisible = "false"
      Else
        apBlnImgHaibunVisible = "true"
      End If
    Case SQL_NG
      Call csOutputLogTxt(err.number, "afGetHirituTenpo(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error",P_CON_LOG_NAME)
      apIntDefault_ErrCd = SQL_NG
      apBlnImgHaibunVisible = "false"
      Exit Function           
    Case Else
      afGetHirituTenpo = False
      Exit Function
      apBlnImgHaibunVisible = "false"
    End Select

    afGetHirituTenpo = True

    End If
End Function

Function afGetHiritu()
'************************************************************************
'*  関数名　　: Function afGetHiritu() 
'*  機能概要　: 曜日別売上比率データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'*            : Rev 23.11.17 V2A9-423 店舗単位の売上比率入力対応  by 鷺山
'************************************************************************
  Dim xIntIdx       '添字
  Dim xIntIdy       '添字
  Dim xStrSQL       'SQL文

  afGetHiritu = False

  xStrSQL = "SELECT"
  For xIntIdx = 1 To 7 Step 1
    If apStrRdoJyoken = "1" Then
      xStrSQL = xStrSQL & " 曜日金額比率" & xIntIdx 
    Else
      xStrSQL = xStrSQL & " 曜日客数比率" & xIntIdx 
    End If
    xStrSQL = xStrSQL & ","
  Next
  xStrSQL = xStrSQL & " 祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ"
  xStrSQL = xStrSQL & " FROM M_曜日別売上比率,M_店舗"
  xStrSQL = xStrSQL & " WHERE M_曜日別売上比率.企業CD = " & apLngKigyoCd
  xStrSQL = xStrSQL & " AND M_曜日別売上比率.業態CD = M_店舗.業態CD"
  xStrSQL = xStrSQL & " AND M_曜日別売上比率.年度 = " & apIntTaisyoNendo
  xStrSQL = xStrSQL & " AND M_曜日別売上比率.企業CD = M_店舗.企業CD"
  xStrSQL = xStrSQL & " AND M_店舗.店舗CD = " & apIntTenpoCd
  
  afGetHiritu = cfMkArraySearchData(xStrSQL,apIntDataCnt,apArrDataTbl,False)
  
  '--*---*---データ格納---*---*---
  Erase apArrHirituTbl
  
  Redim apArrHirituTbl(apIntMeisaiCnt,1)
  
  apArrHirituTbl(apIntMeisaiCnt,0) = 0.00
  apArrHirituTbl(apIntMeisaiCnt,1) = 0
  
  Select Case afGetHiritu
  Case SQL_SUCCESS
    apIntHirituCnt = apIntDataCnt
    For xIntIdx = 0 To apIntMeisaiCnt - 1 Step 1
      '比率
      apArrHirituTbl(xIntIdx,0) = apArrDataTbl(Cint(Weekday(apArrMeisaiTbl(1,xIntIdx))) - 1,0)
      '祝祭日区分(平日)
      apArrHirituTbl(xIntIdx,1) = 0
      For xIntIdy = 0 To apIntSyukusaiCnt - 1 Step 1
        '祝祭日の場合
        If apArrMeisaiTbl(1,xIntIdx) = apArrSyukusaiTbl(xIntIdy) Then
          '祝祭日比率
          apArrHirituTbl(xIntIdx,0) =  apArrDataTbl(Cint(apArrDataTbl(7,0)) - 1,0)
          '祝祭日区分(祝祭日)
          apArrHirituTbl(xIntIdx,1) =  1
          '祝祭日前日比率
          If xIntIdx > 0 Then
            If apArrHirituTbl(xIntIdx - 1,1) <> 1 Then
              apArrHirituTbl(xIntIdx - 1,0) =  apArrDataTbl(Cint(apArrDataTbl(8,0)) - 1,0)
            End If
          End If
          Exit For
        End If
      Next
    Next
    For xIntIdx = 0 To apIntMeisaiCnt - 1 Step 1
      '比率合計
      apArrHirituTbl(apIntMeisaiCnt,0) = Ccur(apArrHirituTbl(apIntMeisaiCnt,0)) + Ccur(apArrHirituTbl(xIntIdx,0))
    Next
    If Cint(apArrHirituTbl(apIntMeisaiCnt,0)) = 0 Then
      apBlnImgHaibunVisible = "false"
    Else
      apBlnImgHaibunVisible = "true"
    End If
  Case SQL_NG
    Call csOutputLogTxt(err.number, "afGetHiritu(meisai.asp):" & err.Description & "【SQL】" & xStrSQL, "Error",P_CON_LOG_NAME)
    apIntDefault_ErrCd = SQL_NG
    apBlnImgHaibunVisible = "false"
    Exit Function           
  Case Else
    apIntHirituCnt = 0
    For xIntIdx = 0 To apIntMeisaiCnt Step 1
      '比率
      apArrHirituTbl(xIntIdx,0) = 0.00
      '祝祭日区分(平日)
      apArrHirituTbl(xIntIdx,1) = 0
    Next
    apBlnImgHaibunVisible = "false"
  End Select

  afGetHiritu = True

End Function

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'*			  : Rev 12.11.16 iOS6,Android4対応(ﾊﾞｸﾞ修正) by 高木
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
  Dim xTukiYosan
  Dim xYosanDiff    '年間予算の差
  Dim xYosanHiritu  '年間予算の比率
  Dim xMaxlength	'最大桁数（検索条件での桁制御）
  Dim xYosanLabel

  If apStrRdoJyoken = "1" Then
    xMaxlength = 11
  Else
    xMaxlength = 7
  End If

  If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then
    xTblWidth = "1030px"
    xColWidth = "90px"
  Else
    xTblWidth = "700px"
    xColWidth = "100px"
  End If
  
  '月別予算
  xTukiYosan = FormatNumber(Ccur(apCurNengetuYosan),0,-1,0,-1)
  Do While Len(xTukiYosan) < 15
    xTukiYosan = " " & xTukiYosan
  Loop
  xTukiYosan = replace(xTukiYosan," ","&nbsp;")
  '月別予算の差
  xYosanDiff = Formatnumber((Ccur(apArrMeisaiTbl(6,apIntMeisaiCnt)) - Ccur(apCurNengetuYosan)),0,-1,0,-1)
  Do While Len(xYosanDiff) < 15
    xYosanDiff = " " & xYosanDiff
  Loop
  xYosanDiff = replace(xYosanDiff," ","&nbsp;")
  '月別予算の比率
  If apArrMeisaiTbl(5,12) <> "0" And apCurNengetuYosan <> "0" Then
    xYosanHiritu = Formatnumber(((Ccur(apArrMeisaiTbl(6,apIntMeisaiCnt)) / Ccur(apCurNengetuYosan)) * 100),1,-1,0,0)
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
      // 月予算配分ボタン表示制御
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
         <td class="cell_left" width="<% If Session("PROCID") = "TAF261" Then Response.Write "280px" _
          Else Response.Write "180px" End If %>">
           <%= apStrSelNendo %>年<%= Right("00" & apStrSelMonth, 2) %>月度
         </td>
         <% If Session("PROCID") = "TAF261" Then %>
         <td nowrap class="cell_left" width="90px">
           企業名(R)　： 
         </td>
         <td class="cell_left" width="150px">
           <%= Request("hidSelKigyoName") %>
         </td>
         <% End If
            If Session("Wk_ComType") = "3" Then
              If Session("PROCID") = "TAF261" Then %>
         <tr>
           <% End If %>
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
         <td class="cell_left" width="150px">
           <%= apStrRdoJyokenName %>
         </td>
         <% If Session("PROCID") = "TAF261" Then %>
         </tr>
         <% End If %>
       </tr>
     </table>
   </div>
  <br>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
    <table width="700px">
      <tr>
        <% If Session("PROCID") <> "TAF261" Then %>
        <td nowrap class="cell_left">
        <% if apstrTukibetuLinkFlg = "1" then %>
        <% else %>
          <a href="javascript:asjLinkClick();"><%= P_CON_LINK %></a>
        <% end if %>
        </td>
        <% End If %>
        <td nowrap class="cell_header cell_center">
          月別予算
        </td>
        <td nowrap class="cell_field cell_center">
          <label id="idNenGetuYosan" class="txt_right">
          <%= xTukiYosan %>
          </label>
          &nbsp;&nbsp;月別予算との差（<% cwStr(xYosanLabel) %>：
          <label id="idNenYosanhi">
          <%= xYosanDiff %>
          </label>
          &nbsp;比率：
          <label id="idNenYosanRitu">
          <%= xYosanHiritu %>
          </label>
          %）
        </td>
        <td class="cell_right">
          <img src="<%=G_CON_IMG_BTN_TUKIYOSAN %>" id="imgDistribution" name="btnDistribution" alt="月予算配分" class="img_hidden img_button" onclick="afjYosanFuriwake();afjCheckProc()">
        </td>
      </tr>
    </table>
    <br>
    <table id="tblMain" class="tbl_radius tbl_shadow tbl_border" style="width:<%= xTblWidth %>">
      <colgroup>
        <col width="100px">
        <col width=<%= xColWidth %>>
        <col width=<%= xColWidth %>>
        <col width="90px">
        <col width=<%= xColWidth %>>
        <col width="90px">
        <col width=<%= xColWidth %>>
        <% If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then %>
        <col width="120px">
        <col width="110px">
        <col width="100px">
        <% End If %>
      </colgroup>
      <tr>
        <td nowrap class="cell_header cell_center">日</td>
        <% If apStrRdoJyoken = "1" Then %>
        <td nowrap class="cell_header cell_center">
          前年予算金額
        </td>
        <td nowrap class="cell_header cell_center">
          前年実績金額
        </td>
        <td class="cell_header cell_center">
          前年達成率
        </td>
        <td nowrap class="cell_header cell_center">
          当年予算金額
        </td>
        <% Else %>
        <td nowrap class="cell_header cell_center">
          前年予算客数
        </td>
        <td nowrap class="cell_header cell_center">
          前年実績客数
        </td>
        <td class="cell_header cell_center">
          前年達成率
        </td>
        <td nowrap class="cell_header cell_center">
          当年予算客数
        </td>
        <% End If %>
        <td class="cell_header cell_center">
          前年予算比
        </td>
        <td class="cell_header cell_center">
          構成比
        </td>
        <% '値引予算 %>
        <% If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then %>
        <td nowrap class="cell_header cell_center">
          前年値引予算金額
        </td>
        <td nowrap class="cell_header cell_center">
          当年値引予算金額
        </td>
        <td nowrap class="cell_header cell_center">
          前年値引予算比
        </td>
        <% End If %>
      </tr>
      <tr>
        <td nowrap class="cell_header cell_center">合計</td>        
        <td id="idSumZenYosan" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(3,apIntMeisaiCnt),0,-1,0,-1) %>
        </td>
        <td id="idSumZenJisseki" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(4,apIntMeisaiCnt),0,-1,0,-1) %>
        </td>
        <td id="idSumZenTasseiritu" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(5,apIntMeisaiCnt),2,-1,0,0) %>%
        </td>
        <td id="idSumTouYosan" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(6,apIntMeisaiCnt),0,-1,0,-1) %>
        </td>
        <td id="idSumZenYosanhi" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(7,apIntMeisaiCnt),2,-1,0,0) %>%
        </td>
        <td id="idSumKoseihi" class="cell_field cell_right">
        <%= apArrMeisaiTbl(8,apIntMeisaiCnt) %>
        </td>
        <% '値引予算 %>
        <% If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then %>
        <td id="idSumZenNebikiYosan" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(9,apIntMeisaiCnt),0,-1,0,-1) %>
        </td>
        <td id="idSumNebikiYosan" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(10,apIntMeisaiCnt),0,-1,0,-1) %>
        </td>
        <td id="idSumZenNebikiYosanhi" class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(11,apIntMeisaiCnt),2,-1,0,0) %>%
        </td>
        <% End If %>
      </tr>
      <% For xIntIdx = 0 To apIntMeisaiCnt - 1 Step 1%>
      <tr>
        <td nowrap class="cell_field cell_center">
        <%= apArrMeisaiTbl(1,xIntIdx) & "(" & apArrMeisaiTbl(2,xIntIdx) & ")" %>
          <input type="hidden" name="hidNengetuhi" value="<%= apArrMeisaiTbl(1,xIntIdx) %>">
          <input type="hidden" id="hidDay<%= xIntIdx %>" value="<%= DatePart("d",apArrMeisaiTbl(1,xIntIdx)) %>">
        </td>
        <td class="cell_field cell_right" id="idZenYosan">
        <%= Formatnumber(apArrMeisaiTbl(3,xIntIdx),0,-1,0,-1) %>
        </td>
        <td class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(4,xIntIdx),0,-1,0,-1) %>
        </td>
        <td class="cell_field cell_right">
        <%= Formatnumber(apArrMeisaiTbl(5,xIntIdx),2,-1,0,0) %>%
        </td>
        <td class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
              <input type="text" id="txtTouYosan<%= xIntIdx %>" name="txtTouYosan"  maxlength="<%= xMaxlength %>" style="width:83px;height:20px;text-align:right"
                     value="<%=Formatnumber(apArrMeisaiTbl(6,xIntIdx),0,-1,0,-1)%>"
                     onBlur="afjTouYosanProc(<%= xIntIdx %>);" onfocus="this.focus();"/>
            <% Else %>
                <div class="clearfix"> 
                    <div id="lblTouYosan<%=xIntIdx%>" class="numberArea" style="width:83px;height:20px;text-align:right"><% cwStr(FormatNumber(apArrMeisaiTbl(6,xIntIdx),0,-1,0,-1))%></div> 
                    <input type="hidden" id="txtTouYosan<%= xIntIdx %>" name="txtTouYosan"  value="<% cwStr(apArrMeisaiTbl(6,xIntIdx)) %>" /> 
                </div> 
            <% End If %>

        </td>
        <td class="cell_field cell_right" id="idZenYosanhi">
        <%= Formatnumber(apArrMeisaiTbl(7,xIntIdx),2,-1,0,0) %>%
        </td>
        <td class="cell_field cell_right" id="idKoseihi">
        <%= Formatnumber(apArrMeisaiTbl(8,xIntIdx),2,-1,0,0) %>%
        </td>
        <% If Session("PROCID") = "TAF264" And apStrRdoJyoken = "1" Then %>
        <% '値引予算 %>
        <td class="cell_field cell_right" id="idZenNebikiYosan">
        <%= Formatnumber(apArrMeisaiTbl(9,xIntIdx),0,-1,0,-1) %>
        </td>
        <td class="cell_field cell_right">
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
               <input type="text" id="txtNebikiYosan<%=xIntIdx%>" name="txtNebikiYosan"  maxlength="<%= xMaxlength %>" style="width:100px;height:20px;text-align:right"
                      value="<%=Formatnumber(apArrMeisaiTbl(10,xIntIdx),0,-1,0,-1) %>"
                      onBlur="afjNebikiYosanProc(<%=xIntIdx%>);" onfocus="this.focus();"/>
            <% Else %>
                <div class="clearfix" style="float:right"> 
                    <div id="lblNebikiYosan<%=xIntIdx%>" class="numberArea" style="width:83px;height:20px;text-align:right"><% cwStr(FormatNumber(apArrMeisaiTbl(10,xIntIdx),0,-1,0,-1))%></div> 
                    <input type="hidden" id="txtNebikiYosan<%=xIntIdx%>" name="txtNebikiYosan"  value="<% cwStr(FormatNumber(apArrMeisaiTbl(10,xIntIdx),0,-1,0,-1)) %>" /> 
                </div> 
            <% End If %>
        </td>
        <td class="cell_field cell_right" id="idZenNebikiYosanhi">
        <%= Formatnumber(apArrMeisaiTbl(11,xIntIdx),2,-1,0,0) %>%
        </td>           
        <% End If%>
      <% Next %>
      </tr>
      <input type="hidden" name="selNendo" value="<%= apStrSelNendo %>">
      <input type="hidden" name="selMonth" value="<%= apStrSelMonth%>">
      <input type="hidden" name="rdoJyoken" value="<%= apStrRdoJyoken %>">
      <input type="hidden" name="selTenpoList" value="<%= Request("selTenpoList")%>">
      <input type="hidden" name="hidInputChk" value="0">
      <% '画面遷移用店舗コードリスト %>
      <% For xIntIdx=0 To apStrTenpoCnt-1
           Response.Write("<input type='hidden' id='hidTenpoTbl' name='hidTenpoTbl' value=" & apArrTenpoTbl(0,xIntIdx) & ":" & apArrTenpoTbl(1,xIntIdx) & ">")
         Next %>
      <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
      <input type="hidden" name="hidKessanD" value="<%= apStrKessAND %>">
      <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
      <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
      <input type="hidden" name="hidSelTenpoCd" value="<%= apIntTenpoCd %>">
      <input type="hidden" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName")%>">
      <input type="hidden" name="hidMeisaiCnt" value="<%= apIntMeisaiCnt %>">
      <input type="hidden" name="hidSearchDispFlg" value="1">
      <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
      <input type="hidden" id="hidRdoJyoKen" name="hidRdoJyoKen" value="<%= Request("hidRdoJyoKen") %>">
      <input type="hidden" name="hidSelTenpoName" value="<%= Request("hidSelTenpoName") %>">
       <input type="hidden" id="hidSelTenpoIdx" name="hidSelTenpoIdx" value="<%= apStrSelTenpoIdx %>">
      <% If Session("PROCID") = "TAF261" Then %>
      <input type="hidden" name="selKigyoList" value="<%= Request("selKigyoList") %>">
      <input type="hidden" name="hidSelKigyoName" value="<%= Request("hidSelKigyoName") %>">
      <input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= apLngKigyoCd %>">
	  <input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
	  <% End If %>
      <!--<input type="hidden" id="idFcTenpoSelect_GyotaiInitialValue" value="<%= apIntTenpoCd %>">
      <input type="hidden" id="idFcTenpoSelect_FlagGyotaiNoSelect" value="0">-->
      <% 'リセット用hidden項目 %>
      <input type="hidden" name="hidResetTenpoIdx" value="<%= apIntResetTenpoIdx %>">
      <input type="hidden" name="hidResetRdoJyoken"   value="<%= apStrResetRdoJyoken %>">
      <input type="hidden" id="hidResetNendo" name="hidResetNendo"     value="<%= apStrResetSelNendo %>">
      <input type="hidden" id="hidResetMonth" name="hidResetMonth" value="<%= apStrResetSelMonth %>">
      <% 'ドリルダウン用hidden項目 %>
      <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "0", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
      <% 'セッションチェック用hidden項目 %>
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
var xMeisaiCnt = <%= apIntMeisaiCnt %>;          //明細件数
var xArrMeisaiTbl = new Array(xMeisaiCnt);   //明細テーブル
var xArrHirituTbl = new Array(xMeisaiCnt);   //比率テーブル

    //明細テーブル確保
    for (xIdx = 0; xIdx <= xMeisaiCnt; xIdx++){
        xArrMeisaiTbl[xIdx] = new Array(11);
    }
    <%
    For apIdx = 0 to 11 step 1
        For apIdy = 0 to apIntMeisaiCnt step 1
            apStrData = apArrMeisaiTbl(apIdx,apIdy)
    %>
    xArrMeisaiTbl[<%= apIdx %>][<%= apIdy %>] = "<%= apStrData %>";
    <%
        Next
    Next
    %>
    
    //比率テーブル確保
    <%
    For apIdx = 0 to apIntMeisaiCnt step 1
        apStrData = apArrHirituTbl(apIdx,0)
    %>
        xArrHirituTbl[<%= apIdx %>] = "<%= apStrData %>";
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
'*  更新履歴　: Rev 11.6.24 新規作成 by 橋本
'*  　　　　　: Rev 13.2.27 A_日別売上予算F.売上年度が正しく登録されないバグ修正 by 神田
'************************************************************************
Dim xIntRecCont		'
Dim xCurYosan		'日別予算格納領域
Dim xCurNebikiYosan	'日別値引予算格納領域
Dim xStrNengetuhi	'年月日格納領域
Dim xIntMeisaiCnt	'明細件数
Dim xIntIdx			'添字
Dim xStrSQL			'SQL文

On Error Resume Next

	afDataTouroku = False

	'--*---*---データ取得---*---*---
	xCurYosan       = Split(Request("txtTouYosan")," ")		'予算
	xStrNengetuhi   = Split(Request("hidNengetuhi"),",")	'年月度
	xCurNebikiYosan = Split(Request("txtNebikiYosan")," ")	'値引
	xIntMeisaiCnt   = Request("hidMeisaiCnt")				'明細件数

    '店舗ログインでない場合
    If Session("Wk_ComType") <> "4" Then
	  '店舗コード
	  apIntTenpoCd = Request("hidSelTenpoCd")
	End If

	'データベース接続
	Call cfConnectDatabase()

	'---*---*---BKデータ判定---*---*---
	'日別売上予算F
	If Not cfIsRegistableJissekiTable("A_日別売上予算F", xStrNengetuhi(0), apLngKigyoCd, False) Then
		apIntDefault_ErrCd = 5
		Exit Function
	End If
	'---*---*---BKデータ判定---*---*---

	'---*---*---対象年度を取得 Rev 13.2.27---*---*---
	'決算月などのデータは引数ではなく、毎回取得する
	If Not afGetKessanData(apLngKigyoCd, apStrKessanM, apStrKessanD, apIntNendoFlg, apIntGetudoFlg) Then
		Exit Function
	End If
	'年度を取得
	apIntTaisyoNendo = cfGetNendo(apStrSelNendo & "/" & Right("00" & apStrSelMonth,2), Right("00" & apStrKessanM,2), apIntNendoFlg)


	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans

	'---------------------------------------------A_日別売上予算Fへの登録更新処理
	For xIntIdx = 0 To xIntMeisaiCnt - 1 Step 1 

		'--*---*---データ検索---*---*---
		'SQL文作成
		xStrSQL = "SELECT 企業CD"
		xStrSQL = xStrSQL & " FROM A_日別売上予算F"
		xStrSQL = xStrSQL & " WHERE 企業CD = " & apLngKigyoCd
		xStrSQL = xStrSQL & " AND 店舗CD = " & apIntTenpoCd
		xStrSQL = xStrSQL & " AND 売上日 = '" & trim(xStrNengetuhi(xIntIdx)) & "'"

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
			xStrSQL = "INSERT INTO A_日別売上予算F"
			xStrSQL = xStrSQL & " (企業CD,店舗CD,売上日,売上年度,金額,値引金額,"
			xStrSQL = xStrSQL & "客数,ﾕｰｻﾞID,更新日付"
			xStrSQL = xStrSQL & ") VALUES ("
			xStrSQL = xStrSQL & apLngKigyoCd & ","
			xStrSQL = xStrSQL & apIntTenpoCd & ","
			xStrSQL = xStrSQL & "'" & trim(xStrNengetuhi(xIntIdx)) & "',"
''			xStrSQL = xStrSQL & Request("selNendo") & ","	'検索部の年ではなく、年度を登録するよう修正 Rev 13.2.27
			xStrSQL = xStrSQL & apIntTaisyoNendo & ","
			If Request("rdoJyoken") = 1 Then
				xStrSQL = xStrSQL & Ccur(trim(xCurYosan(xIntIdx))) & ","
				If Session("PROCID") <> "TAF264" Then
					xStrSQL = xStrSQL & "0,"
				Else
					xStrSQL = xStrSQL & Ccur(trim(xCurNebikiYosan(xIntIdx))) & ","
				End If
				xStrSQL = xStrSQL & "0,"
			Else
				xStrSQL = xStrSQL & "0,0,"
				xStrSQL = xStrSQL & Ccur(trim(xCurYosan(xIntIdx))) & ","
			End If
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
			xStrSQL = "UPDATE A_日別売上予算F SET "
			If Request("rdoJyoken") = 1 Then
				xStrSQL = xStrSQL & P_CON_KINGAKU & "=" &  Ccur(trim(xCurYosan(xIntIdx))) & ","
				If Session("PROCID") = "TAF264" Then
					xStrSQL = xStrSQL & P_CON_NEBIKI & "=" & Ccur(trim(xCurNebikiYosan(xIntIdx))) & ","
				End If
			Else
				xStrSQL = xStrSQL & P_CON_KYAKUSU & "=" & Ccur(trim(xCurYosan(xIntIdx))) & ","
			End If
			xStrSQL = xStrSQL & " ﾕｰｻﾞID = '" & Session("LogonID") & "',"
			xStrSQL = xStrSQL & " 更新日付 = '" & cfSetDateTime() & "' "
			xStrSQL = xStrSQL & " WHERE 企業CD = " & apLngKigyoCd
			xStrSQL = xStrSQL & "   AND 店舗CD = " & apIntTenpoCd
			xStrSQL = xStrSQL & "   AND 売上日 = '" & trim(xStrNengetuhi(xIntIdx)) & "'"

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

	'コミット
	objConn.CommitTrans

	afDataTouroku = True

End Function
%>

<%
Function afGetKessanData(ByVal vKigyoCode, ByRef rKessanM, ByRef rKessanD, ByRef rNendoFlg, ByRef rGatsudoFlg)
'************************************************************************
'*  関数名　　: Function afGetKessanData() 
'*  機能概要　: M_企業.決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞを取得
'*  引数　　　: vKigyoCode  : 企業CD
'*  　　　　　: rKessanM    : 決算月(00編集済み)
'*  　　　　　: rKessanD    : 決算日(00編集済み)
'*  　　　　　: rNendoFlg   : 年度ﾌﾗｸﾞ
'*  　　　　　: rGatsudoFlg : 月度ﾌﾗｸﾞ
'*  戻り値　　: True : 成功,False : 失敗
'*  備考　　　: meisai.aspにて使用すること(企業が決定している場合のみ使用)
'*  更新履歴　: Rev 13.2.27 新規作成 by 神田
'************************************************************************
Dim xStrSql			'SQL文字列
Dim xIntKensu		'件数
Dim xStrData()		'決算データ

	afGetKessanData = False

	'決算月・決算日を抽出
	xStrSql = "SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	xStrSql = xStrSql & " FROM M_企業"
	xStrSql = xStrSql & " WHERE 企業CD = " & vKigyoCode
	Select Case cfMkArraySearchData(xStrSql, xIntKensu, xStrData, False)
		Case SQL_NG
			apIntDefault_ErrCd = SQL_NG
			apStrDetail = "afGetKessanData(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
			Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
			Exit Function
		Case SQL_DATA_NONE
			apIntDefault_ErrCd = 1
			Exit Function
		Case Else
	End Select

	'年度フラグ,月度フラグ
	rNendoFlg   = xStrData(2,0)
	rGatsudoFlg = xStrData(3,0)

	'決算月・決算日
	rKessanM = Right("00" & Clng(xStrData(0,0)),2)
	rKessanD = Right("00" & Clng(xStrData(1,0)),2)

	afGetKessanData = True

End Function
%>