<!-- meisai.asp Rev 19.10.25 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 明細を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.27 新規作成 by 橋本
'*  更新履歴　　　: Rev 13.5.30 「金額」追加対応 by 佐藤
'*  更新履歴　　　: Rev 19.10.25 No.19_035  ios12,android9対応(s-978) by 小川
'************************************************************************

Dim apStrSysDateTime      'システム日付(yyyy/mm/dd hh:mm:ss)
Dim apStrDate             'システム日付(yyyy/mm/dd)

Dim apStrUriageBi         '売上日
	
Dim apIntGyoCnt           '表示明細行数
	
Dim apArrHibetuTblData()  '日別客層検索結果データ
Dim apArrKyakusouData()   '客層検索結果データ
Dim apLngTotalData        '日別客層検索データ総数
Dim apLngKyakusouTotalData  '客層検索データ総数
Dim apStrResultFlg        '検索結果フラグ
Dim apStrTenpoName        '店舗名

Dim apLngHiKumisu         'A_日別売上F(組数)
Dim apLngHiKyakusu        'A_日別売上F(客数)
Dim apLngHiKingaku        'A_日別売上F(金額)

Dim apLngHiKyakuKumisu    'A_日別客層F(組数)
Dim apLngHiKyakuKyakusu   'A_日別客層F(客数)
Dim apLngHiKyakuKingaku   'A_日別客層F(金額)

Dim apArrTblData()        '検索結果データ配列
Dim apIntTblCnt           '検索結果データ
Dim apIntTenpoKbn         '店舗区分
Dim apBlnInputable        '制御区分
Dim apIntSeigyoDate       '制御日数
Dim apIntONFlg            '新規/更新フラグ

Dim apIntBunsekiKingaku   '分析金額 2013/05/30 add


Sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData()
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************	
  Dim xStrMM        '月
  Dim xIntIdx       '添字
  Dim xArrTenpo
  Dim xStrTenpo
  
  '各合計値を初期化
  apLngHiKumisu       = 0
  apLngHiKyakusu      = 0
  apLngHiKyakusu      = 0
  
  apLngHiKyakuKumisu  = 0
  apLngHiKyakuKyakusu = 0
  apLngHiKyakuKingaku = 0
  
  '画面遷移以外の場合
  If apIntShoriMode <> "1" Then
  '店舗コードを取得
    If Session("Wk_ComType") = "3" Then
      xArrTenpo = split(Request("hidTenpoTbl"),",")
      For xIntIdx = 0 To Ubound(xArrTenpo)
        xStrTenpo = split(xArrTenpo(xIntIdx),":")
        If(CStr(Trim(xStrTenpo(0))) = CStr(apIntSelTenpoCd)) Then
          apIntTenpoCd = xStrTenpo(1)
          Exit For
        End If
      Next
    Else
     apIntTenpoCd = Session("wk_BrcCD")
    End If
    apStrTenpoName =  Request("hidSelTenpoName")
  End If

  '★画面遷移用に修正★
  apStrDate = apStrSelYear & "/" & Right("00" &apStrSelMonth,2) & "/" & Right("00" & apStrSelDate,2)
  '★画面遷移用に修正★
  
  '入力制御なし(企業ログイン時)
  apBlnInputable = False
  
  '入力制御判定(店舗ログイン時)
  If Session("Wk_ComType") = "4" Then
    apBlnInputable = cfIsInputControl(apLngKigyoCd,apStrDate,False)
  End If

End Sub

Function afGetKyakusou()
'************************************************************************
'*  関数名　　: Function afGetKyakusou()
'*  機能概要　: M_客層よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  
  afGetKyakusou = False
  
  'SQL文作成
  xStrSql = "SELECT"
  xStrSql = xStrSql & " M_客層.企業CD, M_客層.客層CD, M_客層.客層名称"
  xStrSql = xStrSql & " FROM M_客層"
  xStrSql = xStrSql & " WHERE M_客層.企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " ORDER BY M_客層.客層CD"
  
  apStrResultFlg = cfMkArraySearchData(xStrSql,apLngKyakusouTotalData,apArrKyakusouData,False)
  Select Case apStrResultFlg	
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = 3
    Exit Function
  Case SQL_DATA_DEL
    apIntDefault_ErrCd = SQL_DATA_DEL
    Exit Function
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function	
  End Select
  
  afGetKyakusou = True
	
End Function

Function asGetData()
'************************************************************************
'*  関数名　　: Function asGetData()
'*  機能概要　: A_日別客層Fよりデータ取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'*  更新履歴　: Rev 13.5.30 「金額」追加対応 by 佐藤
'************************************************************************
  Dim xIntDataCnt
  Dim xArrData()
  Dim xStrDateY
  Dim xStrDateM
  Dim xStrDateD
  Dim xStrDate
  Dim xStrSql
  Dim xIntIdx
  
  xStrDateY = Request("selYear")
  xStrDateM = Request("selMonth")
  xStrDateD = Request("selDate")
  xStrDate  = xStrDateY & "/" & xStrDateM & "/" & xStrDateD
  
  '入力制御なし(企業ログイン時)
  apBlnInputable = False
  
  '入力制御判定(店舗ログイン時)
  If Session("Wk_ComType") = "4" Then
    apBlnInputable = cfIsInputControl(apLngKigyoCd,apStrDate,False)
  End If
  
  apLngKyakusouTotalData = 0
  
  '---*---*---BKデータ判定(開始)---*---*---
  
  'A_日別ﾒﾆｭｰF
  If Not cfIsRegistableJissekiTable("A_日別客層F", apStrDate, apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 7
    Exit Function
  End If
  
  '---*---*---BKデータ判定(終了)---*---*---
  
  xStrSql = "SELECT"
  xStrSql = xStrSql & " A_日別客層F.企業CD, A_日別客層F.店舗CD,"
  xStrSql = xStrSql & " A_日別客層F.売上日, A_日別客層F.客層CD,"
  '2012/05/29 upd
  xStrSql = xStrSql & " A_日別客層F.組数, A_日別客層F.客数, A_日別客層F.金額"
  
  xStrSql = xStrSql & " FROM A_日別客層F"
  xStrSql = xStrSql & " INNER JOIN M_客層 ON A_日別客層F.企業CD = M_客層.企業CD"
  xStrSql = xStrSql & " AND A_日別客層F.客層CD = M_客層.客層CD"
  xStrSql = xStrSql & " WHERE A_日別客層F.企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND A_日別客層F.店舗CD = " & apIntTenpoCd
  xStrSql = xStrSql & " AND A_日別客層F.売上日 = '" & apStrDate & "'"
  
  '検索データの取得
  apStrResultFlg = cfMkArraySearchData(xStrSql,apLngTotalData,apArrHibetuTblData,False)
  
  Select Case apStrResultFlg	
  Case SQL_DATA_DEL
    apIntDefault_ErrCd = SQL_DATA_DEL
    apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function	
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function	
  Case Else
  
	'M_売上基本から分析金額を取得 2013/05/30 add
	if Not (afGetBunseki) then
		apIntDefault_ErrCd = SQL_NG
		apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
		Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
		Exit Function	
	end if
	
    'SQL文作成(A_日別売上F)
    Call afMakeHeadSQL(xStrSql)
    Select Case cfMkArraySearchData(xStrSql,apIntTblCnt,apArrTblData,False)
    Case SQL_NG
      apIntDefault_ErrCd = SQL_NG
      apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
      Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
      Exit Function	
    Case SQL_SUCCESS
      apLngHiKumisu	 = apArrTblData(0,0)               'A_日別売上F(組数)
      apLngHiKyakusu  = apArrTblData(1,0)              'A_日別売上F(客数)
      apLngHiKingaku  = apArrTblData(2,0)              'A_日別売上F(金額)
    Case Else
      apLngHiKumisu = 0
      apLngHiKyakusu  = 0
      apLngHiKingaku  = 0
    End Select
    apLngHiKyakuKumisu = 0
    apLngHiKyakuKyakusu = 0
    apLngHiKyakuKingaku = 0
    
    'A_日別客層Fの組数、客数の合計
    If apLngTotalData <> 0 Then
      For xIntIdx = 0 To Ubound(apArrHibetuTblData,2)
        apLngHiKyakuKumisu = Clng(apLngHiKyakuKumisu) + Clng(apArrHibetuTblData(4,xIntIdx))
        apLngHiKyakuKyakusu = Clng(apLngHiKyakuKyakusu) + Clng(apArrHibetuTblData(5,xIntIdx))
        apLngHiKyakuKingaku = Clng(apLngHiKyakuKingaku) + Clng(apArrHibetuTblData(6,xIntIdx))
      Next
    Else
      apLngHiKyakuKumisu = 0
      apLngHiKyakuKyakusu = 0
      apLngHiKyakuKingaku = 0
    End If
  End Select
	
End Function

Function afGetBunseki()
'************************************************************************
'*  関数名　　: Function asMakeHeadSQL() 
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
Dim xSql
	
	afGetBunseki = false
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT IsNull(M_売上基本.分析金額, 1) 分析金額 "
	xSql = xSql & "  FROM M_売上基本"
	xSql = xSql & " WHERE 企業CD = " & apLngKigyoCd

	Select Case cfGetSearchData(xSql,apIntBunsekiKingaku,false)
		Case SQL_NG
		'ｴﾗｰ
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apIntBunsekiKingaku = 1
	End Select	
  
	afGetBunseki = true
  
	
End Function

Function afMakeHeadSQL(ByRef rStrSql)
'************************************************************************
'*  関数名　　: Function asMakeHeadSQL() 
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'*  更新履歴　: Rev 13.5.30 「金額」追加対応 by 佐藤
'************************************************************************


	rStrSql = "SELECT 組数,客数,"
	
	'分析金額によって取得項目が異なる
	select case Cint(apIntBunsekiKingaku)
	case 0
	'総売上(税込)
		rStrSql = rStrSql & " IsNull(総売上, 0) + IsNull(消費税, 0)"
	case 1
	'総売上(税抜)
		rStrSql = rStrSql & " IsNull(総売上, 0)"
	case 2
	'純売上(税込)
		rStrSql = rStrSql & " IsNull(純売上, 0) + IsNull(消費税, 0)"
	case 3
	'純売上(税抜)
		rStrSql = rStrSql & " IsNull(純売上, 0)"
	case else
	'総売上(税込)
		rStrSql = rStrSql & " IsNull(総売上, 0) + IsNull(消費税, 0)"
	end select
  
	rStrSql = rStrSql & " FROM A_日別売上F"
	rStrSql = rStrSql & " WHERE 企業CD=" & apLngKigyoCd
	rStrSql = rStrSql & " AND 店舗CD =" & apIntTenpoCd
	rStrSql = rStrSql & " AND 売上日='" & apStrDate & "'"
	
End Function

Function afSelect()
'************************************************************************
'*  関数名　　: Function afSelect()
'*  機能概要　: 既存データの検索
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　: 処理終了メッセージ用
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  Dim xIntIdx
  
  afSelect = False
  
  'UPDATEかINSERTかの判定
  apIntONFlg = 0
  
  xStrSql = "SELECT COUNT(*) FROM A_日別客層F "
  xStrSql = xStrSql & " WHERE 企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND 店舗CD = " & apIntTenpoCd
  xStrSql = xStrSql & " AND 売上日 = '" & apStrDate & "'"
 'xStrSql = xStrSql & " AND 客層CD = '" & Request("hidKyakusouCd")(xIntIdx) & "'
  
  Select Case cfGetSearchData(xStrSql,apIntONFlg,False)
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = SQL_DATA_NONE
    Exit Function
  Case SQL_DATA_DEL
    'データ無し処理
    apIntDefault_ErrCd = SQL_DATA_DEL
    Exit Function
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetData(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function	
  End select
  
  afSelect = True
  
End Function

Function afDelete()
'************************************************************************
'*  関数名　　: Function afDelete() 
'*  機能概要　: 既存データの削除
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  Dim xIntIdx
  
  afDelete = False
  
  For xIntIdx = 0 To Ubound(apArrKyakusouData,2)
    xStrSql = "DELETE FROM A_日別客層F"
    xStrSql = xStrSql & " WHERE 企業CD = " & apLngKigyoCd
    xStrSql = xStrSql & " AND 店舗CD = " & apIntTenpoCd
    xStrSql = xStrSql & " AND 売上日 = '"& apStrDate & "'"
    xStrSql = xStrSql & " AND 客層CD = '"& apArrKyakusouData(1,xIntIdx) & "'"
    
    If Not cfExecSql(xStrSql) Then
    'ロールバック
      objConn.RollbackTrans
      apIntDefault_ErrCd = SQL_NG
      Call csOutputLogTxt(Err.number, "afDelete(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
      Exit Function
    End If
  Next
  
  afDelete = True
	
End Function
	
Function afUpdate
'************************************************************************
'*  関数名　　: Function afUpdate()
'*  機能概要　: データ登録
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'*  更新履歴　: Rev 13.5.30 「金額」追加対応 by 佐藤
'************************************************************************
  Dim xIntIdx
  Dim xStrSysDate
  Dim xStrSql
  Dim xIntCnt
  Dim xArrKumisuu
  Dim xArrKyakusuu
  Dim xArrKingaku
  
  'データ取得
  xArrKumisuu = Split(Request("hidKumisuu"),",")    '組数
  xArrKyakusuu = Split(Request("hidKyakusuu"),",")  '客数
  '2013/05/30 add
  xArrKingaku = Split(Request("hidKingaku"),",")	'金額
  
  
  'システム日付取得
  xStrSysDate = cfSetDatetime()
  
  afUpdate  = False
  
  xIntCnt = 0   'INSERT件数
  
  For xIntIdx = 0 To Ubound(apArrKyakusouData,2)
    If Clng(Trim(xArrKumisuu(xIntIdx))) <> 0 Or Clng(Trim(xArrKyakusuu(xIntIdx))) <> 0 Or Clng(Trim(xArrKingaku(xIntIdx))) <> 0 Then
      'xStrSql = "INSERT INTO A_日別客層F (企業CD, 店舗CD, 売上日, 客層CD, 組数, 客数, ﾕｰｻﾞID, 更新日付) "
      
      'xStrSql = xStrSql & " VALUES (" & apLngKigyoCd & ", " & apIntTenpoCd & ",'" & apStrDate & "', "
      'xStrSql = xStrSql & apArrKyakusouData(1,xIntIdx) & ", " & Clng(Trim(xArrKumisuu(xIntIdx))) & ", " & Clng(Trim(xArrKyakusuu(xIntIdx))) & ", '" 
      'xStrSql = xStrSql & Session("LogonID") & "','" & xStrSysDate & "')"
		
		'2013/05/30 add

       '★金額追加
		xStrSql = "INSERT INTO A_日別客層F (企業CD, 店舗CD, 売上日, 客層CD, 組数, 客数,金額, ﾕｰｻﾞID, 更新日付) "
		 
		xStrSql = xStrSql & " VALUES (" & apLngKigyoCd & ", " & apIntTenpoCd & ",'" & apStrDate & "', "
		xStrSql = xStrSql & apArrKyakusouData(1,xIntIdx) & ", " & Clng(Trim(xArrKumisuu(xIntIdx))) & ", " & Clng(Trim(xArrKyakusuu(xIntIdx))) & "," & Clng(Trim(xArrKingaku(xIntIdx))) & ", '" 
		xStrSql = xStrSql & Session("LogonID") & "','" & xStrSysDate & "')"
          
		If Not cfExecSql(xStrSql) Then
		  apIntDefault_ErrCd = SQL_NG
		  Call csOutputLogTxt(Err.number, "afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
		  Exit For
		End If
		xIntCnt = xIntCnt + 1
	End If
  Next
  
  'INSERT件数が0件かつA_日別客層Fにデータがなかった場合
  If Cint(xIntCnt) = 0 And apIntONFlg = 0 Then
    apIntDefault_ErrCd = 4
  End If
  
  afUpdate  = True
  
End Function

Function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: Function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'************************************************************************
  Dim xIntNum
  Dim xIntKekka
  Dim xIntLen
  
  xIntNum = xNum
  Select Case len(xIntNum)
  Case 1,2,3
    xIntKekka = xIntNum
  Case 6,5,4
    If Clng(xIntNum) < 0 And Len(xIntNum) = 4 Then     '-対応
      xIntKekka = xNum   
    Else
      xIntLen = Len(xIntNum) - 3
      xIntKekka = left(xIntNum,xIntLen) & "," & right(xIntNum,3)		
    End If
  Case 7,8,9
    If Clng(xIntNum) < 0 And Len(xIntNum) = 7 Then		'-対応
      xIntKekka = left(xIntNum,4) & "," & right(xIntNum,3)
    Else
      xIntLen = Len(xIntNum) - 6
      xIntKekka = left(xIntNum,xIntLen) & "," & mid(xIntNum,xIntLen + 1,3) & "," & right(xIntNum,3)
    End if
  Case 10,11,12
    If Clng(xIntNum) < 0 And Len(xIntNum) = 10 Then		'-対応
      xIntLen = Len(xIntNum) - 6
      xIntKekka = Left(xIntNum,xIntLen) & "," & mid(xIntNum,xIntLen + 1,3) & "," & right(xIntNum,3)
    Else
      xIntLen = Len(xIntNum) - 9
      xIntKekka = Left(xIntNum,xIntLen) & "," & Mid(xIntNum,xIntLen + 1,3) & "," & Mid(xIntNum,xIntLen + 4,3) & "," & right(xIntNum,3)
    End if
  End Select
  
  cfKanmaformat = xIntKekka

End Function

Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML()
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.27 新規作成 by 橋本
'*  更新履歴　: Rev 13.5.29 「金額」追加 by 佐藤
'*  更新履歴　: Rev 19.10.25 テーブルレイアウトが上部と下部でズレる現象の修正 by 小川
'************************************************************************
  'JavaScript文作成
  Call asCreateMeisaiJavascript()

  Dim xIntIdxKyaku
  Dim xIntIdxHibetu
  Dim xLngGoukeiKyaku
  Dim xLngGoukeiHibetu
  'Dim xLngGoukeiKingaku 'add 不要？

  Dim xBunsekiNm 
  
	select case Cint(apIntBunsekiKingaku)
	case 0
		xBunsekiNm = "※金額は「総売上(税込)」を表示しています"
	case 1
		xBunsekiNm = "※金額は「総売上(税抜)」を表示しています"	
	case 2
		xBunsekiNm = "※金額は「純売上(税込)」を表示しています"		
	case 3
		xBunsekiNm = "※金額は「純売上(税抜)」を表示しています"
	case else
		xBunsekiNm = "※金額は「総売上(税抜)」を表示しています"	
	end select	
	
  
  xIntIdxKyaku = 0
  xIntIdxHibetu = 0
  xLngGoukeiKyaku = 0
  xLngGoukeiHibetu = 0
%>
<div id="divMeisai" style="width:820px">
  <div class="divKensakuJyoken">
    <table>
      <tr>
        <td nowrap class="cell_left" width="200px">
          売上日　： <%= Cint(apStrSelYear) %>年<%= Right("00" & apStrSelMonth,2) %>月<%= Right("00" & apStrSelDate,2) %>日(<% = WeekDayName(Weekday(apStrDate),True) %>)
        </td>
        <% If Session("Wk_ComType") = "3" Then %>
        <td nowrap class="cell_left" width="400px">
          店舗名　： <%= apStrTenpoName %>
        </td>
        <% End If %>
      </tr>
    </table>
  </div>
  <br>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
  
    <table id="tblMessage" style="width:820px;">	
    <tr>
		<td class="forMessage cell_right"><%= xBunsekiNm %></td>
    </tr>
    </table>  
    <table class="tbl_radius tbl_shadow tbl_border" style="width:820px;">
      <tr>
        <td nowrap class="cell_header cell_center" width="330px" colspan="2" rowspan="2">
          売上日報
        </td>
        <td nowrap class="cell_header cell_center" width="150px">
          組&nbsp;&nbsp;&nbsp;&nbsp;数
        </td>
        <td nowrap class="cell_header cell_center" width="150px">
          客&nbsp;&nbsp;&nbsp;&nbsp;数
        </td>
        <td nowrap class="cell_header cell_center" width="150px">
          金&nbsp;&nbsp;&nbsp;&nbsp;額
        </td>
      </tr>
      <tr>
        <td nowrap class="cell_field cell_right" width="150px">
        <% If Clng(apLngHiKumisu) <> 0 Then %>
        <%= FormatNumber(Clng(apLngHiKumisu), 0, 0, 0, -1) %>
        <% Else %>
          0
        <% End If %>
        &nbsp;組
        </td>
        <td  nowrap class="cell_field cell_right" width="150px">
        <% If Clng(apLngHiKyakusu) <> 0 Then %>
        <%= FormatNumber(Clng(apLngHiKyakusu), 0, 0, 0, -1) %>
        <% Else %>
          0
        <% End If %>
        &nbsp;名
        </td>
        <td  nowrap class="cell_field cell_right" width="150px">
        <% If Clng(apLngHiKingaku) <> 0 Then %>
			<%= FormatNumber(Clng(apLngHiKingaku), 0, 0, 0, -1) %>
        <% Else %>
			0
        <% End If %>
        &nbsp;円
        </td>
      </tr>
      <tr>
        <td nowrap class="cell_header cell_center" width="90px">
          客層コード
        </td>
        <td  nowrap class="cell_header cell_center" width="240px">
          客層名称
        </td>
        <td nowrap class="cell_field" width="150px">
        </td>
        <td nowrap class="cell_field" width="150px">
        </td>
        <td nowrap class="cell_field" width="150px">
        </td>
      </tr>
      <tr>
        <td nowrap class="cell_header cell_center" width="330px" colspan="2">
          合&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;計
        </td>
        <!-- 組数 -->
        <td nowrap class="cell_field cell_right" width="150px">
		<% 'A_日別客層Fにデータがない、かつ、入力制御あり
		If apStrResultFlg = SQL_DATA_NONE And apBlnInputable Then %>
			<label style="width:150px">
			 0
			</label>
		<% Else %>
			<label style="width:150px" id="midGoukei">
			<% If Clng(apLngHiKyakuKumisu) <> 0 Then %>
			<%= FormatNumber(Clng(apLngHiKyakuKumisu), 0, 0, 0, -1) %>
			<% Else %>
			0
			<% End If %>
			</label>
		<% End If %>
        </td>
        <!-- 客数 -->
        <td nowrap class="cell_field cell_right" width="150px">
		<% 'A_日別客層Fにデータがない、かつ、入力制御あり
		   If apStrResultFlg = SQL_DATA_NONE And apBlnInputable Then %>
		     <label style="width:150px">0</label>
		<% Else %>
		     <label style="width:150px" id="midGoukei2">
		     <% If Clng(apLngHiKyakuKyakusu) <> 0 Then %>
		     <%= FormatNumber(Clng(apLngHiKyakuKyakusu), 0, 0, 0, -1) %>
		     <% Else %>
		     0
		     <% End If %>
		     </label>
		<% End If %>
        </td>
        <!-- 金額 2013/05/30 add-->
        <td nowrap class="cell_field cell_right" width="150px">
		<% 'A_日別客層Fにデータがない、かつ、入力制御あり
		   If apStrResultFlg = SQL_DATA_NONE And apBlnInputable Then %>
		     <label style="width:150px">0</label>
		<% Else %>
		     <label style="width:150px" id="midGoukei3">
		     <% If Clng(apLngHiKyakuKingaku) <> 0 Then %>
		     <%= FormatNumber(Clng(apLngHiKyakuKingaku), 0, 0, 0, -1) %>
		     <% Else %>
		     0
		     <% End If %>
		     </label>
		<% End If %>
        </td>
      </tr>



    <% Do Until xIntIdxKyaku > Ubound(apArrKyakusouData,2)%>
      <tr class="tr-meisai"><tr>
        <% '客層コード %>
        <td nowrap class="cell_field cell_right" width="90px">
          <label id="hidKyakusou">
          <%= apArrKyakusouData(1,xIntIdxKyaku) %>
          </label>
          <input type=hidden name="hidKyakusouCd" value="<% = apArrKyakusouData(1,xIntIdxKyaku) %>">
        </td>
        <% '客層名称 %>
        <td nowrap class="cell_field cell_left" width="240px">
          <label id="hidKyakusouNM">
          <%= apArrKyakusouData(2,xIntIdxKyaku) %>
          </label>
        </td>
        <td class="cell_field cell_right" width="150px">
        <!-- 組数 -->
        <% Select Case apStrResultFlg
           'A_日別客層Fにデータがない
           Case SQL_DATA_NONE
             '入力制御あり
             If apBlnInputable Then%>
             <label id="lblKumisuu" style="width:150px">
               0
             </label>
          <% Else %>
            <input type="text" id="txtKumisuu<%= xIntIdxKyaku %>" name="txtKumisuu" onchange="afjGoukeiOfKumi(<%= xIntIdxKyaku %>)" maxlength="9" class="txt_right" 
				style="width:150px" value="0"> 
            <input type="hidden" id="hidKumisuu<%= xIntIdxKyaku %>" name="hidKumisuu">
          <% End If %>
          </td>
        <% Case Else
            xIntIdxHibetu = 0
            Do Until xIntIdxHibetu > Ubound(apArrHibetuTblData,2)
              If Clng(apArrKyakusouData(1,xIntIdxKyaku)) = Clng(apArrHibetuTblData(3,xIntIdxHibetu)) Then
                '入力制御あり
                If apBlnInputable Then %>
                <label id="lblKumisuu"style="width:150px">
                <%= cfKanmaformat(apArrHibetuTblData(4,xIntIdxHibetu)) %>
                </label>
             <% Else %>
                <input type="text" id="txtKumisuu<%=xIntIdxKyaku%>" name="txtKumisuu" onchange="afjGoukeiOfKumi(<%=xIntIdxKyaku%>)" maxlength="9" 
					value="<% = cfKanmaformat(apArrHibetuTblData(4,xIntIdxHibetu)) %>"  onfocus="this.focus();" class="txt_right" style="width:150px"> 
                <input type="hidden" id="hidKumisuu<%= xIntIdxKyaku %>" name="hidKumisuu">
             <% End If %>
              </td>
             <% xLngGoukeiHibetu = xLngGoukeiHibetu + Ccur(apArrHibetuTblData(4,xIntIdxHibetu))
                Exit Do
              End If
              xIntIdxHibetu = xIntIdxHibetu + 1
            Loop
            
            If xIntIdxHibetu > Ubound(apArrHibetuTblData,2) Then
              If apBlnInputable Then%>
              <label id="lblKumisuu"style="width:150px;text-align:right">
                0
              </label>
           <% Else %>
              <input type="text" id="txtKumisuu<%=xIntIdxKyaku%>" name="txtKumisuu" onchange="afjGoukeiOfKumi(<%=xIntIdxKyaku%>)" maxlength="9" 
				class="txt_right" style="width:150px" value="0"> 
              <input type="hidden" id="hidKumisuu<%= xIntIdxKyaku %>" name="hidKumisuu">
           <% End If%>
            </td>
         <% End If
          End Select%>
        <!-- 客数 -->
		<td nowrap class="cell_field" width="150px">
		<%	Select Case apStrResultFlg
			Case SQL_DATA_NONE
			   If apBlnInputable Then %>
			     <label id="lblKyakusuu"style="width:150px;text-align:right">0</label>
			<% Else %>
			     <input type="text" id="txtKyakusuu<%= xIntIdxKyaku %>" name="txtKyakusuu" onchange="afjGoukeiOfKyaku(<%=xIntIdxKyaku%>)"maxlength="10" 
					class="txt_right" style="width:150px" value="0">
			     <input type="hidden" id="hidKyakusuu<%= xIntIdxKyaku %>" name="hidKyakusuu">
			<% End If %>
            </td>
       <%	Case Else
				xIntIdxHibetu = 0%>
			<% Do Until xIntIdxHibetu > Ubound(apArrHibetuTblData,2)
			     If Clng(apArrKyakusouData(1,xIntIdxKyaku)) = Clng(apArrHibetuTblData(3,xIntIdxHibetu)) Then
			       If apBlnInputable Then %>
			       <label id="lblKyakusuu"style="width:150px;height:10px;text-align:right">
			       <%= cfKanmaformat(apArrHibetuTblData(5,xIntIdxHibetu)) %>
			       </label>
			    <% Else %>
			       <input type="text" id="txtKyakusuu<%= xIntIdxKyaku %>" name="txtKyakusuu" onchange="afjGoukeiOfKyaku(<%= xIntIdxKyaku %>)"maxlength="10" 
					value="<% = cfKanmaformat(apArrHibetuTblData(5,xIntIdxHibetu)) %>" class="txt_right" style="width:150px"> 
			       <input type="hidden" id="hidKyakusuu<%= xIntIdxKyaku %>" name="hidKyakusuu">
			    <% End If %>
			     </td>
			  <% xLngGoukeiKyaku = xLngGoukeiKyaku + Ccur(apArrHibetuTblData(5,xIntIdxHibetu))
			       Exit do
				End If
				xIntIdxHibetu = xIntIdxHibetu + 1
			Loop
			If xIntIdxHibetu > Ubound(apArrHibetuTblData,2) Then
			   If apBlnInputable Then %>
			     <label id="lblKyakusuu"style="width:150px;text-align:right">0</label>
			<% Else %>
			     <input type="text" id="txtKyakusuu<%= xIntIdxKyaku %>" name="txtKyakusuu" onchange="afjGoukeiOfKyaku(<%= xIntIdxKyaku %>)" maxlength="10" 
			     class="txt_right" style="width:150px" value="0">
			     <input type="hidden" id="hidKyakusuu<%= xIntIdxKyaku %>" name="hidKyakusuu">
			<% End If %>
            </td>
		<% End If
        End Select%>
        <!-- 金額 2013/05/30 add-->
		<td nowrap class="cell_field" width="150px">
		<%	Select Case apStrResultFlg
			Case SQL_DATA_NONE
			   If apBlnInputable Then %>
			     <label id="lblKingaku"style="width:150px;text-align:right">0</label>
			<% Else %>
			     <input type="text" id="txtKingaku<%= xIntIdxKyaku %>" name="txtKingaku" onchange="afjGoukeiOfKingaku(<%=xIntIdxKyaku%>)" maxlength="11" 
					class="txt_right" style="width:150px" value="0">
			     <input type="hidden" id="hidKingaku<%= xIntIdxKyaku %>" name="hidKingaku">
			<% End If %>
            </td>
       <%	Case Else
				xIntIdxHibetu = 0%>
			<% Do Until xIntIdxHibetu > Ubound(apArrHibetuTblData,2)
			     If Clng(apArrKyakusouData(1,xIntIdxKyaku)) = Clng(apArrHibetuTblData(3,xIntIdxHibetu)) Then
			       If apBlnInputable Then %>
			       <label id="lblKingaku"style="width:150px;height:10px;text-align:right">
			       <%= cfKanmaformat(apArrHibetuTblData(6,xIntIdxHibetu)) %>
			       </label>
			    <% Else %>
			       <input type="text" id="txtKingaku<%= xIntIdxKyaku %>" name="txtKingaku" onchange="afjGoukeiOfKingaku(<%= xIntIdxKyaku %>)" maxlength="11" 
					value="<% = cfKanmaformat(apArrHibetuTblData(6,xIntIdxHibetu)) %>" class="txt_right" style="width:150px"> 
			       <input type="hidden" id="hidKingaku<%= xIntIdxKyaku %>" name="hidKingaku">
			    <% End If %>
			     </td>
			  <%
			       Exit do
				End If
				xIntIdxHibetu = xIntIdxHibetu + 1
			Loop
			If xIntIdxHibetu > Ubound(apArrHibetuTblData,2) Then
			   If apBlnInputable Then %>
			     <label id="lblKingaku"style="width:150px;text-align:right">0</label>
			<% Else %>
			     <input type="text" id="txtKingaku<%= xIntIdxKyaku %>" name="txtKingaku" onchange="afjGoukeiOfKingaku(<%= xIntIdxKyaku %>)" maxlength="11" 
					class="txt_right" style="width:150px" value="0">
			     <input type="hidden" id="hidKingaku<%= xIntIdxKyaku %>" name="hidKingaku">
			<% End If %>
            </td>
		<% End If
        End Select%>        
        
          </tr>
     <% xIntIdxKyaku = xIntIdxKyaku + 1
      Loop
      apIntGyoCnt = xIntIdxKyaku%>
        </table>	

        
        <input type="hidden" name="hidKigyoCd" value="<% = apLngKigyoCd %>">
        <input type="hidden" name="hidTenpoCd" value="<% = apIntTenpoCd %>">
        <input type="hidden" name="hidUriageBi" value="<% = apStrDate %>">
        <input type="hidden" name="hidGyoCnt" value="<% = apIntGyoCnt %>">
        <input type="hidden" name="selYear"   value="<%= apStrSelYear %>">
        <input type="hidden" name="selMonth"  value="<%= apStrSelMonth %>">
        <input type="hidden" name="selDate"   value="<%= apStrSelDate %>">
        <input type="hidden" name="selTenpoList" value="<%= apIntSelTenpoCd %>">
        <input type="hidden" name="hidMeisaiCnt" value="<% = Ubound(apArrKyakusouData,2) %>">
        <input type="hidden" name="hidSysDate" value="<% = apStrSysDate %>">
        <input type="hidden" name="hidGoukei" value="<%= xLngGoukeiKyaku %>">
        <input type="hidden" name="hidGoukei2" value="<%= xLngGoukeiHibetu %>">
        <input type="hidden" name="hidSearchDispFlg" value="1">
        <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
        <% 'リセット用hidden項目 %>
        <input type="hidden" name="hidResetTenpoIdx" value="<%= apLngResetTenpoIdx %>">
        <input type="hidden" name="hidResetUriage"   value="<%= apStrResetUriage %>">
        <input type="hidden" name="hidResetYear"     value="<%= Left(apStrResetUriage,4) %>">
        <input type="hidden" name="hidResetMonth"    value="<%= Mid(apStrResetUriage,6,2) %>">
        <input type="hidden" name="hidResetDay"      value="<%= Right(apStrResetUriage,2) %>">
        <% 'ドリルダウン用hidden項目 %>
        <% Call csMoveDisp_hiddenHtml(apStrDispCount, apStrCookieCount, "1", P_CON_URL, apStrSeniMotoURL, apStrNextSearchExecuteFlg) %>
        <% 'セッションチェック用hidden項目%>
    	<% Call csSessionCheck_hiddenHtml() %>
    	</form>
    </div>
<%
End Sub
%>