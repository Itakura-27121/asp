<!-- meisai.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="./error.asp"-->
<!--#INCLUDE FILE="./meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 13.6.7   アイビー向け開発 A_日別ﾒﾆｭｰ登録時にｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ(PG_売上出庫対象登録)を実行 by 江崎
'*              : Rev 13.7.31  検索結果表示時のマスタJOIN条件から原価を外す（マスタ原価の小数以下可によるエラーに対応） by 鈴木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by 川﨑
'************************************************************************
'定数宣言
Const P_CON_TITLE = "売上メニュー別入力"
Const P_CON_UPDATE = "UPDATE"
Const P_CON_SEARCH = "SEARCH"
Const P_CON_CHANGE = "CHANGE"
Const P_CON_LOG_NAME = "taf130"
Const P_CON_JS_ECL = "../../common/javascript/ecl.js"
Const P_CON_URL = "../taf130/default.asp"

Dim apArrMeisaiTbl()        'データ保存配列(明細)
Dim apIntDataCnt            '検索結果データ件数
Dim apStrDate               '売上日
Dim apLngKigyoCd            '所属企業コード
Dim apStrSessionID          'セッションID
Dim apIntMenuCd             'メニュー部門CD
Dim apIntMenuCnt
Dim apArrTblData()          '検索結果データ配列
Dim apArrMenuData()         '検索結果データ配列
Dim apArrUseTbl()           '更新時データ格納テーブル
Dim apIntRcdNum             'レコードナンバー
Dim apIntResultFlg          '検索結果フラグ
Dim apStrKensakuNm          '検索条件名称
Dim apIntKensakuHoko        '検索方向
Dim apIntHyojiKensu         '表示件数
Dim apBlnInputable
Dim apStrTenpoName          '店舗名
Dim apStrMenuBumonName      'メニュー部門名

Dim apHiSouriage            'A_日別売上F(総売上)
Dim apHiJnuriage            'A_日別売上F(純売上)
Dim apHiKei                 'A_日別売上F(合計)
Dim apHiKumisu              'A_日別売上F(組数)
Dim apHiKyakusu             'A_日別売上F(客数)
Dim apArrHeadData()         '検索結果データ配列
Dim apArrHeadCnt            '検索結果データ

Dim apBlnBackBtn            '前へボタン表示制御
Dim apBlnNextBtn            '次へボタン表示制御

Dim apIntONFlg              '新規/更新フラグ
Dim apIntDefault_ErrCd      'エラーコード
Dim apStrDetail             'エラー内容

Call cfFormatNumber         'カンマフォーマット

'セッションチェック
If Not cfSessionCheck_t() Then
  Response.End()
End If

'ページ遷移時
If Request("hidPhase") = "CHANGE" Then

  Set objBASP = Server.CreateObject("BASP21")

  '各値を設定
  apStrSelYear     = Request("selYear")
  apStrSelMonth    = Request("selMonth")
  apStrSelDate     = Request("selDate")
  apIntKensakuHoko = Request("hidKensakuHoukou")
  apStrSysDate     = Request("hidSysDate")
  apStrSessionID   = Request("hidSessionID")
  apLngKigyoCd     = Request("hidKigyoCd")
  apIntTenpoCd     = Request("hidTenpo")
  apIntSelTenpoCd  = Request("hidSelTenpoCd")
  apIntMenuCd      = Request("selMenuBmnList")
  apStrDate        = Request("selYear") & "/" & Right("00" & Request("selMonth"),2) & "/" & Right("00" & Request("selDate"),2)
  apIntHyojiKensu  = Request("selKensu")
  apIntRcdNum      = Cint(Request("hidRcdNumber"))
  apIntNyuryokuFlg = Request("hidNyuryokuFlg")
  apStrDispCount   = Request("hidDispCount")
  apStrCookieCount = Request("hidCookieCount")
  apStrSeniMotoURL = Request("hidSeniMot")
  apStrNextSearchExecuteFlg = Request("hidNextSearchExecuteFlg")
  apLngResetTenpoIdx = Request("hidResetTenpoIdx")
  apStrResetUriage = Request("hidResetUriage")
  
  If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    apStrMenuBumonName = objBASP.Base64(Trim(CStr(Request("hidSelMenuBumonName"))), 5)
    apStrTenpoName = objBASP.Base64(Trim(CStr(Request("hidSelTenpoName"))), 5)
  End If
  
  apHiSouriage   = Request("hidHiSouriage")
  apHiJnuriage   = Request("hidHiJnuriage")
  apHiKei        = Request("hidHiKei")
  apBlnInputable = Request("hidInputable")
  
  apIntDefault_ErrCd = 0
  
  'DB接続
  If Not cfConnectDatabase Then
    apIntDefault_ErrCd = SQL_NG
    Call asDisplayMsg(apIntDefault_ErrCd)
    Response.End()
  End If
  
  Call asGetWkUpdateData()
  
  'WA_日別メニューよりデータ取得
  If Not afGetWkData() Then
    Call asDisplayMsg(apIntDefault_ErrCd)
    Response.End()
  End If
        
  'WA_日別メニュー更新
  If Not afWkUpdate() Then
    Call asDisplayMsg(apIntDefault_ErrCd)
    Response.End()
  End If
  
  '前へ/次へボタン表示制御
  Call asSetPreNextBtnDisp()
  
  '合計取得
  If Not afWkGoukei() Then
    Call asDisplayMsg(apIntDefault_ErrCd)
    Response.End()
  End If
  
  '店舗ログイン時、入力制御設定
  If Session("Wk_ComType") = "4" Then
    apBlnInputable = cfIsInputControl(CStr(Session("Wk_ComCd")),apStrDate,False)
  End If
  
  '更新ボタン設定
  If apBlnInputable Then
    apBlnImgUpdateVisible = "false"
  Else
    apBlnImgUpdateVisible = "true"
  End If
  
  '明細画面表示
  If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    Call asMakeMeisaiHTMLForSmartPhone()
  Else
    Call asMakeMeisaiHTML()
  End If
  
End If

Sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData() 
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************   
  Dim xStrMM        '月
  Dim xIntIdx       '添字
  Dim xArrTenpo
  Dim xStrTenpo
  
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
    apIntKensakuHoko = Request("hidKensakuHoukou")
    apIntHyojiKensu = Request("selKensu")
    apStrMenuBumonName = Request("hidSelMenuBumonName")
    apStrTenpoName =  Request("hidSelTenpoName")
  End If

  apStrSessionID = Session.SessionID
  apStrSysDate = cfSetdatetime()
  apStrDate = apStrSelYear & "/" & Right("00" & apStrSelMonth,2) & "/" & Right("00" & apStrSelDate,2)
  apIntMenuCd = Request("selMenuBmnList")
  apIntRcdNum     = Cint(Request("hidRcdNumber"))

  '入力制御なし(企業ログイン時)
  apBlnInputable = False
  
  '入力制御判定(店舗ログイン時)
  If Session("Wk_ComType") = "4" Then
    apBlnInputable = cfIsInputControl(apLngKigyoCd,apStrDate,False)
  End If
  
  '業態を取得
  If Not afGetGyotai() Then
    Call cfCloseDatabase
    Exit Sub
  End If

End Sub

Sub asSetPreNextBtnDisp()
'************************************************************************
'*  関数名　　: asSetPreNextBtnDisp() 
'*  機能概要　: 前へ/次へボタン表示制御
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  '前へ/次へボタン初期化
  apBlnBackBtn = "hidden"
  apBlnNextBtn = "hidden"

  Select Case apIntResultFlg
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

Function afMakeWkTbl()
'************************************************************************
'*  関数名　　: Function afMakeWkTbl() 
'*  機能概要　: Wkテーブル格納処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx
  Dim xIntSerData()
  Dim apintSerCnt
  Dim apintCnt
  Dim apintMGC
  Dim apintTemp
  Dim apTempTbl()
  Dim xStrSql

  afMakeWkTbl = False
    
  On Error Resume Next
    
  xStrSql = "SELECT"
  xStrSql = xStrSql & " M_店舗.企業CD,M_店舗.店舗CD,"
  xStrSql = xStrSql & " CASE WHEN A件数 IS NULL THEN 0 ELSE A件数 End,"
  xStrSql = xStrSql & " CASE WHEN B件数 IS NULL THEN 0 ELSE B件数 End "
  xStrSql = xStrSql & " FROM M_店舗 "
  xStrSql = xStrSql & " LEFT JOIN ("
  xStrSql = xStrSql & " SELECT 企業CD,店舗CD,COUNT(ﾒﾆｭｰCD) AS A件数 FROM M_店舗ﾒﾆｭｰ GROUP BY 企業CD,店舗CD"
  xStrSql = xStrSql & " ) AS M_店舗ﾒﾆｭｰ ON "
  xStrSql = xStrSql & " M_店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND "
  xStrSql = xStrSql & " M_店舗.店舗CD = M_店舗ﾒﾆｭｰ.店舗CD "
  xStrSql = xStrSql & " LEFT JOIN "
  xStrSql = xStrSql & " (SELECT M_店舗.企業CD,M_店舗.店舗CD,COUNT(M_ﾒﾆｭｰ.ﾒﾆｭｰCD) AS B件数 "
  xStrSql = xStrSql & " FROM M_店舗 INNER JOIN M_ﾒﾆｭｰ ON "
  xStrSql = xStrSql & " M_店舗.企業CD = M_ﾒﾆｭｰ.企業CD AND "
  xStrSql = xStrSql & " M_店舗.業態CD = M_ﾒﾆｭｰ.業態CD "
  xStrSql = xStrSql & " GROUP BY M_店舗.企業CD,M_店舗.店舗CD "
  xStrSql = xStrSql & " ) AS M_ﾒﾆｭｰ ON "
  xStrSql = xStrSql & " M_店舗.企業CD = M_ﾒﾆｭｰ.企業CD AND "
  xStrSql = xStrSql & " M_店舗.店舗CD = M_ﾒﾆｭｰ.店舗CD "
  xStrSql = xStrSql & " WHERE M_店舗.企業CD = " & apLngKigyoCd & " AND M_店舗.店舗CD = " & apIntTenpoCd
  'Response.Write(xStrSql)
    
  If cfMkArraySearchData(xStrSql,apintTemp,apTempTbl,False) = SQL_NG Then
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetHiduke(kensaku.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  End If
    
  '---*---*---BKデータ判定---*---*---
    
  'A_日別ﾒﾆｭｰF
  If Not cfIsRegistableJissekiTable("A_日別ﾒﾆｭｰF", apStrDate, apLngKigyoCd, False) Then
    apIntDefault_ErrCd = 9
    Exit Function
  End If
    
  '---*---*---BKデータ判定---*---*---

  xStrSql = "INSERT INTO WA_日別ﾒﾆｭｰ ("
  xStrSql = xStrSql & "SessionID,作成日時,企業CD,"
  xStrSql = xStrSql & "店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
  xStrSql = xStrSql & "ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称,"
  xStrSql = xStrSql & "数量,売価,原価,売価金額,原価金額)"
  xStrSql = xStrSql & " SELECT * FROM ("
  xStrSql = xStrSql & " SELECT " & apStrSessionID & " as SessionID,'" & apStrSysDate &"' AS 作成日時,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.企業CD ELSE A_日別ﾒﾆｭｰF.企業CD End AS 企業CD,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.店舗CD ELSE A_日別ﾒﾆｭｰF.店舗CD End AS 店舗CD,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN '" & apStrDate & "' ELSE A_日別ﾒﾆｭｰF.売上日 End AS 売上日,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門CD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD End AS ﾒﾆｭｰ部門CD,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰCD ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD End AS ﾒﾆｭｰCD,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門名称 End AS ﾒﾆｭｰ部門名称,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.ﾒﾆｭｰ名称 ELSE A_日別ﾒﾆｭｰF.ﾒﾆｭｰ名称 End AS ﾒﾆｭｰ名称,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.数量 End AS 数量,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.売価 ELSE A_日別ﾒﾆｭｰF.売価 End AS 売価,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN M_ﾒﾆｭｰ総合.原価 ELSE A_日別ﾒﾆｭｰF.原価 End AS 原価,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.売価金額 End AS 売価金額,"
  xStrSql = xStrSql & " CASE WHEN A_日別ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE A_日別ﾒﾆｭｰF.原価金額 End AS 原価金額 "
  xStrSql = xStrSql & " FROM (SELECT * FROM A_日別ﾒﾆｭｰF "
  xStrSql = xStrSql & " WHERE A_日別ﾒﾆｭｰF.企業CD = " & apLngKigyoCd & " AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.店舗CD = " & apIntTenpoCd & " AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.売上日 = '" & apStrDate & "') AS A_日別ﾒﾆｭｰF "
  xStrSql = xStrSql & " FULL OUTER JOIN "
    
  If apTempTbl(2,0) <> 0 Then
    xStrSql = xStrSql & " (SELECT "
    xStrSql = xStrSql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
    xStrSql = xStrSql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ.* "
    xStrSql = xStrSql & " FROM ( "
    xStrSql = xStrSql & " SELECT "
    xStrSql = xStrSql & " 企業CD,店舗CD,ﾒﾆｭｰCD,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 End AS ﾒﾆｭｰ名称,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD End AS ﾒﾆｭｰ部門CD,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新売価 ELSE 売価 End AS 売価,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新原価 ELSE 原価 End AS 原価 "
    xStrSql = xStrSql & " FROM "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ "
    xStrSql = xStrSql & " WHERE 終了日 >= '" & apStrDate & "' AND "
    xStrSql = xStrSql & " 予約日 <= '" & apStrDate & "') AS M_店舗ﾒﾆｭｰ "
    xStrSql = xStrSql & " LEFT JOIN M_店舗ﾒﾆｭｰ部門 "
    xStrSql = xStrSql & " LEFT JOIN (Select 店舗CD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.* FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xStrSql = xStrSql & " INNER JOIN M_店舗 ON M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD) AS M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xStrSql = xStrSql & " ON "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ部門.店舗CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.店舗CD AND "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xStrSql = xStrSql & " ON "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ.企業CD = M_店舗ﾒﾆｭｰ部門.企業CD AND "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ.店舗CD = M_店舗ﾒﾆｭｰ部門.店舗CD AND "
    xStrSql = xStrSql & " M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) AS M_ﾒﾆｭｰ総合 "
  Else
    xStrSql = xStrSql & " (SELECT M_店舗.店舗CD,M_ﾒﾆｭｰ総合.* "
    xStrSql = xStrSql & " FROM "
    xStrSql = xStrSql & " M_店舗 "
    xStrSql = xStrSql & " INNER JOIN "
    xStrSql = xStrSql & " (SELECT "
    xStrSql = xStrSql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD IS NULL THEN 0 ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,"
    xStrSql = xStrSql & " CASE WHEN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 End AS ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,"
    xStrSql = xStrSql & " M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,"
    xStrSql = xStrSql & " M_ﾒﾆｭｰ.* "
    xStrSql = xStrSql & " FROM ( "
    xStrSql = xStrSql & " SELECT "
    xStrSql = xStrSql & " 企業CD,業態CD,ﾒﾆｭｰCD,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新ﾒﾆｭｰ名称 ELSE ﾒﾆｭｰ名称 End AS ﾒﾆｭｰ名称,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新ﾒﾆｭｰ部門CD ELSE ﾒﾆｭｰ部門CD End AS ﾒﾆｭｰ部門CD,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新売価 ELSE 売価 End AS 売価,"
    xStrSql = xStrSql & " CASE WHEN 新予約日 <= '" & apStrDate & "' THEN 新原価 ELSE 原価 End AS 原価 "
    xStrSql = xStrSql & " FROM "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ "
    xStrSql = xStrSql & " WHERE 終了日 >= '" & apStrDate & "' AND "
    xStrSql = xStrSql & " 予約日 <= '" & apStrDate & "') AS M_ﾒﾆｭｰ "
    xStrSql = xStrSql & " LEFT JOIN M_ﾒﾆｭｰ部門 "
    xStrSql = xStrSql & " LEFT JOIN M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xStrSql = xStrSql & " ON "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ部門.企業CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD AND "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ部門.業態CD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD AND "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xStrSql = xStrSql & " ON "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ.企業CD = M_ﾒﾆｭｰ部門.企業CD AND "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ.業態CD = M_ﾒﾆｭｰ部門.業態CD AND "
    xStrSql = xStrSql & " M_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD) AS M_ﾒﾆｭｰ総合 "
    xStrSql = xStrSql & " ON "
    xStrSql = xStrSql & " M_店舗.企業CD = M_ﾒﾆｭｰ総合.企業CD AND "
    xStrSql = xStrSql & " M_店舗.業態CD = M_ﾒﾆｭｰ総合.業態CD "
    xStrSql = xStrSql & " ) AS M_ﾒﾆｭｰ総合 " 
  End If
  xStrSql = xStrSql & " ON "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.企業CD = M_ﾒﾆｭｰ総合.企業CD AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.店舗CD = M_ﾒﾆｭｰ総合.店舗CD AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰ部門CD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰ部門CD AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.ﾒﾆｭｰCD = M_ﾒﾆｭｰ総合.ﾒﾆｭｰCD AND "
  xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.売価 = M_ﾒﾆｭｰ総合.売価 "
  'xStrSql = xStrSql & " A_日別ﾒﾆｭｰF.原価 = M_ﾒﾆｭｰ総合.原価 "
  xStrSql = xStrSql & " ) AS AM_ﾒﾆｭｰ "
  xStrSql = xStrSql & " WHERE AM_ﾒﾆｭｰ.企業CD = " & apLngKigyoCd & " AND "
  xStrSql = xStrSql & " AM_ﾒﾆｭｰ.店舗CD = " & apIntTenpoCd & " AND "
  xStrSql = xStrSql & " AM_ﾒﾆｭｰ.売上日 = '" & apStrDate & "'"
  If apIntMenuCd <> "" Then
    xStrSql = xStrSql & " AND AM_ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & apIntMenuCd
  End If
  'Response.Write(xStrSql)
  Select Case cfExecSql(xStrSql)
  Case False
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetM_Data(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  End Select

  '見出し用データ取得
  Call afMakeHeadSQL(xStrSql)
    
  Select Case cfMkArraySearchData(xStrSql,apArrHeadCnt,apArrHeadData,False)       '検索データの取得
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetM_Data(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  Case SQL_SUCCESS
    apHiSouriage = apArrHeadData(0,0)               'A_日別売上F(総売上)
    apHiJnuriage = apArrHeadData(1,0)               'A_日別売上F(純売上)
    apHiKei        = apArrHeadData(2,0)             'A_日別売上F(合計)
  Case else
    apHiSouriage = 0
    apHiJnuriage = 0
    apHiKei      = 0
  End Select  
    
  afMakeWkTbl = True
    
End Function

Function afGetWkData()
'************************************************************************
'*  関数名      : Function afGetWkData() 
'*  機能概要    : Wkテーブルデータの検索()
'*  引数        : 無し
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'************************************************************************
  Dim apIntSerCnt
  Dim xIntSerData()
  Dim xStrSql
  
  afGetWkData = False
  
    '店舗名称を取得
    xStrSql = ""
    xStrSql = xStrSql & "SELECT"
    xStrSql = xStrSql & " [M_店舗].[店舗名称]"
    xStrSql = xStrSql & " FROM [M_店舗] WITH(NOLOCK)"
    xStrSql = xStrSql & " WHERE EXISTS "
    xStrSql = xStrSql & "(SELECT * FROM "
    xStrSql = xStrSql & "("
    xStrSql = xStrSql & cfGetSelectedTenpoSubQuery(G_CON_FC_MODE_NORMAL, Session("wk_ComCd"), Session("LogonId"), G_CON_TENPO_KBN_TENPO, Request("Select_Common_KitenDay"), Session("wk_ComCd"), apIntSelTenpoCd)
    xStrSql = xStrSql & ") AS WK_店舗"
    xStrSql = xStrSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
    xStrSql = xStrSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    xStrSql = xStrSql & ")"
    
    Select Case cfGetSearchData(xStrSql, apStrTenpoName, False)
    Case SQL_DATA_NONE, SQL_NG
        apIntDefault_ErrCd = SQL_NG
        Call csOutputLogTxt(Err.number, "GetWkDate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
        Exit Function
    End Select
  
  
  xStrSql = "SELECT *"
  xStrSql = xStrSql & " FROM WA_日別ﾒﾆｭｰ"
  xStrSql = xStrSql & " WHERE SessionID = " & apStrSessionID
  xStrSql = xStrSql & " AND 作成日時= '" & apStrSysDate & "' "
  xStrSql = xStrSql & " ORDER BY ﾒﾆｭｰCD"
   
  'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
  apIntResultFlg =  cfMkSearchTbl(xStrSql,apIntKensakuHoko,apIntHyojiKensu,apIntRcdNum,apIntDataCnt,apArrMeisaiTbl,False)
  Select Case apIntResultFlg
  Case SQL_DATA_NONE
    apIntDefault_ErrCd = SQL_DATA_NONE
    Exit Function
  Case SQL_DATA_DEL           '他ユーザからのデータ削除時の処理
    apIntDefault_ErrCd = SQL_DATA_DEL
    Exit Function
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(Err.number, "GetWkDate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",Session("PROCID"))
    Exit Function
  End Select

  afGetWkData = True
    
End Function

Function afMakeHeadSQL(ByRef rStrSql)
'************************************************************************
'*  関数名　　: Function asMakeHeadSQL() 
'*  機能概要　: SQL文作成処理(A_日別売上F)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************

  rStrSql = "SELECT 総売上,純売上,純売上 + 消費税 - 内税消費税 AS 合計"
  rStrSql = rStrSql & " FROM A_日別売上F"
  rStrSql = rStrSql & " WHERE 企業CD=" & apLngKigyoCd
  rStrSql = rStrSql & " AND 店舗CD =" & apIntTenpoCd
  rStrSql = rStrSql & " AND 売上日='" & apStrDate & "';"
    
End Function

Function afWkGoukei()
'************************************************************************
'*  関数名　　: Function afWkGoukei() 
'*  機能概要　: Wkテーブルデータの合計値取得()
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xIntDataCnt
  Dim xStrSql
  Dim xIntIdx

  afWkGoukei = False
    
  xStrSql = "SELECT"
  xStrSql = xStrSql   & " CASE WHEN SUM(数量) IS NULL THEN 0 ELSE SUM(数量) END AS 数量の合計,"
  xStrSql = xStrSql   & " CASE WHEN SUM(売価金額) IS NULL THEN 0 ELSE SUM(売価金額) END AS 売価金額の合計,"
  xStrSql = xStrSql   & " CASE WHEN SUM(原価金額) IS NULL THEN 0 ELSE SUM(原価金額) END AS 原価金額の合計 "
  xStrSql = xStrSql   & " FROM WA_日別ﾒﾆｭｰ"
  xStrSql = xStrSql   & " WHERE SessionID = " & apStrSessionID
  xStrSql = xStrSql   & " AND 作成日時= '" & apStrSysDate & "' "
                
  Select Case cfMkArraySearchData(xStrSql,xIntDataCnt,apArrMenuData,False)
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    apStrDetail = "afGetM_Data(meisai.asp):" & ERR.DESCRIPTION & "【SQL】" & xStrSql
    Call csOutputLogTxt(ERR.NUMBER, apStrDetail, "Error", P_CON_LOG_NAME)
    Exit Function
  Case SQL_DATA_NONE      
    apIntDefault_ErrCd = SQL_DATA_NONE
    Exit Function
  End Select

  afWkGoukei = True

End Function

Function afDelete()
'************************************************************************
'*  関数名　　: Function afDelete() 
'*  機能概要　: 既存データの削除
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xStrSql
  
  afDelete = False
    
  xStrSql = "DELETE FROM A_日別ﾒﾆｭｰF"
  xStrSql = xStrSql & " WHERE 企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND 店舗CD = " & apIntTenpoCd
  xStrSql = xStrSql & " AND 売上日 = '"& apStrDate & "'"
  If apIntMenuCd <> "" Then
    xStrSql = xStrSql & " AND ﾒﾆｭｰ部門CD = " & apIntMenuCd 
  End If
    
  If Not cfExecSql(xStrSql) Then
    'ロールバック
    objConn.RollbackTrans
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(Err.number, "afDelete(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
    Exit Function
  End If
    
  afDelete = True
    
End Function

Function afUpdateData()
'************************************************************************
'*  関数名　　: Function afUpdateData() 
'*  機能概要　: WKからデータ取得(更新登録時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xIntCnt
  Dim xStrSysDate
  Dim xStrSql

  'ｼｽﾃﾑ日付取得
  xStrSysDate = cfSetDatetime()
    
  afUpdateData = False
    
  xStrSql = "SELECT "
  xStrSql = xStrSql & apLngKigyoCd & "," & apIntTenpoCd & ",売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,"
  xStrSql = xStrSql & " CASE WHEN ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 IS NULL THEN '' ELSE ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 END,"
  xStrSql = xStrSql & " CASE WHEN ﾒﾆｭｰ部門名称 IS NULL THEN '' ELSE ﾒﾆｭｰ部門名称 END,"
  xStrSql = xStrSql & " CASE WHEN ﾒﾆｭｰ名称 IS NULL THEN '' ELSE ﾒﾆｭｰ名称 END ,"
  xStrSql = xStrSql & " 数量,売価,原価,売価金額,原価金額,'" & Session("LogonID") & "','" & xStrSysDate & "' "
  xStrSql = xStrSql & " FROM WA_日別ﾒﾆｭｰ WHERE SessionID = " & apStrSessionID & " AND 作成日時 = '" & apStrSysDate & "' "

  Select Case cfMkArraySearchData(xStrSql,xIntCnt,apArrUseTbl,False)
  Case SQL_NG
    'ロールバック
    objConn.RollbackTrans
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(Err.number, "afUpdateData(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error", P_CON_LOG_NAME)
    Exit Function
  Case SQL_DATA_NONE
    'ロールバック
    objConn.RollbackTrans
    apIntDefault_ErrCd = 2
    Exit Function
  End Select
    
  afUpdateData = true
    
end Function

Function afWkUpdate()
'************************************************************************
'*  関数名　　: Function afWkUpdate() 
'*  機能概要　: Wkテーブル更新登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'*          　: Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
  Dim xIntIdx
  Dim xStrSql
    
  afWkUpdate  = False

  'トランザクション
  objConn.BeginTrans  
    
  For xIntIdx = 0 To Ubound(apArrUseTbl,2)
    If apArrUseTbl(0,xIntIdx) <> "" Then
      xStrSql = "UPDATE WA_日別ﾒﾆｭｰ SET "
      xStrSql = xStrSql & "数量=" & apArrUseTbl(9,xIntIdx) & ","
      xStrSql = xStrSql & "売価金額=" & apArrUseTbl(12,xIntIdx) & ","
      xStrSql = xStrSql & "原価金額=" & apArrUseTbl(13,xIntIdx) & " "
      xStrSql = xStrSql & "WHERE SessionID = " & apStrSessionID & " "
      xStrSql = xStrSql & "AND 作成日時 = '" & apStrSysDate & "' "
      xStrSql = xStrSql & "AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & apArrUseTbl(3,xIntIdx) & " "
      xStrSql = xStrSql & "AND ﾒﾆｭｰ部門CD = " & apArrUseTbl(4,xIntIdx) & " "
      xStrSql = xStrSql & "AND ﾒﾆｭｰCD = '" & apArrUseTbl(5,xIntIdx) & "' "
      xStrSql = xStrSql & "AND 売価 =" & apArrUseTbl(10,xIntIdx) & " "
      xStrSql = xStrSql & "AND 原価 =" & apArrUseTbl(11,xIntIdx) 
      If Not cfExecSql(xStrSql) Then
        'ロールバック
        objConn.RollbackTrans
        apIntDefault_ErrCd = SQL_NG
        Call csOutputLogTxt(Err.number, "afWkUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
        Exit Function
      End If
    End If
  Next
  
  'コミット
  objConn.CommitTrans
        
  afWkUpdate  = True

End Function

Sub asGetWkUpdateData
'************************************************************************
'*  関数名　　: sub asGetWkUpdateData() 
'*  機能概要　: データ取得(改ページ、更新時)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xIntIdx
    
  apIntMenuCnt = Request("hidMenuCnt")            'ﾒﾆｭｰ数取得
  apStrDate = Request("hidDate")                      '対象日付
  apHiSouriage = Request("hidHiSouriage")     '売上日報総売上
  apHiJnuriage = Request("hidHiJnuriage")     '売上日報純売上
  apHiKei = Request("hidHiKei")
  apStrSysDate = Request("hidSysDate")
  apIntMenuCd = Request("selMenuBmnList")
  If Session("Wk_ComType") <> "4" Then
    apIntTenpoCd = Request("hidTenpo")                '店舗CD
  End If
  apStrSessionID =  Request("hidSessionID")
    
  Redim Preserve apArrUseTbl(13,apIntMenuCnt-1)
  For xIntIdx = 0 To apIntMenuCnt-1
    apArrUseTbl(0,xIntIdx) = apStrSessionID                         'セッションID
    apArrUseTbl(1,xIntIdx) = apStrSysDate                               '作成日付
    apArrUseTbl(3,xIntIdx) = Request("hidGroupCd" & xIntIdx & "")       'グループCD
    apArrUseTbl(4,xIntIdx) = Request("hidBumonCd" & xIntIdx & "")       'メニュー部門CD
    apArrUseTbl(5,xIntIdx) = Request("hidMenuCd" & xIntIdx & "")        'メニューCD
    apArrUseTbl(9,xIntIdx) = Request("hidSuryo" & xIntIdx & "")       '数量
    apArrUseTbl(10,xIntIdx) = Request("hidBaika" & xIntIdx & "")        '売価
    apArrUseTbl(11,xIntIdx) = Request("hidGenka" & xIntIdx & "")        '原価
    apArrUseTbl(12,xIntIdx) = Request("hidBaikaKin" & xIntIdx & "") '売価金額
    apArrUseTbl(13,xIntIdx) = Request("hidGenkaKin" & xIntIdx & "") '原価金額
  Next
    
End Sub

Function afSelect()
'************************************************************************
'*  関数名　　: Function afSelect() 
'*  機能概要　: 既存データの検索
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　: 処理終了メッセージ用
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'************************************************************************
  Dim xIntCnt
  Dim xArrData()
  Dim xStrSql

  afSelect = False
    
  xStrSql = "SELECT"
  xStrSql = xStrSql & " 企業CD FROM A_日別ﾒﾆｭｰF"
  xStrSql = xStrSql & " WHERE 企業CD = " & apLngKigyoCd
  xStrSql = xStrSql & " AND "
  xStrSql = xStrSql & " 店舗CD = " & apIntTenpoCd
  xStrSql = xStrSql & " AND 売上日 = '"& apStrDate & "'"
  If apIntMenuCd <> "" Then
    xStrSql = xStrSql & " AND ﾒﾆｭｰ部門CD = " & apIntMenuCd 
  End If
    
  Select Case cfMkArraySearchData(xStrSql,xIntCnt,xArrData,False) '検索データの取得
  Case SQL_NG
    apIntDefault_ErrCd = SQL_NG
    Call csOutputLogTxt(Err.number, "afSelect(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
    Exit Function
  Case SQL_DATA_NONE      
    apIntONFlg = 0
  Case SQL_SUCCESS
    apIntONFlg = 1
  End Select
    
  afSelect = True
End Function

Function afUpdate
'************************************************************************
'*  関数名　　: Function afUpdate()
'*  機能概要　: データ登録
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.7.5 新規作成 by 橋本
'*          　: Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  　　　　　: Rev 13.6.7 アイビー向け開発 A_日別ﾒﾆｭｰ登録時にｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ(PG_売上出庫対象登録)を実行 by 江崎
'************************************************************************
  Dim xIntIdx
  Dim xStrSysDate
  Dim xStrSql
  Dim xIntCnt

On Error Resume Next

  'システム日付取得
  xStrSysDate = cfSetDatetime()
    
  afUpdate  = False
    
  xIntCnt = 0   'INSERT件数
    
  For xIntIdx = 0 To Ubound(apArrUseTbl,2)
    If apArrUseTbl(0,xIntIdx) <> "" then
      If Ccur(apArrUseTbl(9,xIntIdx)) <> 0 Then
        xStrSql = "INSERT INTO A_日別ﾒﾆｭｰF"
        xStrSql = xStrSql & " (企業CD,店舗CD,売上日,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門名称,ﾒﾆｭｰ名称,数量,"
        xStrSql = xStrSql & "売価,原価,売価金額,原価金額,ﾕｰｻﾞID,更新日付) VALUES ("
        xStrSql = xStrSql & apArrUseTbl(0,xIntIdx) & "," & apArrUseTbl(1,xIntIdx) & ",'" & apArrUseTbl(2,xIntIdx) & "',"
        xStrSql = xStrSql & "" & apArrUseTbl(3,xIntIdx) & "," & apArrUseTbl(4,xIntIdx) & ",'" & apArrUseTbl(5,xIntIdx) & "','" & apArrUseTbl(6,xIntIdx) & "',"
        xStrSql = xStrSql & "'" & apArrUseTbl(7,xIntIdx) & "','" & apArrUseTbl(8,xIntIdx) & "'," & apArrUseTbl(9,xIntIdx) & "," & apArrUseTbl(10,xIntIdx) & ","
        xStrSql = xStrSql & "" & apArrUseTbl(11,xIntIdx) & "," & apArrUseTbl(12,xIntIdx) & "," & apArrUseTbl(13,xIntIdx) & ","
        xStrSql = xStrSql & "'" & apArrUseTbl(14,xIntIdx) & "','" & xStrSysDate & "')"
        
        If Not cfExecSql(xStrSql) Then
          apIntDefault_ErrCd = SQL_NG
          Call csOutputLogTxt(Err.number, "afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
          Exit For
        End If

		'-- add-sta Rev 13.6.7    
		'"PG_売上出庫対象登録"を作成するストアドを実行(引数:企業CD、店舗CD、売上日)
		xStrSql = "PG_売上出庫対象登録 " & _
		           apArrUseTbl(0,xIntIdx) & _
		       "," & apArrUseTbl(1,xIntIdx) & _
		       ",'" & apArrUseTbl(2,xIntIdx) & "'"

        objConn.EXECUTE xStrSql
        If err <> 0 Then
          apIntDefault_ErrCd = SQL_NG
          Call csOutputLogTxt(Err.number, "afUpdate(meisai.asp):" & Err.Description & "【SQL】" & xStrSql, "Error",P_CON_LOG_NAME)
          Exit For
        End If
        '-- add-end Rev 13.6.7    

        xIntCnt = xIntCnt + 1
      End If
    End If
  Next
    
  'INSERT件数が0件かつA_日別ﾒﾆｭｰFにデータがなかった場合
  If Cint(xIntCnt) = 0 And apIntONFlg = 0 And apIntDefault_ErrCd <> SQL_NG Then
    apIntDefault_ErrCd = 4
  End If

  afUpdate  = True
    
End Function


Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML()
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'************************************************************************
  'JavaScript文作成
  Call asCreateMeisaiJavascript()

  Dim xIntIdx       '添字
%>
  <div class="divKensakuJyoken" style="height:30px;<% If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then _
  Response.Write "width:800px" Else Response.Write "width:820px" End If %>">
    <table>
      <tr>
        <td nowrap class="cell_left" width="70px">
          売上日　： 
        </td>
        <td nowrap class="cell_left" width="140px">
          <%= Cint(apStrSelYear) %>年<%= Right("00" & apStrSelMonth,2) %>月<%= Right("00" & apStrSelDate,2) %>日(<% = WeekDayName(Weekday(apStrDate),True) %>)
        </td>
        <% If Session("Wk_ComType") = "3" Then %>
        <td nowrap class="cell_left" width="70px">
          店舗名　： 
        </td>
        <td class="cell_left" width="240px">
          <%= apStrTenpoName %>
        </td>
        <% End If %>
        <td nowrap class="cell_left" width="110px">
          メニュー部門　： 
        </td>
        <% If Session("Wk_ComType") = "3" Then %>
        <td class="cell_left" width="210px">
        <% Else %>
        <td class="cell_left" width="480px">
        <% End If %>
        <%= apStrMenuBumonName %>
        </td>
      </tr>
    </table>
  </div>
  <br>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post">
    <table width="820px">
      <tr>
        <td class="cell_left" width="155px">
          <img src="<%= G_CON_IMG_BTN_SUB_PREV_DATA %>" class="img_button" id="btnPrevData" alt="前のデータ"
               onclick="if(afjChkUpdate()){asjMovePrevPage();}" style="visibility:<%= apBlnBackBtn %>">
        </td>
        <td width="480px">
          <table width="470px">
            <tr>
              <td class="cell_header cell_center" nowrap>
                件数：<%= apIntDataCnt %>件 (
				<select id="selPage" name="selPage" onchange="if(afjChkUpdate()){asjMoveSelPage(this.value);}else{asjSetPreData();}" onfocus="asjGetPreData(this.value)">
				<% For xIntIdx = 1 to (Clng(apIntDataCnt) + Clng(apIntHyojiKensu)-1)\Clng(apIntHyojiKensu)
				     If xIntIdx = Clng(apIntRcdNum) / Clng(apIntHyojiKensu) + 1 Then
			    %><option value="<%= xIntIdx %>" selected><%= xIntIdx %></option><%
				     Else
				%><option value="<%= xIntIdx %>"><%= xIntIdx %></option><%
				     End If
				   Next%>
				</select>
				/ <% = (apIntDataCnt + Cint(apIntHyojiKensu) - 1) \ Cint(apIntHyojiKensu) %>ページ）
              </td>
            </tr>
          </table>
        </td>
        <td class="cell_right" width="155px">
          <img src="<%= G_CON_IMG_BTN_SUB_NEXT_DATA %>" class="img_button" id="btnNextData" alt="次のデータ"
               onclick="if(afjChkUpdate()){asjMoveNextPage();}" style="visibility:<%= apBlnNextBtn %>">
        </td>
      </tr>
    </table>
    <br>
    <table class="tbl_radius tbl_shadow tbl_border" width="820px">
      <tr>
        <td nowrap class="cell_header cell_center" width="100px" rowspan="2">
          売上日報
        </td>
        <td class="cell_header cell_center" width="235px" nowrap>
          総売上
        </td>
        <td class="cell_header cell_center" width="235px" nowrap>
          純売上
        </td>
        <td class="cell_header cell_center" width="235px" nowrap>
          合計
        </td>
      </tr>
      <tr>
        <td width="235px" class="cell_field cell_right" nowrap>
        <% If Clng(apHiSouriage) = 0 Then
             Response.Write "0"
           Else
             Response.Write(FormatNumber(apHiSouriage,0,0,0,-1)) 
           End If %>
        </td>
        <td width="235px" class="cell_field cell_right" nowrap>
        <% If Clng(apHiJnuriage) = 0 Then
             Response.Write "0"
           Else
             Response.Write(FormatNumber(apHiJnuriage,0,0,0,-1))
           End If %>
        </td>
        <td width="235px" class="cell_field cell_right" nowrap>
        <% If Clng(apHiKei) = 0 Then
             Response.Write "0"
           Else
             Response.Write(FormatNumber(apHiKei,0,0,0,-1))
           End If %>
        </td>
      </tr>
    </table>
    <table id="tblMeisai" class="tbl_radius tbl_shadow tbl_border" width="820px">
      <tr>
        <td class="cell_header cell_center" width="100px" nowrap>
          メニューコード
        </td>
        <td class="cell_header cell_center" width="220px" nowrap>
          メニュー名称
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          売価
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          原価
        </td>
        <td class="cell_header cell_center" width="80px" nowrap>
          数量
        </td>
        <% If Not apBlnInputable Then %>
        <td class="cell_header cell_center" width="120px" nowrap>
          売価金額
          <input type="button" onclick="asjChangeInput('<%= Ubound(apArrMeisaiTbl,2) %>')" 
                 value="入力" id="btnInput" name="btnInput">
        </td>
        <% Else %>
        <td class="cell_header cell_center" width="105px" nowrap>
          売価金額
        </td>
        <% End If %>
        <td class="cell_header cell_center" width="92px" nowrap>
          粗利
        </td>
      </tr>
      <tr>
        <td width="480px" class="cell_header tbl_border cell_center" colspan="4" nowrap>
          合&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;計
        </td>
        <td width="80px" class="cell_field tbl_border cell_right" nowrap>
          <label id="midSuryo">
          <%= formatnumber(apArrMenuData(0,0),0,-1,0,-1) %>
          </label>
        </td>
        <td width="105px" class="cell_field tbl_border cell_right" nowrap>
          <label id="midBaika">
          <%= formatnumber(apArrMenuData(1,0),0,-1,0,-1) %>
          </label>
        </td>
        <td width="85px" class="cell_field tbl_border cell_right" nowrap>
          <label id="midArari">
          <%= formatnumber(Ccur(apArrMenuData(1,0)) - Ccur(apArrMenuData(2,0)),0,-1,0,-1) %>
          </label>
        </td>
      </tr>
      <% xIntIdx = 0 
         For xIntIdx = 0 To Ubound(apArrMeisaiTbl,2) %>
      <tr>
        <td width="100px" class="cell_field tbl_border cell_right" nowrap>
          <label id="txtMenuCd<%= xIntIdx %>" >
          <%= apArrMeisaiTbl(7,xIntIdx) %>
          </label>
        </td>
        <td width="220px" class="cell_field tbl_border cell_left" nowrap>
          <label id="txtMenuNm<%= xIntIdx %>" >
          <%= apArrMeisaiTbl(10,xIntIdx) %>
          </label>&nbsp
        </td>
        <td width="80px" class="cell_field tbl_border cell_right" nowrap>
          <label id="txtBaika<%= xIntIdx %>" >
          <%= formatnumber(apArrMeisaiTbl(12,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td width="80px" class="cell_field tbl_border cell_right" nowrap>
          <label id="txtGenka<%= xIntIdx %>" >
          <%= formatnumber(apArrMeisaiTbl(13,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td width="80px" class="cell_field tbl_border cell_right" nowrap>                   
        <% If Not apBlnInputable Then %>
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type=text id="txtSuryo<%=xIntIdx%>" name="txtSuryo<%=xIntIdx%>" maxlength="8" class="txt_right txt_100per"
            value="<%= formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1) %>"
            onchange="if(afjChange(<%=xIntIdx%>)){this.onchange();}">
            <% Else %>
            <div id="lblSuryo<%=xIntIdx%>" class="numberArea" style="float:right; width:90%;"><% cwStr(formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1)) %></div>
            <input type="hidden" id="txtSuryo<%=xIntIdx%>" name="txtSuryo<%=xIntIdx%>"  value="<% cwStr(apArrMeisaiTbl(11,xIntIdx)) %>" />
            <% End If %>
        <% Else %>
          <%= formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1)%>
          <input type="hidden" name="txtSuryo<%= xIntIdx %>" value="<%= formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1) %>">
        <% End If %>
        </td>
        <td width="105px" class="cell_field tbl_border cell_right" nowrap>
          <label id="labelBaikagaku<%= xIntIdx %>" style="display:block">
          <%= formatnumber(apArrMeisaiTbl(14,xIntIdx),0,-1,0,-1) %>
          </label>
            <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
            <input type=text id="txtBaikagaku<%= xIntIdx %>" name="txtBaikagaku<%= xIntIdx %>" maxlength="11" class="txt_right txt_100per" style="display:none"
             value="<%= formatnumber(apArrMeisaiTbl(14,xIntIdx),0,-1,0,-1) %>"
             onchange="asjChgBaika(<%= xIntIdx %>)">
            <% Else %>
            <div id="lblBaikagaku<%= xIntIdx %>" class="numberArea" style="float:right; width:90%; display:none;"><% cwStr(formatnumber(apArrMeisaiTbl(14,xIntIdx),0,-1,0,-1)) %></div>
            <input type="hidden" id="txtBaikagaku<%= xIntIdx %>" name="txtBaikagaku<%= xIntIdx %>"  value="<% cwStr(apArrMeisaiTbl(14,xIntIdx)) %>" />
            <% End If %>
        </td>
        <td width="85px" class="cell_field tbl_border cell_right" nowrap>
          <label id="txtArari<%= xIntIdx %>" >
          <%= Formatnumber(Ccur(apArrMeisaiTbl(14,xIntIdx)) - Ccur(apArrMeisaiTbl(15,xIntIdx)),0,-1,0,-1) %>
          </label>
        </td>
      </tr>
      <% Next %>
    </table>
    <% For xIntIdx = 0 To Ubound(apArrMeisaiTbl,2) %>
    <input type="hidden" name="hidGroupCd<%= xIntIdx %>"  value="<%= apArrMeisaiTbl(5,xIntIdx) %>">
    <input type="hidden" name="hidBumonCd<%= xIntIdx %>"  value="<%= apArrMeisaiTbl(6,xIntIdx) %>">
    <input type="hidden" name="hidMenuCd<%= xIntIdx %>"   value="<%= apArrMeisaiTbl(7,xIntIdx) %>">
    <input type="hidden" name="hidGroupNm<%= xIntIdx %>"  value="<%= apArrMeisaiTbl(8,xIntIdx) %>">
    <input type="hidden" name="hidBumonNm<%= xIntIdx %>"  value="<%= apArrMeisaiTbl(9,xIntIdx) %>">
    <input type="hidden" name="hidMenuNm<%= xIntIdx %>"   value="<%= apArrMeisaiTbl(10,xIntIdx) %>">
    <input type="hidden" id="hidSuryo<%= xIntIdx %>" name="hidSuryo<%= xIntIdx %>"    value="<%= apArrMeisaiTbl(11,xIntIdx) %>">
    <input type="hidden" id="hidBaika<%= xIntIdx %>" name="hidBaika<%= xIntIdx %>"    value="<%= apArrMeisaiTbl(12,xIntIdx) %>">
    <input type="hidden" id="hidGenka<%= xIntIdx %>" name="hidGenka<%= xIntIdx %>"    value="<%= apArrMeisaiTbl(13,xIntIdx) %>">
    <input type="hidden" id="hidGenkaKin<%= xIntIdx %>" name="hidGenkaKin<%= xIntIdx %>" value="<%= Ccur(apArrMeisaiTbl(15,xIntIdx)) %>">
    <input type="hidden" id="hidBaikaKin<%= xIntIdx %>" name="hidBaikaKin<%= xIntIdx %>" value="<%= Ccur(apArrMeisaiTbl(14,xIntIdx)) %>">
    <input type="hidden" id="hidArari<%= xIntIdx %>" name="hidArari<%= xIntIdx %>"    value="<%= Ccur(apArrMeisaiTbl(14,xIntIdx)) - Ccur(apArrMeisaiTbl(15,xIntIdx)) %>">
    <% Next
       apIntMenuCnt = xIntIdx %>
    <input type="hidden" name="hidkbn"    value="<%= apIntkbn %>">
    <input type="hidden" id="hidBaikaG" name="hidBaikaG" value="<%= apArrMenuData(1,0) %>">
    <input type="hidden" id="hidArariG" name="hidArariG" value="<%= Ccur(apArrMenuData(1,0)) - Ccur(apArrMenuData(2,0)) %>">
    <input type="hidden" id="hidSuryoG" name="hidSuryoG" value="<%= apArrMenuData(0,0) %>">
    <input type="hidden" name="selKensu"  value="<%= apIntHyojiKensu %>">
    <input type="hidden" name="selYear"   value="<%= apStrSelYear %>">
    <input type="hidden" name="selMonth"  value="<%= apStrSelMonth %>">
    <input type="hidden" name="selDate"   value="<%= apStrSelDate %>">
    <% '表示件数 %>
    <input type="hidden" id="hidSelKensu" name="hidSelKensu" value="<%= apIntHyojiKensu %>">
    <% '売上日 %>
    <input type="hidden" id="hidDate" name="hidDate" value="<%= apStrDate %>">
    <% '店舗コード %>
    <input type="hidden" id="hidTenpo_MEISAI" name="hidTenpo" value="<%= apIntTenpoCd %>">
    <% '企業コード %>
    <input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="<%= apLngKigyoCd %>">             
    <% 'メニュー部門コード %>
    <input type="hidden" id="selMenu" name="selMenu" value="<%= apIntMenuCd%>">
    <% 'ページ件数 %>
    <input type="hidden" id="hidMenuCnt" name="hidMenuCnt" value="<%= apIntMenuCnt%>">
    <% 'セッションID %>
    <input type="hidden" id="hidSessionID" name="hidSessionID" value="<%= apStrSessionID %>">
    <% '作成日時 %>
    <input type="hidden" id="hidSysDate" name="hidSysDate" value="<%= apStrSysDate %>" >
    <% '検索方向 %>
    <input type="hidden" name="hidKensakuHoukou" value="0">
    <% '開始レコード位置 %>
    <input type="hidden" id="hidRcdNumber" name="hidRcdNumber" value=<%= apIntRcdNum %>>
    <% '明細件数 %>
    <input type="hidden" id="hidMeisaiCnt" name="hidMeisaiCnt" value=<%= Ubound(apArrMeisaiTbl,2) %>>
    <% 'ボタンモード %>
    <input type="hidden" id="hidBtnMode" name="hidBtnMode"   value=<%= Request("hidBtnMode") %>>
    <% '選択店舗表示順 %>
    <input type="hidden" id="hidSelTenpoCd_MEISAI"   name="hidSelTenpoCd" value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="hidGyotaiCd"   name="hidGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" id="hidHiSouriage" name="hidHiSouriage" value="<%= apHiSouriage %>">
    <input type="hidden" id="hidHiJnuriage" name="hidHiJnuriage" value="<%= apHiJnuriage %>">
    <input type="hidden" id="hidHiKei" name="hidHiKei" value="<%= apHiKei %>">
    <input type="hidden" id="hidNyuryokuFlg" name="hidNyuryokuFlg" value="0">
    <input type="hidden" id="hidInputable" name="hidInputable" value="<%= apBlnInputable %>">
    <input type="hidden" id="hidSelMenuBumonName_MEISAI" name="hidSelMenuBumonName" value="<%= apStrMenuBumonName %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNendoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" id="hidSelGyotaiCd" name="hidSelGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" name="hidSelGyotaiName" value="<%= Request("hidSelGyotaiName") %>">
    <input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<%= apIntTenpoCd %>">
    <input type="hidden" id="selTenpoList"     name="selTenpoList" value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="hidSelTenpoName_MEISAI"  name="hidSelTenpoName" value="<%= Request("hidSelTenpoName")%>">
    <input type="hidden" id="selMenuBmnList"     name="selMenuBmnList" value="<%= Request("selMenuBmnList") %>">
    <input type="hidden" name="hidSearchDispFlg" value="1">
    <input type="hidden" name="hidPhase" value="<%= P_CON_UPDATE %>">
    <input type="hidden" id="hidSelPagePreData">
    <input type="hidden" id="hidPageChangeFlg" name="hidPageChangeFlg" value="<%= Request("hidPageChangeFlg") %>">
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
    </table>
  </form>
  <% If apIntDefault_ErrCd = 0 Then %>
  <script Language="JavaScript">
  <!--
    $(document).ready(function()
    {
      //検索ボタン
      $("#imgSearch").show();
      //更新ボタン
      <% If Not apBlnInputable Then %>
      $("#imgUpdate").show();
      <% End If %>
      //戻るボタン
      $("#imgPageBack").show();
    });
  -->
  </script>
  <% End If
  
End Sub

Sub asMakeMeisaiHTMLForSmartPhone()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTMLForSmartPhone()
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5 新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'************************************************************************
  'JavaScript文作成
  Call asCreateMeisaiJavascript()

  Dim xIntIdx       '添字
%>
  <form id="frmMeisai" name="frmMeisai" action="default.asp" method="post" onsubmit="return false">
    <table id="tblMeisai" class="tbl_radius tbl_shadow tbl_border" width="100%">

      <tr>
        <td class="cell_header cell_center" style="white-space:nowrap; width:18%;">
          ﾒﾆｭｰｺｰﾄﾞ
        </td>
        <td class="cell_header cell_center " style="width:25%;">
          ﾒﾆｭｰ名称
        </td>
        <td class="cell_header cell_center" style="white-space:nowrap; width:15%;">
          売価
        </td>
        <td class="cell_header cell_center" style="white-space:nowrap; width:20%;">
          数量
        </td>
        <td class="cell_header cell_center" style="white-space:nowrap;">
        <% If Not apBlnInputable Then %>
          売価金額<br>
          <input type="button" onclick="asjChangeInput('<%= Ubound(apArrMeisaiTbl,2) %>')"
                 value="入力" id="btnInput" name="btnInput">
        <% Else %>
          売価金額
        <% End If %>
        </td>
      </tr>
      <% xIntIdx = 0 
         For xIntIdx = 0 To Ubound(apArrMeisaiTbl,2) %>
      <tr>
        <td class="cell_field tbl_border cell_right" style="word-break:break-all;">
          <label id="txtMenuCd<%= xIntIdx %>" >
          <%= apArrMeisaiTbl(7,xIntIdx) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_left" style="word-break:break-all;">
          <label id="txtMenuNm<%= xIntIdx %>" >
          <%= apArrMeisaiTbl(10,xIntIdx) %>
          </label>&nbsp
        </td>
        <td class="cell_field tbl_border cell_right" style="white-space:nowrap;">
          <label id="txtBaika<%= xIntIdx %>" >
          <%= formatnumber(apArrMeisaiTbl(12,xIntIdx),0,-1,0,-1) %>
          </label>
        </td>
        <td class="cell_field tbl_border cell_right" style="white-space:nowrap;">
        <% If Not apBlnInputable Then %>
            <div id="lblSuryo<%=xIntIdx%>" class="numberArea" style="float:right; width:90%;"><% cwStr(formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1)) %></div>
            <input type="hidden" id="txtSuryo<%=xIntIdx%>" name="txtSuryo<%=xIntIdx%>"  value="<% cwStr(apArrMeisaiTbl(11,xIntIdx)) %>" />
        <% Else %>
        <%= formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1)%>
          <input type="hidden" name="txtSuryo<%= xIntIdx %>" value="<%= formatNumber(apArrMeisaiTbl(11,xIntIdx),0,-1,0,-1) %>">
        <% End If %>
        </td>
        <td class="cell_field tbl_border cell_right" style="white-space:nowrap; ">
          <label id="labelBaikagaku<%=xIntIdx%>" style="display:block; width:110%; float:right;">
            <%= formatnumber(apArrMeisaiTbl(14,xIntIdx),0,-1,0,-1) %>
          </label>
            <div id="lblBaikagaku<%= xIntIdx %>" class="numberArea" style="float:left; width:100%; display:none;"><% cwStr(formatnumber(apArrMeisaiTbl(14,xIntIdx),0,-1,0,-1)) %></div>
            <input type="hidden" id="txtBaikagaku<%= xIntIdx %>" name="txtBaikagaku<%= xIntIdx %>"  value="<% cwStr(apArrMeisaiTbl(14,xIntIdx)) %>" />
        </td>
      </tr>
     <% Next %>
    </table>
    <br>
    <table width="100%">
      <tr>
        <td class="cell_header cell_center" width="100%" nowrap>
          <table width="100%">
            <td class="cell_left" width="30%">
              <img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" id="btnPrevData" alt="前のデータ"
                   onclick="if(afjChkUpdate()){asjMovePrevPage();}" style="visibility:<%= apBlnBackBtn %>;width:80px">
            </td>
            <td class="cell_center" width="40%" nowrap>
              件数：<% = apIntDataCnt %>件 (
            <%= Clng(apIntRcdNum) / Clng(apIntHyojiKensu) + 1 %>
            / <%= (apIntDataCnt + Cint(apIntHyojiKensu) - 1) \ Cint(apIntHyojiKensu) %>ページ）
            </td>
            <td class="cell_right" width="30%">
              <img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" id="btnNextData" alt="次のデータ"
                   onclick="if(afjChkUpdate()){asjMoveNextPage();}" style="visibility:<%= apBlnNextBtn %>;width:80px">
            </td>
          </table>
        </td>
      </tr>
    </table>
    <br>
    <% For xIntIdx = 0 To Ubound(apArrMeisaiTbl,2) %>
    <input type="hidden" name="hidGroupCd<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(5,xIntIdx)%>">
    <input type="hidden" name="hidBumonCd<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(6,xIntIdx)%>">
    <input type="hidden" name="hidMenuCd<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(7,xIntIdx)%>">
    <input type="hidden" name="hidGroupNm<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(8,xIntIdx)%>">
    <input type="hidden" name="hidBumonNm<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(9,xIntIdx)%>">
    <input type="hidden" name="hidMenuNm<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(10,xIntIdx)%>">
    <input type="hidden" id="hidSuryo<%=xIntIdx%>" name="hidSuryo<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(11,xIntIdx)%>">
    <input type="hidden" id="hidBaika<%=xIntIdx%>" name="hidBaika<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(12,xIntIdx)%>">
    <input type="hidden" id="hidGenka<%=xIntIdx%>" name="hidGenka<%=xIntIdx%>"  value="<%=apArrMeisaiTbl(13,xIntIdx)%>">
    <input type="hidden" id="hidGenkaKin<%=xIntIdx%>" name="hidGenkaKin<%=xIntIdx%>"  value="<%=Ccur(apArrMeisaiTbl(15,xIntIdx))%>">
    <input type="hidden" id="hidBaikaKin<%=xIntIdx%>" name="hidBaikaKin<%=xIntIdx%>"  value="<%=Ccur(apArrMeisaiTbl(14,xIntIdx))%>">
    <input type="hidden" id="hidArari<%=xIntIdx%>" name="hidArari<%=xIntIdx%>"  value="<%= Ccur(apArrMeisaiTbl(14,xIntIdx)) - Ccur(apArrMeisaiTbl(15,xIntIdx))%>">
   <% Next
      apIntMenuCnt = xIntIdx%>
    <input type="hidden" name="hidkbn" value="<%= apIntkbn%>">
    <input type="hidden" id="hidBaikaG" name="hidBaikaG" value="<%= apArrMenuData(1,0)%>">
    <input type="hidden" id="hidArariG" name="hidArariG" value="<%= Ccur(apArrMenuData(1,0)) - Ccur(apArrMenuData(2,0))%>">
    <input type="hidden" id="hidSuryoG" name="hidSuryoG" value="<%= apArrMenuData(0,0)%>">
    <input type="hidden" name="selKensu"  value="<%= apIntHyojiKensu %>">
    <input type="hidden" name="selYear"   value="<%= apStrSelYear %>">
    <input type="hidden" name="selMonth"  value="<%= apStrSelMonth %>">
    <input type="hidden" name="selDate"   value="<%= apStrSelDate%>">
    <% '表示件数 %>
    <input type="hidden" id="hidSelKensu" name="hidSelKensu" value=<%= apIntHyojiKensu %>>
    <% '売上日 %>
    <input type="hidden" id="hidDate" name="hidDate" value="<%=apStrDate%>">
    <% '店舗コード %>                   
    <input type="hidden" id="hidTenpo_MEISAI" name="hidTenpo" value="<%= apIntTenpoCd %>">
    <% '企業コード %>
    <input type="hidden" id="hidKigyoCd" name="hidKigyoCd" value="<%= apLngKigyoCd %>">             
    <% 'メニュー部門コード %>
    <input type="hidden" id="selMenu" name="selMenu" value="<%= apIntMenuCd%>">
    <% 'ページ件数 %>
    <input type="hidden" id="hidMenuCnt" name="hidMenuCnt" value="<%= apIntMenuCnt%>">
    <% 'セッションID %>
    <input type="hidden" id="hidSessionID" name="hidSessionID" value="<%= apStrSessionID%>">
    <% '作成日時 %>
    <input type="hidden" id="hidSysDate" name="hidSysDate" value="<%= apStrSysDate %>" >
    <% '検索方向 %>
    <input type="hidden" id="hidKensakuHoukou" name="hidKensakuHoukou" value="0">
    <% '開始ﾚｺｰﾄﾞ位置 %>
    <input type="hidden" id="hidRcdNumber" name="hidRcdNumber" value="<%= apIntRcdNum %>">
    <% '明細件数 %>
    <input type="hidden" id="hidMeisaiCnt" name="hidMeisaiCnt" value="<%= Ubound(apArrMeisaiTbl,2) %>">
    <% 'ボタンモード %>
    <input type="hidden" id="hidBtnMode" name="hidBtnMode" value="<%= Request("hidBtnMode")%>">
    <% '選択店舗表示順 %>
    <input type="hidden" id="hidSelTenpoCd_MEISAI"   name="hidSelTenpoCd" value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="hidGyotaiCd"   name="hidGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" id="hidHiSouriage" name="hidHiSouriage" value="<%= apHiSouriage%>">
    <input type="hidden" id="hidHiJnuriage" name="hidHiJnuriage" value="<%= apHiJnuriage%>">
    <input type="hidden" id="hidHiKei" name="hidHiKei" value="<%= apHiKei%>">
    <input type="hidden" id="hidNyuryokuFlg" name="hidNyuryokuFlg" value="0">
    <input type="hidden" id="hidInputable" name="hidInputable" value="<%= apBlnInputable %>">
    <input type="hidden" id="hidSelMenuBumonName_MEISAI" name="hidSelMenuBumonName" value="<%= apStrMenuBumonName %>">
    <input type="hidden" name="hidKessanM" value="<%= apStrKessanM %>">
    <input type="hidden" name="hidKessanD" value="<%= apStrKessanD %>">
    <input type="hidden" name="hidNendoFlg" value="<%= apIntNEndoFlg %>">
    <input type="hidden" name="hidGetudoFlg" value="<%= apIntGetudoFlg %>">
    <input type="hidden" name="hidSelGyotaiCd" value="<%= apIntGyotaiCd %>">
    <input type="hidden" name="hidSelGyotaiName" value="<%= Request("hidSelGyotaiName") %>">
    <input type="hidden" id="hidTenpoCd"       name="hidTenpoCd" value="<%= apIntTenpoCd %>">
    <input type="hidden" id="selTenpoList"     name="selTenpoList" value="<%= apIntSelTenpoCd %>">
    <input type="hidden" id="hidSelTenpoName_MEISAI"  name="hidSelTenpoName" value="<%= Request("hidSelTenpoName")%>">
    <input type="hidden" id="selMenuBmnList"     name="selMenuBmnList" value="<%= Request("selMenuBmnList") %>">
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
    </table>
  </form>
    <% If apIntDefault_ErrCd = 0 Then %>
  <script Language="JavaScript">
  <!--
    $(document).ready(function(){
      //検索ボタン
      $("#imgSearch").show();
      //更新ボタン
      <% If Not apBlnInputable Then %>
      $("#imgUpdate").show();
      <% End If %>
      //戻るボタン
      $("#imgPageBack").show();
    });
  -->
  </script>
  <% End If
End Sub
%>